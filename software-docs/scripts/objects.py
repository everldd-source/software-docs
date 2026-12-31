"""Three-way transfer of tagged native Word regions. Originals remain immutable."""

import re
from collections import Counter
from copy import deepcopy
from hashlib import sha256
from io import BytesIO
from pathlib import Path
from zipfile import ZipFile

from attachments import RID, XLSX, O, V, approved_issues, embedded, position
from baseline import require
from docx import Document
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.part import Part
from docx.oxml.ns import nsmap, qn
from forms import digest
from lxml import etree
from rules import inspect_doc
from word import save

REL = qn("r:embed").split("}")[0] + "}"
UNSUPPORTED = {
    "altChunk",
    "control",
    "dataBinding",
    "instrText",
    "fldSimple",
    "fldChar",
    "numPr",
    "hyperlink",
    "bookmarkStart",
    "bookmarkEnd",
    "footnoteReference",
    "endnoteReference",
    "commentReference",
    "pict",
    "subDoc",
    "sectPr",
    "AlternateContent",
    "customXml",
    "vanish",
    "sdt",
    "ins",
    "del",
    "moveFrom",
    "moveTo",
    "sym",
    "proofErrChange",
}


def query(node, expr):
    return etree.XPath(expr, namespaces=nsmap)(node)


def regions(doc, scope):
    found = {}
    for sdt in doc._element.body.xpath(".//w:sdt"):
        tags = query(sdt, "./w:sdtPr/w:tag/@w:val")
        if not any(t.startswith("SDOBJ/") for t in tags):
            continue
        require(
            len(tags) == 1 and tags[0].startswith("SDOBJ/" + scope + "/"),
            "跨客户、项目或文种的对象",
        )
        key = tags[0].split("/")[-1]
        require(
            key and tags[0] == "SDOBJ/" + scope + "/" + key and key not in found,
            "对象标识重复或无效",
        )
        require(sdt.getparent() is doc._element.body, "对象不是独立块")
        require(
            len(query(sdt, "./w:sdtContent")) == 1
            and not query(sdt, ".//w:dataBinding"),
            "内容控件不可用",
        )
        found[key] = sdt
    return found


def dependencies(doc, node):
    for text in query(node, ".//w:txbxContent"):
        require(
            any(p.tag == qn("wp:anchor") for p in text.iterancestors()),
            "文本框位置待核",
        )
    for anchor in query(node, ".//wp:anchor"):
        position(anchor)
    for obj in query(node, ".//w:object"):
        embedded(doc, obj)
    for item in node.iter():
        name = etree.QName(item).localname
        require(
            name not in UNSUPPORTED and not name.endswith("PrChange"),
            "需保留原件核对 " + name,
        )
        for k, v in item.attrib.items():
            if k.startswith(REL):
                if k == RID and item.tag in (O + "OLEObject", V + "imagedata"):
                    parent = item.getparent()
                    obj = parent if item.tag == O + "OLEObject" else parent.getparent()
                    require(
                        obj is not None
                        and obj.tag == qn("w:object")
                        and item in (obj[-1], obj[-2][0]),
                        "附件依赖位置不符",
                    )
                    yield item, k, doc.part.rels[v].target_part.blob
                    continue
                require(
                    k == qn("r:embed") and name == "blip" and v in doc.part.rels,
                    "对象引用不支持或缺失",
                )
                rel = doc.part.rels[v]
                require(
                    not rel.is_external and rel.reltype == RT.IMAGE, "仅支持内嵌图片"
                )
                part = rel.target_part
                require(
                    part.content_type in {"image/png", "image/jpeg"}, "需另核图片类型"
                )
                yield item, k, part.blob


def signature(doc, sdt):
    return fingerprint(doc, query(sdt, "./w:sdtContent")[0])


def fingerprint(doc, content):
    node = deepcopy(content)
    for item, attr, data in dependencies(doc, node):
        if item.tag == O + "OLEObject" and item.get("ProgID") == "Excel.Sheet.8":
            from binary_sheet import reconstruct

            data, _ = reconstruct(data)
        item.set(attr, sha256(data).hexdigest())
    for elem in node.iter():
        for k in list(elem.attrib):
            attr = etree.QName(k).localname
            if (
                attr.startswith("rsid")
                or (
                    attr == "name"
                    and etree.QName(elem).localname == "docPr"
                    and re.fullmatch(r"Picture [0-9]+", elem.attrib[k])
                )
                or attr in {"paraId", "textId", "editId", "anchorId"}
                or (attr == "id" and etree.QName(elem).localname in {"docPr", "cNvPr"})
            ):
                del elem.attrib[k]
    return sha256(etree.tostring(node, method="c14n", exclusive=True)).hexdigest()


def formatting(node):
    # Word splits a single run at script boundaries. Compare contiguous text spans.
    spans = []
    for index, p in enumerate(query(node, ".//w:p")):
        for r in query(p, "./w:r"):
            value = "".join(query(r, "./w:t/text()"))
            if not value:
                continue
            props = {}
            for name in ("b", "i", "u", "color", "sz", "strike", "highlight"):
                matches = query(r, "./w:rPr/w:" + name)
                if matches:
                    raw = matches[0].get(qn("w:val"), "1")
                    props[name] = "1" if raw in ("true", "on") else raw
            if spans and spans[-1][:2] == [index, props]:
                spans[-1][2] += value
            else:
                spans.append([index, props, value])
    return spans


def observed(doc, scope):
    """Values that must survive Word pagination, including merge geometry and media."""
    result = {}
    for key, sdt in regions(doc, scope).items():
        node = query(sdt, "./w:sdtContent")[0]
        result[key] = describe(doc, node)
    return result


def describe(doc, node):
    data = {
        "paragraphs": [
            "".join(query(p, ".//w:t/text()")) for p in query(node, ".//w:p")
        ],
        "math": ["".join(query(m, ".//m:t/text()")) for m in query(node, ".//m:oMath")],
        "spans": query(node, ".//w:gridSpan/@w:val"),
        "vertical": [
            v.get(qn("w:val"), "continue") for v in query(node, ".//w:vMerge")
        ],
        "formatting": formatting(node),
        "media": [
            sha256(blob).hexdigest()
            for e, _, blob in dependencies(doc, node)
            if e.tag != O + "OLEObject"
        ],
    }
    if anchors := query(node, ".//wp:anchor"):
        data["floating"] = [position(v) for v in anchors]
    if objects := query(node, ".//w:object"):
        data["attachments"] = [embedded(doc, v) for v in objects]
    return data


def styles(doc, node):
    used = set(
        query(node, ".//w:pStyle/@w:val|.//w:rStyle/@w:val|.//w:tblStyle/@w:val")
    )
    # On save Word usually omits an explicit reference to Normal. A moved
    # paragraph still depends on the target document's default paragraph style.
    implicit = None
    if query(node, ".//w:p[not(w:pPr/w:pStyle)]"):
        paragraph_defaults = query(
            doc.styles.element,
            "./w:style[@w:type='paragraph' and (@w:default='1' or "
            "@w:default='true' or @w:default='on')]/@w:styleId",
        )
        require(len(paragraph_defaults) == 1, "默认段落样式不唯一，保留原件")
        implicit = paragraph_defaults[0]
    if not used and implicit is None:
        return {}
    index = {s.style_id: s for s in doc.styles}
    require(len(index) == len(doc.styles), "重复样式 ID")
    names = Counter((s.type, s.name) for s in index.values())
    defaults = query(doc.styles.element, "./w:docDefaults")

    def canonical(node):
        return etree.tostring(node, method="c14n", exclusive=True)

    def lineage(key):
        chain = []
        seen = set()
        while key:
            require(key in index and key not in seen, "样式继承缺失或循环 " + key)
            seen.add(key)
            style = index[key]
            require(
                style.name and names[style.type, style.name] == 1,
                "样式名称不唯一 " + key,
            )
            node = deepcopy(style.element)
            chain.append(node)
            parent = query(node, "./w:basedOn/@w:val")
            key = parent[0] if parent else None
        # Word may rename ancestor IDs and fold identical inherited properties.
        inherited = {}
        result = []
        for node in reversed(chain):
            node.attrib.pop(qn("w:styleId"), None)
            for child in query(node, "./w:basedOn|./w:rsid"):
                node.remove(child)
            for rpr in query(node, "./w:rPr"):
                for prop in list(rpr):
                    if prop.tag in (qn("w:b"), qn("w:i")):
                        # A false style toggle leaves inherited emphasis unchanged.
                        if prop.get(qn("w:val")) in ("0", "false", "off"):
                            rpr.remove(prop)
                    elif prop.tag in (qn("w:rFonts"), qn("w:sz")):
                        value = canonical(prop)
                        if inherited.get(prop.tag) == value:
                            rpr.remove(prop)
                        inherited[prop.tag] = value
                if not len(rpr) and not rpr.attrib:
                    node.remove(rpr)
            if not result and not query(
                doc.styles.element, "./w:docDefaults//w:widowControl"
            ):
                for widow in query(node, "./w:pPr/w:widowControl"):
                    if widow.get(qn("w:val"), "1") in ("1", "true", "on"):
                        widow.getparent().remove(widow)
            result.append(canonical(node))
        return result

    base = [canonical(v) for v in defaults]
    result = {key: (base, lineage(key)) for key in used}
    if implicit is not None:
        # The implicit reference has no literal style ID to transplant.
        result[None] = (base, lineage(implicit))
    return result


def checked(path, *, reviewed=False):
    from attachments import bounds

    with ZipFile(path) as z:
        bounds(z, 2048, 128 * 1024 * 1024)
    report = inspect_doc(path)
    doc = Document(path)
    if reviewed:
        allowed = approved_issues(path, doc)
        report["issues"] = [v for v in report["issues"] if v not in allowed]
    require(
        not report["issues"] and not report["hidden_check"],
        "修订、批注、外链或嵌入对象需复核",
    )
    with ZipFile(path) as z:
        for name in z.namelist():
            if name.endswith(".rels"):
                root = etree.fromstring(
                    z.read(name), etree.XMLParser(resolve_entities=False)
                )
                require(
                    not any(r.get("TargetMode") == "External" for r in root),
                    "外部引用待核",
                )
    return doc


def transplant(source, target, content):
    node = deepcopy(content)
    for item, attr, data in dependencies(source, node):
        if item.tag == O + "OLEObject":
            pkg = target.part.package
            if item.get("ProgID") in ("Excel.Sheet.8", "Package"):
                from binary_sheet import OLE_TYPE, reconstruct

                if item.get("ProgID") == "Package":
                    from data_package import reconstruct as rebuild_package

                    clean, _, _ = rebuild_package(data)
                else:
                    clean, _ = reconstruct(data)
                book = Part(
                    pkg.next_partname("/word/embeddings/oleObject%d.bin"),
                    OLE_TYPE,
                    clean,
                    pkg,
                )
                kind = RT.OLE_OBJECT
            else:
                book = Part(
                    pkg.next_partname("/word/embeddings/Sheet%d.xlsx"), XLSX, data, pkg
                )
                kind = RT.PACKAGE
            rel = target.part.relate_to(book, kind)
        else:
            rel, _ = target.part.get_or_add_image(BytesIO(data))
        item.set(attr, rel)

    last = max([0] + [int(v) for v in target._element.xpath(".//wp:docPr/@id")])
    for prop in query(node, ".//wp:docPr") + [
        v
        for v in node.iter()
        if v.tag
        in (
            "{http://schemas.microsoft.com/office/word/2010/wordprocessingShape}cNvPr",
            "{http://schemas.microsoft.com/office/word/2010/wordprocessingGroup}cNvPr",
        )
    ]:
        last += 1
        prop.set("id", str(last))
    return node


def roundtrip(c):
    # Remove unreferenced candidate media only. Shared images remain referenced.
    ids = {
        v
        for elem in c._element.iter()
        for k, v in elem.attrib.items()
        if k.startswith(REL)
    }
    for rid, rel in list(c.part.rels.items()):
        if rel.reltype in (RT.IMAGE, RT.PACKAGE, RT.OLE_OBJECT) and rid not in ids:
            c.part.drop_rel(rid)
    for name in ("id", "ObjectID"):
        values = [
            obj[-2 if name == "id" else -1].get(name)
            for obj in query(c._element, ".//w:object")
        ]
        require(len(set(values)) == len(values) and None not in values, "附件标识冲突")
    buffer = BytesIO()
    c.save(buffer)
    return Document(buffer)


def transfer(old, human, fresh, scope, out):
    """Only transfer marked objects. No output on conflicts or unsafe dependencies."""
    require(not Path(out).exists(), "目标存在")
    a, b, c = map(checked, (old, human, fresh))
    x, y, z = (regions(d, scope) for d in (a, b, c))
    require(x and list(x) == list(y) == list(z), "对象增删、顺序变化或缺失")
    conflicts = []
    take = []
    wanted = observed(c, scope)
    manual = observed(b, scope)
    for key in x:
        first, left, right = (
            signature(d, node) for d, node in ((a, x[key]), (b, y[key]), (c, z[key]))
        )
        if first == left:
            # A named style can be edited without touching document.xml.
            before = styles(a, x[key])
            edited = styles(b, y[key])
            if edited != before and edited != styles(c, y[key]):
                conflicts.append(key)
            continue
        if styles(b, y[key]) != styles(c, y[key]):
            conflicts.append(key)
            continue
        if left == right:
            continue
        if first != right:
            conflicts.append(key)
            continue
        take.append(key)
        wanted[key] = manual[key]
    require(not conflicts, "对象冲突，保留原稿 " + str(conflicts))
    for key in take:
        node = transplant(b, c, query(y[key], "./w:sdtContent")[0])
        z[key].replace(query(z[key], "./w:sdtContent")[0], node)
        require(
            signature(c, z[key]) == signature(b, y[key]), "对象依赖迁移不完整 " + key
        )
    copy = roundtrip(c)
    require(observed(copy, scope) == wanted, "回读对象不一致")
    save(copy, out)
    return {"transferred": take, "objects": wanted, "digest": digest(wanted)}
