"""Three-way transfer of tagged native Word regions. Originals remain immutable."""

import re
from copy import deepcopy
from hashlib import sha256
from io import BytesIO
from pathlib import Path
from zipfile import ZipFile

from baseline import require
from docx import Document
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml.ns import nsmap, qn
from forms import digest
from lxml import etree
from rules import inspect_doc
from word import save

REL = qn("r:embed").split("}")[0] + "}"
UNSUPPORTED = {
    "altChunk",
    "object",
    "OLEObject",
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
    "anchor",
    "pict",
    "subDoc",
    "sectPr",
    "txbxContent",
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


def images(doc, node):
    for item in node.iter():
        name = etree.QName(item).localname
        require(
            name not in UNSUPPORTED and not name.endswith("PrChange"),
            "需保留原件核对 " + name,
        )
        for k, v in item.attrib.items():
            if k.startswith(REL):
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
                yield item, part.blob


def signature(doc, sdt):
    return fingerprint(doc, query(sdt, "./w:sdtContent")[0])


def fingerprint(doc, content):
    node = deepcopy(content)
    for item, data in images(doc, node):
        item.set(qn("r:embed"), sha256(data).hexdigest())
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
    return {
        "paragraphs": [
            "".join(query(p, ".//w:t/text()")) for p in query(node, ".//w:p")
        ],
        "math": ["".join(query(m, ".//m:t/text()")) for m in query(node, ".//m:oMath")],
        "spans": query(node, ".//w:gridSpan/@w:val"),
        "vertical": [
            v.get(qn("w:val"), "continue") for v in query(node, ".//w:vMerge")
        ],
        "formatting": formatting(node),
        "media": [sha256(data).hexdigest() for _, data in images(doc, node)],
    }


def styles(doc, node):
    used = set(
        query(node, ".//w:pStyle/@w:val|.//w:rStyle/@w:val|.//w:tblStyle/@w:val")
    )
    index = {s.style_id: s.element for s in doc.styles}
    hashes = {}
    while used:
        key = used.pop()
        if key in hashes:
            continue
        require(key in index, "对象样式缺失 " + key)
        style = index[key]
        hashes[key] = sha256(
            etree.tostring(style, method="c14n", exclusive=True)
        ).hexdigest()
        used.update(query(style, "./w:basedOn/@w:val"))
    return hashes


def checked(path):
    report = inspect_doc(path)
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
    return Document(path)


def transplant(source, target, content):
    node = deepcopy(content)
    for item, data in images(source, node):
        rel, _ = target.part.get_or_add_image(BytesIO(data))
        item.set(qn("r:embed"), rel)
    last = max([0] + [int(v) for v in target._element.xpath(".//wp:docPr/@id")])
    for prop in query(node, ".//wp:docPr"):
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
        if rel.reltype == RT.IMAGE and rid not in ids:
            c.part.drop_rel(rid)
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
