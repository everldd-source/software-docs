"""Static inspection of embedded spreadsheets and floating pictures. Never activate OLE."""

import re
from hashlib import sha256
from io import BytesIO
from pathlib import PurePosixPath
from zipfile import ZipFile, is_zipfile

from baseline import require
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml.ns import qn
from lxml import etree as ET

V = "{urn:schemas-microsoft-com:vml}"
O = "{urn:schemas-microsoft-com:office:office}"
RID = qn("r:id")
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
SHEET = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
REL = RT.IMAGE.rsplit("/", 1)[0] + "/"
PKG = "{http://schemas.openxmlformats.org/package/2006/relationships}"
TYPES = "{http://schemas.openxmlformats.org/package/2006/content-types}"


def xml(data):
    root = ET.fromstring(data, ET.XMLParser(resolve_entities=False, no_network=True))
    require(not root.getroottree().docinfo.doctype, "不接收 DTD")
    return root


def bounds(z, count, size):
    names = z.namelist()
    require(
        len(names) <= count and sum(i.file_size for i in z.infolist()) <= size,
        "文档或附件解包超限",
    )
    require(
        len({s.lower() for s in names}) == len(names)
        and all(
            not s.startswith("/") and "\\" not in s and ".." not in s.split("/")
            for s in names
        ),
        "部件名重复或无效",
    )


MIME = "application/vnd.openxmlformats-officedocument."
WORKBOOK = "xl/workbook.xml"
ENTRY = "_rels/.rels"
LINKS = "xl/_rels/workbook.xml.rels"
PARTS = {
    WORKBOOK: (RT.OFFICE_DOCUMENT, XLSX + ".main+xml", SHEET + "workbook"),
    "xl/styles.xml": (
        REL + "styles",
        MIME + "spreadsheetml.styles+xml",
        SHEET + "styleSheet",
    ),
    "xl/theme/theme1.xml": (REL + "theme", MIME + "theme+xml", qn("a:theme")),
    "docProps/core.xml": (
        PKG[1:-1] + "/metadata/core-properties",
        "application/vnd.openxmlformats-package.core-properties+xml",
        qn("cp:coreProperties"),
    ),
    "docProps/app.xml": (
        REL + "extended-properties",
        MIME + "extended-properties+xml",
        "{http://schemas.openxmlformats.org/officeDocument/2006/extended-properties}Properties",
    ),
}


def check_parts(roots):
    sheets = {
        n for n in roots if re.fullmatch(r"xl/worksheets/sheet[1-9][0-9]*\.xml", n)
    }
    parts = {k: v for k, v in PARTS.items() if k in roots}
    parts.update(
        {
            name: (
                REL + "worksheet",
                MIME + "spreadsheetml.worksheet+xml",
                SHEET + "worksheet",
            )
            for name in sheets
        }
    )
    require(
        sheets
        and WORKBOOK in parts
        and roots.keys() == set(parts) | {ENTRY, LINKS, "[Content_Types].xml"},
        "工作簿缺件或含未知部件",
    )
    types = roots["[Content_Types].xml"]
    require(types.tag == TYPES + "Types", "附件类型表异常")
    defaults = {
        "rels": "application/vnd.openxmlformats-package.relationships+xml",
        "xml": "application/xml",
    }
    declared = set()
    for child in types:
        if child.tag == TYPES + "Default":
            ext = child.get("Extension")
            require(
                ext in defaults and child.get("ContentType") == defaults.pop(ext),
                "未知默认类型",
            )
        else:
            name = child.get("PartName", "").removeprefix("/")
            require(
                child.tag == TYPES + "Override"
                and name in parts
                and name not in declared
                and child.get("ContentType") == parts[name][1],
                "附件类型异常",
            )
            declared.add(name)
    require(declared == parts.keys() and "rels" not in defaults, "附件类型声明不完整")
    visited = set()
    linked = set()
    for name in (ENTRY, LINKS):
        require(roots[name].tag == PKG + "Relationships", "附件关系表异常")
        ids = set()
        for r in roots[name]:
            target = r.get("Target", "")
            path = (
                target[1:]
                if target.startswith("/")
                else ("" if name == ENTRY else "xl/") + target
            )
            rid = r.get("Id")
            require(
                r.tag == PKG + "Relationship"
                and r.get("TargetMode", "Internal") == "Internal"
                and rid
                and rid not in ids
                and path in parts
                and path not in visited
                and (name == ENTRY)
                == (path == WORKBOOK or path.startswith("docProps/"))
                and r.get("Type") == parts[path][0]
                and roots[path].tag == parts[path][2],
                "附件外链、重复或无效依赖",
            )
            ids.add(rid)
            visited.add(path)
            if path in sheets:
                linked.add(rid)
    require(visited == parts.keys(), "附件存在孤立部件")
    refs = [s.get(RID) for s in roots[WORKBOOK].iter(SHEET + "sheet")]
    require(len(refs) == len(sheets) and linked == set(refs), "工作表关系不一致")
    return sheets


def style_count(styles):
    if styles is None:
        return 1

    def group(tag):
        node = styles.find(SHEET + tag)
        require(
            node is not None and len(node) > 0 and node.get("count") == str(len(node)),
            "附件样式数量错误",
        )
        return node

    xfs = group("cellXfs")
    for node in styles.iter():
        require(
            node.tag.startswith(SHEET)
            and node.tag
            not in {SHEET + k for k in ("numFmt", "extLst", "f", "formula")},
            "自定义格式或样式待核",
        )
    limits = {
        key: len(group(name))
        for key, name in (
            ("fontId", "fonts"),
            ("borderId", "borders"),
            ("fillId", "fills"),
            ("xfId", "cellStyleXfs"),
        )
    }
    for xf in styles.iter(SHEET + "xf"):
        require(
            xf.get("numFmtId", "0") in {"0", "1", "2", "3", "4", "49"}, "数值格式待核"
        )
        for key, limit in limits.items():
            index = xf.get(key, "0")
            require(index.isdecimal() and int(index) < limit, "附件格式索引越界")
    return len(xfs)


def spreadsheet(blob):
    """Accept only internal data sheets, with optional standard formatting."""
    require(is_zipfile(BytesIO(blob)), "附件不是原生工作簿")
    limit = 16 * 1024 * 1024
    with ZipFile(BytesIO(blob)) as z:
        bounds(z, 128, limit)
        roots = {}
        for name in z.namelist():
            with z.open(name) as f:
                data = f.read(limit + 1)
            limit -= len(data)
            require(limit >= 0, "附件过大")
            roots[name] = xml(data)
    sheets = check_parts(roots)
    count = style_count(roots.get("xl/styles.xml"))
    book_tags = {
        "workbook",
        "workbookPr",
        "workbookProtection",
        "bookViews",
        "workbookView",
        "sheets",
        "sheet",
        "definedNames",
        "calcPr",
        "fileVersion",
    }
    sheet_tags = {
        "worksheet",
        "sheetPr",
        "outlinePr",
        "pageSetUpPr",
        "dimension",
        "sheetViews",
        "sheetView",
        "pane",
        "selection",
        "sheetFormatPr",
        "cols",
        "col",
        "sheetData",
        "row",
        "c",
        "v",
        "is",
        "t",
        "pageMargins",
        "mergeCells",
        "mergeCell",
    }
    for name, root in roots.items():
        if name in (ENTRY, LINKS, "[Content_Types].xml"):
            continue
        for e in root.iter():
            require(
                isinstance(e.tag, str)
                and (
                    e.tag == SHEET + "sheet"
                    or not any(k.startswith("{" + REL[:-1] + "}") for k in e.attrib)
                ),
                "附件含未批准引用",
            )
            if name == WORKBOOK or name in sheets:
                require(
                    e.tag.startswith(SHEET)
                    and ET.QName(e).localname
                    in (book_tags if name == WORKBOOK else sheet_tags),
                    "附件含公式或未批准内容",
                )
                require(
                    e.get("state", "visible") == "visible"
                    and e.get("hidden", "0") in ("0", "false")
                    and e.get("showZeros", "1") in ("1", "true"),
                    "隐藏单元格或工作表",
                )
                if e.tag in (SHEET + "row", SHEET + "col", SHEET + "c"):
                    idx = e.get("s", e.get("style", "0"))
                    require(idx.isdecimal() and int(idx) < count, "单元格样式越界")
            elif name == "xl/theme/theme1.xml":
                require(
                    e.tag.startswith(qn("a:theme").split("}")[0] + "}")
                    and ET.QName(e).localname
                    not in {"blip", "extLst", "hlinkClick", "hlinkHover"},
                    "未知主题内容",
                )


def part(doc, item, attr, kind):
    rid = item.get(attr)
    require(rid in doc.part.rels, "对象引用缺失")
    rel = doc.part.rels[rid]
    require(
        not rel.is_external and rel.reltype == kind and not rel.target_part.rels,
        "仅支持内部直接引用",
    )
    return rel.target_part


def preview(doc, shape):
    require(
        shape.tag == V + "shape"
        and len(shape) == 1
        and shape[0].tag == V + "imagedata"
        and shape.get("type") == "#_x0000_t75",
        "附件预览结构不支持",
    )
    for elem in shape.iter():
        require(
            not any(
                ET.QName(a).localname.lower() in ("href", "src", "althref", "movie")
                for a in elem.attrib
            ),
            "附件预览外链",
        )
    require(
        re.fullmatch(r"width:[0-9.]+pt;height:[0-9.]+pt", shape.get("style", "")),
        "附件预览定位待核",
    )
    image = part(doc, shape[0], RID, RT.IMAGE)
    require(
        (
            image.content_type == "image/png"
            and image.blob.startswith(b"\x89PNG\r\n\x1a\n")
        )
        or (image.content_type == "image/jpeg" and image.blob.startswith(b"\xff\xd8")),
        "预览图片格式不支持",
    )
    return image


def embedded(doc, node):
    require(len(node) in (2, 3), "附件结构异常")
    if len(node) == 3:
        template = node[0]
        require(
            template.tag == V + "shapetype"
            and template.get("id") == "_x0000_t75"
            and all(
                e.tag
                in {
                    V + "shapetype",
                    V + "stroke",
                    V + "formulas",
                    V + "f",
                    V + "path",
                    O + "lock",
                }
                for e in template.iter()
            ),
            "未知图形模板",
        )
    shape, obj = node[-2:]
    require(
        obj.tag == O + "OLEObject"
        and not len(obj)
        and obj.get("Type") == "Embed"
        and obj.get("ProgID") in ("Excel.Sheet.12", "Excel.Sheet.8", "Package")
        and obj.get("DrawAspect") == "Content"
        and obj.get("ShapeID")
        and obj.get("ShapeID") == shape.get("id"),
        "只允许受支持的带预览内嵌数据表",
    )
    if obj.get("ProgID") in ("Excel.Sheet.8", "Package"):
        from binary_sheet import OLE_TYPE, reconstruct

        book = part(doc, obj, RID, RT.OLE_OBJECT)
        require(
            book.content_type == OLE_TYPE
            and re.fullmatch(r"/word/embeddings/[^/]+\.bin", str(book.partname)),
            "二进制附件类型或路径错误",
        )
        if obj.get("ProgID") == "Package":
            import data_package

            clean, name, payload = data_package.reconstruct(book.blob)
            image = preview(doc, shape)
            require(
                image.blob == data_package.preview(name, payload),
                "Package 预览与数据不符",
            )
            return {
                "name": name,
                "package": sha256(clean).hexdigest(),
                "payload": sha256(payload).hexdigest(),
                "text": payload.decode("utf8"),
                "preview": sha256(image.blob).hexdigest(),
                "size": shape.get("style"),
            }
        clean, rows = reconstruct(book.blob)
        return {
            "xls": sha256(clean).hexdigest(),
            ("sheets" if isinstance(rows, dict) else "rows"): rows,
            "preview": sha256(preview(doc, shape).blob).hexdigest(),
            "size": shape.get("style"),
        }
    book = part(doc, obj, RID, RT.PACKAGE)
    require(
        book.content_type == XLSX
        and re.fullmatch(r"/word/embeddings/[^/]+\.xlsx", str(book.partname)),
        "附件类型或路径错误",
    )
    spreadsheet(book.blob)
    image = preview(doc, shape)
    return {
        "xlsx": sha256(book.blob).hexdigest(),
        "preview": sha256(image.blob).hexdigest(),
        "size": shape.get("style"),
    }


def approved_issues(path, doc):
    """Only the explicitly accounted for package warnings, never VBA or stray parts."""
    from objects import query

    nodes = query(doc._element.body, ".//w:object")
    names = set()
    for node in nodes:
        embedded(doc, node)
        kind = (
            RT.OLE_OBJECT
            if node[-1].get("ProgID") in ("Excel.Sheet.8", "Package")
            else RT.PACKAGE
        )
        names.add(str(part(doc, node[-1], RID, kind).partname).lstrip("/"))
    with ZipFile(path) as z:
        bounds(z, 2048, 128 * 1024 * 1024)
        require(
            names == {n for n in z.namelist() if n.startswith("word/embeddings/")},
            "附件依赖未完整定位",
        )
        for n in z.namelist():
            if n.endswith(".rels"):
                for r in xml(z.read(n)):
                    require(
                        r.get("TargetMode", "Internal") == "Internal", "外部引用待核"
                    )
                    if r.get("Type") in (RT.PACKAGE, RT.OLE_OBJECT):
                        require(
                            n == "word/_rels/document.xml.rels"
                            and str(PurePosixPath("word") / r.get("Target", "")).lstrip(
                                "/"
                            )
                            in names
                            and r.get("Id") in {v[-1].get(RID) for v in nodes},
                            "未绑定的附件",
                        )
                    require(
                        r.get("Type", "").split("/")[-1]
                        not in (
                            "activeXControl",
                            "control",
                            "vbaProject",
                            "attachedTemplate",
                        ),
                        "非数据附件依赖",
                    )
    return {"嵌入对象需核实 " + n for n in names}


def position(anchor):
    from drawings import geometry
    from objects import query

    shape = geometry(anchor)
    require(
        shape
        or len(query(anchor, "./a:graphic/a:graphicData/pic:pic")) == 1
        and len(query(anchor, ".//a:blip[@r:embed]")) == 1,
        "仅支持浮动本地图片",
    )
    result = {
        key: anchor.get(key)
        for key in (
            "distT",
            "distB",
            "distL",
            "distR",
            "behindDoc",
            "relativeHeight",
            "simplePos",
            "locked",
            "layoutInCell",
            "allowOverlap",
        )
    }
    for axis in ("positionH", "positionV"):
        values = query(anchor, "./wp:" + axis)
        require(len(values) == 1 and len(values[0]) == 1, "定位基准待核")
        pos = values[0]
        result[axis] = [
            pos.get("relativeFrom"),
            ET.QName(pos[0]).localname,
            pos[0].text,
        ]
    wraps = [v for v in anchor if ET.QName(v).localname.startswith("wrap")]
    require(
        len(wraps) == 1
        and not len(wraps[0])
        and ET.QName(wraps[0]).localname
        in ("wrapNone", "wrapSquare", "wrapTopAndBottom"),
        "浮图环绕待核",
    )
    result["wrap"] = [ET.QName(wraps[0]).localname, dict(wraps[0].attrib)]
    for key, expr in (
        ("origin", "./wp:simplePos"),
        ("extent", "./wp:extent"),
        ("crop", ".//a:srcRect"),
        ("transform", ".//a:xfrm"),
        ("offset", ".//a:xfrm/a:off"),
        ("size", ".//a:xfrm/a:ext"),
        ("effect", "./wp:effectExtent"),
    ):
        result[key] = [
            dict(e.attrib)
            for e in query(anchor, expr)
            if key != "effect" or any(v != "0" for v in e.attrib.values())
        ]
    require(len(result["extent"]) == 1, "浮图尺寸待核")
    if shape:
        result["drawing"] = shape
    return result


def inventory(path):
    """Read opaque object evidence without opening attachments or following links."""
    import posixpath

    from baseline import sha

    before = sha(path)
    records = []
    with ZipFile(path) as z:
        bounds(z, 2048, 128 * 1024 * 1024)
        names = set(z.namelist())
        payloads = {
            n: sha256(z.read(n)).hexdigest()
            for n in sorted(names)
            if n.startswith(("word/embeddings/", "word/media/"))
        }
        require("word/document.xml" in names, "未找到正文")
        for story in sorted(names):
            if not re.fullmatch(
                r"word/(document|header\d+|footer\d+|footnotes|endnotes|comments)\.xml",
                story,
            ):
                continue
            relname = "word/_rels/" + PurePosixPath(story).name + ".rels"
            links = {}
            if relname in names:
                for r in xml(z.read(relname)):
                    rid = r.get("Id")
                    require(rid and rid not in links, "重复或空关系")
                    if r.get("TargetMode", "Internal") != "Internal":
                        links[rid] = {"external": True}
                    else:
                        target = posixpath.normpath(
                            posixpath.join("word", r.get("Target", ""))
                        ).lstrip("/")
                        links[rid] = {"part": target, "sha256": payloads.get(target)}
            root = xml(z.read(story))
            if story == "word/document.xml":
                root = root.find(qn("w:body"))
                require(root is not None, "正文结构无效")
            for i, block in enumerate(root, 1):
                for obj in block.iter(qn("wp:anchor"), qn("w:object"), qn("w:pict")):
                    refs = {
                        v: links.get(v, {"missing": True})
                        for e in obj.iter()
                        for k, v in e.attrib.items()
                        if k.startswith("{" + REL[:-1] + "}")
                    }
                    records.append(
                        {
                            "story": story,
                            "block": i,
                            "type": ET.QName(obj).localname,
                            "textbox": any(True for _ in obj.iter(qn("w:txbxContent"))),
                            "programs": [
                                o.get("ProgID") for o in obj.iter(O + "OLEObject")
                            ],
                            "xml": sha256(
                                ET.tostring(obj, method="c14n", exclusive=True)
                            ).hexdigest(),
                            "references": refs,
                        }
                    )
    require(sha(path) == before, "取证期间文件变化")
    return {
        "source": before,
        "objects": records,
        "parts": payloads,
        "status": "只读清单，未授权迁移",
    }


def confirm(path, doc, approved, issues):
    """Clear only exact native attachment findings after matching the approved draft."""
    from unmarked import snapshot

    if snapshot(doc) != approved:
        issues.append("无标记对象与批准稿不符")
        return
    if any(item.get("attachments") for item in approved):
        allowed = approved_issues(path, doc)
        issues[:] = [issue for issue in issues if issue not in allowed]
