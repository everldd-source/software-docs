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


def spreadsheet(blob):
    """A narrow data-only profile. Unknown packages stay in the original."""
    require(is_zipfile(BytesIO(blob)), "附件不是原生工作簿")
    with ZipFile(BytesIO(blob)) as z:
        bounds(z, 128, 16 * 1024 * 1024)
        roots = {name: xml(z.read(name)) for name in z.namelist()}
    require(
        {
            "[Content_Types].xml",
            "_rels/.rels",
            "xl/workbook.xml",
            "xl/_rels/workbook.xml.rels",
        }
        <= roots.keys(),
        "附件不完整",
    )
    sheets = set()
    targets = {}
    for name, root in roots.items():
        if name.endswith(".rels"):
            require(
                name in ("_rels/.rels", "xl/_rels/workbook.xml.rels")
                and root.tag == PKG + "Relationships",
                "非常规附件关系",
            )
            for r in root:
                kind = r.get("Type", "")
                target = r.get("Target", "")
                require(
                    r.tag == PKG + "Relationship"
                    and r.get("TargetMode", "Internal") == "Internal"
                    and kind.startswith(REL)
                    and r.get("Id"),
                    "附件外链或关系无效",
                )
                if name == "_rels/.rels":
                    require(
                        len(root) == 1
                        and kind == RT.OFFICE_DOCUMENT
                        and target.lstrip("/") == "xl/workbook.xml",
                        "工作簿入口无效",
                    )
                else:
                    path = target[1:] if target.startswith("/") else "xl/" + target
                    require(
                        kind == REL + "worksheet"
                        and path in roots
                        and re.fullmatch(r"xl/worksheets/sheet[0-9]+\.xml", path)
                        and r.get("Id") not in targets,
                        "附件含非数据表依赖",
                    )
                    targets[r.get("Id")] = path
        elif name == "[Content_Types].xml":
            require(root.tag == TYPES + "Types", "附件类型表异常")
            for child in root:
                ctype = child.get("ContentType")
                if child.tag == TYPES + "Default":
                    require(
                        child.get("Extension") == "rels"
                        and ctype
                        == "application/vnd.openxmlformats-package.relationships+xml",
                        "未知默认类型",
                    )
                else:
                    part = child.get("PartName", "").lstrip("/")
                    require(
                        child.tag == TYPES + "Override"
                        and part in roots
                        and ctype
                        == (
                            XLSX + ".main+xml"
                            if part == "xl/workbook.xml"
                            else XLSX[:-5] + "worksheet+xml"
                        ),
                        "附件类型异常",
                    )
        elif name == "xl/workbook.xml":
            require(
                root.tag == SHEET + "workbook"
                and all(
                    e.tag in {SHEET + t for t in ("workbook", "sheets", "sheet")}
                    for e in root.iter()
                ),
                "非纯数据工作簿",
            )
        else:
            require(
                re.fullmatch(r"xl/worksheets/sheet[0-9]+\.xml", name)
                and root.tag == SHEET + "worksheet",
                "未知附件部件",
            )
            sheets.add(name)
            for e in root.iter():
                require(
                    e.tag
                    in {
                        SHEET + t
                        for t in ("worksheet", "sheetData", "row", "c", "v", "is", "t")
                    },
                    "附件含公式或未批准内容",
                )
    refs = [s.get(RID) for s in roots["xl/workbook.xml"].iter(SHEET + "sheet")]
    require(
        sheets
        and len(refs) == len(sheets) == len(targets)
        and set(refs) == targets.keys()
        and set(targets.values()) == sheets,
        "工作表关系不一致",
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
        and obj.get("ProgID") == "Excel.Sheet.12"
        and obj.get("DrawAspect") == "Content"
        and obj.get("ShapeID")
        and obj.get("ShapeID") == shape.get("id"),
        "仅支持带预览的内嵌 xlsx",
    )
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
        names.add(str(part(doc, node[-1], RID, RT.PACKAGE).partname).lstrip("/"))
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
                    if r.get("Type") == RT.PACKAGE:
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
                            "oleObject",
                            "control",
                            "vbaProject",
                            "attachedTemplate",
                        ),
                        "非数据附件依赖",
                    )
    return {"嵌入对象需核实 " + n for n in names}


def position(anchor):
    from objects import query

    require(
        len(query(anchor, "./a:graphic/a:graphicData/pic:pic")) == 1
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
    return result


def confirm(path, doc, approved, issues):
    """Clear only exact native attachment findings after matching the approved draft."""
    from unmarked import snapshot

    if snapshot(doc) != approved:
        issues.append("无标记对象与批准稿不符")
        return
    if any(item.get("attachments") for item in approved):
        allowed = approved_issues(path, doc)
        issues[:] = [issue for issue in issues if issue not in allowed]
