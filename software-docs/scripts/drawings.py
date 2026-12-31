"""Static Word 2010 native shapes. Validate both branches before dropping VML."""

import base64
from io import BytesIO
from zipfile import ZipFile

from attachments import O, V, bounds, xml
from baseline import require
from docx.oxml.ns import qn
from lxml import etree as ET

S = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
G = "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"
MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
WPS = "{" + S + "}"
WPG = "{" + G + "}"
ALLOWED = {
    *(WPS + k for k in ["wsp", "cNvPr", "cNvSpPr", "spPr", "txbx", "bodyPr"]),
    *(WPG + k for k in ["wgp", "grpSp", "cNvGrpSpPr", "grpSpPr", "cNvPr"]),
    *(
        qn("a:" + k)
        for k in [
            "graphic",
            "graphicData",
            "xfrm",
            "off",
            "ext",
            "chOff",
            "chExt",
            "prstGeom",
            "avLst",
            "solidFill",
            "srgbClr",
            "ln",
            "noFill",
            "noAutofit",
            "graphicFrameLocks",
        ]
    ),
    *(
        qn("wp:" + k)
        for k in [
            "anchor",
            "simplePos",
            "positionH",
            "positionV",
            "posOffset",
            "extent",
            "effectExtent",
            "wrapNone",
            "wrapSquare",
            "wrapTopAndBottom",
            "docPr",
            "cNvGraphicFramePr",
        ]
    ),
    *(
        qn("w:" + k)
        for k in [
            "txbxContent",
            "p",
            "pPr",
            "spacing",
            "jc",
            "r",
            "rPr",
            "b",
            "i",
            "color",
            "sz",
            "t",
            "rFonts",
            "lang",
            "noProof",
        ]
    ),
}


def passive(root, allowed):
    for e in root.iter():
        require(e.tag in allowed, "未支持的图形节点 " + str(e.tag))
        for k in e.attrib:
            attr = ET.QName(k)
            require(
                attr.localname.lower()
                not in {
                    "href",
                    "src",
                    "link",
                    "althref",
                    "onload",
                    "action",
                    "movie",
                    "hidden",
                    "rotation",
                    "rot",
                    "fliph",
                    "flipv",
                }
                and not (attr.namespace or "").endswith("/relationships"),
                "图形含链接、旋转或未支持的属性",
            )


PRESETS = {
    "rect": "202",
    "rightArrow": "13",
    "leftArrow": "66",
    "chevron": "55",
    "diamond": "4",
    "triangle": "5",
    "hexagon": "9",
    "pentagon": "56",
    "parallelogram": "7",
    "downArrow": "67",
    "upArrow": "68",
    "octagon": "10",
    "plus": "11",
    "ellipse": "oval",
    "roundRect": "roundrect",
}


def geometry(anchor):
    graphic = anchor.find(qn("a:graphic"))
    require(graphic is not None and len(graphic) == 1, "图形主体缺失")
    data = graphic[0]
    if data.get("uri") not in (S, G):
        return None
    passive(anchor, ALLOWED)
    require(sum(1 for _ in anchor.iter(WPS + "wsp")) <= 64, "图元数量超限")
    require(
        len(data) == 1
        and data[0].tag == (WPG + "wgp" if data.get("uri") == G else WPS + "wsp"),
        "未知绘图结构",
    )
    require(
        anchor.get("behindDoc") == "0" and anchor.get("simplePos") == "0",
        "图形定位待核",
    )

    def read(e, depth, frame):
        require(depth <= 7, "图形嵌套过深")
        group = e.tag in (WPG + "wgp", WPG + "grpSp")
        properties = e.find(WPG + "grpSpPr" if group else WPS + "spPr")
        require(properties is not None, "缺少图形属性")
        trans = properties.find(qn("a:xfrm"))
        require(trans is not None and len(trans) == (4 if group else 2), "图形变换异常")
        from fractions import Fraction

        expected = ["off", "ext", "chOff", "chExt"] if group else ["off", "ext"]
        require(
            [v.tag for v in trans] == [qn("a:" + k) for k in expected],
            "图元变换顺序异常",
        )

        def coords(node, keys):
            require(
                all(
                    node.get(k, "").lstrip("-").isdigit() and len(node.get(k)) <= 12
                    for k in keys
                ),
                "图元坐标异常",
            )
            return [int(node.get(k)) for k in keys]

        offset = coords(trans[0], ("x", "y"))
        extent = coords(trans[1], ("cx", "cy"))
        require(min(extent) > 0, "图元尺寸无效")
        absolute = []
        for axis, (origin, scale, low, limit) in enumerate(frame):
            start = origin + offset[axis] * scale
            stop = start + extent[axis] * scale
            require(low <= start < stop <= limit, "图元复合变换后越界")
            absolute.append((start, stop))
        out = {"transform": [dict(v.attrib) for v in trans]}
        if group:
            child_origin = coords(trans[2], ("x", "y"))
            child_size = coords(trans[3], ("cx", "cy"))
            require(min(child_size) > 0, "组合坐标系无效")
            child_frame = []
            for axis, (start, stop) in enumerate(absolute):
                scale = Fraction(stop - start, child_size[axis])
                child_frame.append(
                    (start - child_origin[axis] * scale, scale, start, stop)
                )
            children = [
                read(v, depth + 1, child_frame)
                for v in e
                if v.tag in (WPS + "wsp", WPG + "grpSp")
            ]
            require(
                2 <= len(children) <= 32
                and len(children) + 2 + int(e.find(WPG + "cNvPr") is not None)
                == len(e),
                "组合子图元异常",
            )
            out["children"] = children
        else:
            geom = properties.find(qn("a:prstGeom"))
            color = properties.find(qn("a:solidFill") + "/" + qn("a:srgbClr"))
            require(
                geom is not None
                and geom.get("prst") in PRESETS
                and color is not None
                and properties.find(qn("a:ln") + "/" + qn("a:noFill")) is not None,
                "未知图元样式",
            )
            text = list(e.iter(qn("w:txbxContent")))
            require(
                len(text) <= 1 and bool(text) == (e.find(WPS + "txbx") is not None),
                "文本框异常",
            )
            body = e.find(WPS + "bodyPr")
            require(body is not None, "缺少文字布局")
            out.update(
                kind=geom.get("prst"), color=color.get("val"), body=dict(body.attrib)
            )
            out["text"] = [
                "".join(v.text or "" for v in p.iter(qn("w:t")))
                for p in e.iter(qn("w:p"))
            ]
        return out

    size = anchor.find(qn("wp:extent"))
    require(size is not None, "图形外框缺失")
    return read(data[0], 0, [(0, 1, 0, int(size.get(k, "0"))) for k in ("cx", "cy")])


def shadow(value):
    """Discard Office's compatibility cache only after checking the nested parts."""
    require(len(value) < 300000, "兼容负载过大")
    raw = base64.b64decode("".join(value.split()), validate=True)
    with ZipFile(BytesIO(raw)) as z:
        bounds(z, 4, 524288)
        names = set(z.namelist())
        required = {"[Content_Types].xml", "_rels/.rels", "drs/downrev.xml"}
        require(required <= names <= required | {"drs/e2oDoc.xml"}, "兼容负载部件异常")
        for key in names:
            tree = xml(z.read(key))
            if key == "_rels/.rels":
                targets = {
                    "drs/downrev.xml": "downRev",
                    "drs/e2oDoc.xml": "graphicFrameDoc",
                }
                require(
                    {v.get("Target") for v in tree} == names & targets.keys(),
                    "兼容部件关系不完整",
                )
                for r in tree:
                    require(
                        r.get("TargetMode", "Internal") == "Internal"
                        and r.get("Type")
                        == "http://schemas.microsoft.com/office/2006/relationships/"
                        + targets[r.get("Target")],
                        "兼容部件外链",
                    )
            elif key == "drs/e2oDoc.xml":
                passive(tree, ALLOWED | {qn("wp:e2oholder"), qn("wp:effectOffset")})
            elif key == "drs/downrev.xml":
                passive(tree, {qn("a:downRevStg"), qn("a:bounds")})
            else:
                require(
                    all(
                        ET.QName(n).localname in ("Types", "Default", "Override")
                        for n in tree.iter()
                    ),
                    "兼容类型表异常",
                )


def verify_fallback(modern, parent):
    """Match each coordinate space and sibling order, including nested groups."""

    def children(node):
        return [
            v
            for v in node
            if v.tag in (V + "group", V + "shape", V + "oval", V + "roundrect")
        ]

    def match(a, b):
        group = a.tag in (WPG + "wgp", WPG + "grpSp")
        trans = next(a.iter(qn("a:xfrm")))
        require((b.tag == V + "group") == group, "主备组合层级不一致")
        if b.getparent().tag == V + "group":
            style = dict(
                v.split(":", 1) for v in b.get("style", "").split(";") if ":" in v
            )
            for prop, coord, elem in (
                ("left", "x", 0),
                ("top", "y", 0),
                ("width", "cx", 1),
                ("height", "cy", 1),
            ):
                require(
                    abs(float(style.get(prop, "0")) * 100 - int(trans[elem].get(coord)))
                    <= 50,
                    "主备子图位置不一致",
                )
        if group:
            for attr, elem, keys in (
                ("coordorigin", 2, ("x", "y")),
                ("coordsize", 3, ("cx", "cy")),
            ):
                values = b.get(attr, "0,0").split(",")
                require(
                    len(values) == 2
                    and all(
                        abs(int(v) * 100 - int(trans[elem].get(k))) <= 50
                        for v, k in zip(values, keys, strict=True)
                    ),
                    "主备组合坐标系不一致",
                )
            parts = [v for v in a if v.tag in (WPG + "grpSp", WPS + "wsp")]
            legacy = children(b)
            require(len(parts) == len(legacy), "主备图元数量不一致")
            for x, y in zip(parts, legacy, strict=True):
                match(x, y)
        else:
            color = next(a.iter(qn("a:srgbClr"))).get("val")
            require(
                b.get("fillcolor", "").lower() == "#" + color.lower(), "主备颜色不一致"
            )
            kind = PRESETS[next(a.iter(qn("a:prstGeom"))).get("prst")]
            if kind.isdigit():
                require(
                    b.tag == V + "shape" and b.get("type") == "#_x0000_t" + kind,
                    "主备图元类型不一致",
                )
            else:
                require(
                    b.tag == V + kind and b.get("type") is None,
                    "主备基础图元类型不一致",
                )

    roots = children(parent)
    require(len(roots) == 1, "备用根图元不唯一")
    match(modern, roots[0])
    return roots[0]


def primary(root):
    """Use only on an in-memory working copy. Do not edit any source files."""
    for alt in list(root.iter(MC + "AlternateContent")):
        anchors = list(alt.iter(qn("wp:anchor")))
        if not anchors:
            continue
        require(
            len(alt) == 2
            and alt[0].tag == MC + "Choice"
            and alt[1].tag == MC + "Fallback"
            and len(anchors) == 1
            and len(alt[0]) == len(alt[1]) == 1
            and alt[0][0].tag == qn("w:drawing")
            and len(alt[0][0]) == 1
            and alt[0][0][0] is anchors[0]
            and alt[1][0].tag == qn("w:pict"),
            "无法核对绘图兼容分支",
        )
        anchor = anchors[0]
        shape = geometry(anchor)
        require(shape and alt[0].get("Requires") in ("wpg", "wps"), "兼容分支不支持")
        fallback = alt[1][0]
        passive(
            fallback,
            ALLOWED
            | {
                qn("w:pict"),
                *(
                    V + k
                    for k in [
                        "group",
                        "shape",
                        "oval",
                        "roundrect",
                        "shapetype",
                        "path",
                        "stroke",
                        "formulas",
                        "f",
                        "handles",
                        "h",
                        "textbox",
                    ]
                ),
            },
        )
        for e in fallback.iter():
            if e.get(O + "gfxdata"):
                shadow(e.get(O + "gfxdata"))
            style = e.get("style", "").lower()
            require(
                not any(
                    v in style for v in ("hidden", "url(", "rotation", "display:none")
                ),
                "兼容样式待核",
            )

        def texts(node):
            return [
                "".join(v.text or "" for v in p.iter(qn("w:t")))
                for p in node.iter(qn("w:p"))
            ]

        require(texts(anchor) == texts(fallback), "主备文字不一致")
        base = verify_fallback(anchor.find(".//" + qn("a:graphicData"))[0], fallback)
        styles = dict(
            v.split(":", 1) for v in base.get("style", "").split(";") if ":" in v
        )
        extent = anchor.find(qn("wp:extent"))
        for key, val in (
            ("width", extent.get("cx")),
            ("height", extent.get("cy")),
            ("margin-left", anchor.find(qn("wp:positionH"))[0].text),
            ("margin-top", anchor.find(qn("wp:positionV"))[0].text),
        ):
            require(
                abs(float(styles.get(key, "0").removesuffix("pt")) - int(val) / 12700)
                < 0.1,
                "主备位置或尺寸不一致",
            )
        alt.getparent().replace(alt, alt[0][0])
    return root
