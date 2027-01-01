"""Editable DOCX components. No customer data is embedded in the base layout."""

import re
from copy import deepcopy
from pathlib import Path

from clauses import STAMP
from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt, RGBColor
from forms import digest, read
from rules import REF, blocks, inspect_doc


def el(tag, **attrs):
    obj = OxmlElement("w:" + tag)
    for k, v in attrs.items():
        obj.set(qn("w:" + k), str(v))
    return obj


def save(doc, path):
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("xb") as f:
        doc.save(f)


def field(p, cmd):
    p.add_run()._r.append(el("fldChar", fldCharType="begin", dirty="true"))
    instr = el("instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " " + cmd + " "
    p.add_run()._r.append(instr)
    p.add_run()._r.append(el("fldChar", fldCharType="separate"))
    p.add_run()._r.append(el("fldChar", fldCharType="end"))


def bookmark(p, key):
    name = "SD" + digest(key)[:28]
    n = int(digest(key)[:7], 16)
    p._p.insert(1 if p._p.pPr is not None else 0, el("bookmarkStart", id=n, name=name))
    p._p.append(el("bookmarkEnd", id=n))


def font(style, cn, latin, size, bold=False, ink="111111"):
    style.font.name = latin
    style.font.size = Pt(size)
    style.font.bold = bold
    style.font.color.rgb = RGBColor.from_string(ink)
    f = style.element.get_or_add_rPr().rFonts
    for k in list(f.attrib):
        if "theme" in k.lower():
            del f.attrib[k]
    f.set(qn("w:eastAsia"), cn)


def numbering(doc):
    root = doc.part.numbering_part.element
    aid = 1 + max(
        int(x.get(qn("w:abstractNumId"))) for x in root.findall(qn("w:abstractNum"))
    )
    abstract = el("abstractNum", abstractNumId=aid)
    abstract.append(el("multiLevelType", val="multilevel"))
    for i in range(9):
        level = el("lvl", ilvl=i)
        level.extend(
            [
                el("start", val=1),
                el("numFmt", val="decimal"),
                el("pStyle", val="Heading" + str(i + 1)),
                el("suff", val="space"),
                el("lvlText", val=".".join("%" + str(x + 1) for x in range(i + 1))),
                el("lvlJc", val="left"),
            ]
        )
        abstract.append(level)
    root.insert(0, abstract)
    num = root.add_num(aid)
    for i in range(9):
        pr = doc.styles[f"Heading {i + 1}"].element.get_or_add_pPr().get_or_add_numPr()
        pr.get_or_add_numId().val = num.numId
        pr.get_or_add_ilvl().val = i


def blank(theme=None):
    cfg = read(REF / "layout.yaml") | (theme or {})
    doc = Document()
    doc.core_properties.author = ""
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Mm(210), Mm(297)
    sec.top_margin, sec.right_margin, sec.bottom_margin, sec.left_margin = map(
        Mm, cfg["margins"]
    )
    sec.header_distance = sec.footer_distance = Mm(15)
    base = doc.styles["Normal"]
    font(base, cfg["font"], cfg["latin"], cfg["size"])
    pf = base.paragraph_format
    pf.line_spacing = cfg["line"]
    pf.space_after = Pt(0)
    pf.widow_control = True
    for i in range(9):
        size, before, after = cfg["levels"][min(i, len(cfg["levels"]) - 1)]
        st = doc.styles[f"Heading {i + 1}"]
        font(
            st,
            cfg["heading"] if i < 3 else cfg["font"],
            cfg["latin"],
            size,
            True,
            cfg["ink"],
        )
        pf = st.paragraph_format
        pf.keep_with_next = True
        pf.keep_together = True
        pf.space_before, pf.space_after = Pt(before), Pt(after)
    for name, sz, bold in [
        ("Title", 20, True),
        ("Caption", 10.5, False),
        ("SD Body", cfg["size"], False),
        ("SD Cell", cfg["table_size"], False),
        ("SD Front", 16, True),
        ("SD Small", 9, False),
    ]:
        st = (
            doc.styles[name]
            if name in doc.styles
            else doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
        )
        st.base_style = base
        font(
            st,
            cfg["heading"] if bold else cfg["font"],
            cfg["latin"],
            sz,
            bold,
            cfg["ink"],
        )
        st.font.italic = False
        for border in st.element.xpath("./w:pPr/w:pBdr"):
            border.getparent().remove(border)
        pf = st.paragraph_format
        if name in ("Caption", "Title", "SD Front"):
            pf.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pf.space_before, pf.space_after = Pt(6), Pt(9)
            pf.keep_with_next = True
        if name == "SD Body":
            pf.first_line_indent = Pt(cfg["size"] * 2)
            pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        if name in ("SD Cell", "SD Small"):
            pf.line_spacing = 1.15
            pf.space_before = pf.space_after = Pt(2)
    numbering(doc)
    return doc


def table(doc, rows, widths=None, shade="EAEAEA"):
    n = len(rows[0])
    if not n or any(len(r) != n for r in rows):
        raise ValueError("表格列数不一致")
    t = doc.add_table(rows=len(rows), cols=n)
    t.autofit = False
    t.rows[0]._tr.get_or_add_trPr().append(el("tblHeader"))
    borders = el("tblBorders")
    for side in ("top", "bottom", "left", "right", "insideH", "insideV"):
        borders.append(
            el(
                side,
                val="single",
                sz=4 if side.startswith("inside") else 6,
                color="555555",
            )
        )
    t._tbl.tblPr.append(borders)
    if not widths:
        widths = [min(36, max(5, max(len(str(r[i])) for r in rows))) for i in range(n)]
    sec = doc.sections[-1]
    total = sec.page_width - sec.left_margin - sec.right_margin
    for col, w in zip(t.columns, widths):
        col.width = int(total * w / sum(widths))
    for j, (row, values) in enumerate(zip(t.rows, rows)):
        if max(len(str(x)) for x in values) < 200:
            row._tr.get_or_add_trPr().append(el("cantSplit"))
        for i, (cell, text) in enumerate(zip(row.cells, values)):
            cell.width = t.columns[i].width
            p = cell.paragraphs[0]
            p.style = "SD Cell"
            p.paragraph_format.keep_with_next = j == 0
            p.add_run(str(text)).bold = j == 0
            if not j:
                cell._tc.get_or_add_tcPr().append(el("shd", fill=shade))
            if not j or len(str(text)) < 7:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            if len(str(text)) < 25:
                cell.vertical_alignment = 1
    return t


def pages(sec, fmt, start=None):
    pr = sec._sectPr
    num = pr.find(qn("w:pgNumType"))
    if num is None:
        num = el("pgNumType")
        pr.insert_element_before(num, "w:cols", "w:docGrid")
    num.set(qn("w:fmt"), fmt)
    if start:
        num.set(qn("w:start"), str(start))
    else:
        num.attrib.pop(qn("w:start"), None)


def centered(doc, text, size, space=0):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(space)
    r = p.add_run(text)
    r.font.size = Pt(size)
    if size > 16:
        r._r.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "黑体")
        r.bold = True
    return p


def front(doc, meta):
    project = meta["name"]
    number = meta["number"]
    sec = doc.sections[0]
    pages(sec, "lowerRoman", 1)
    sec.different_first_page_header_footer = True
    for footer in (sec.first_page_footer, sec.footer):
        p = footer.paragraphs[0]
        p.style = "SD Small"
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        field(p, "PAGE")
    p = sec.header.paragraphs[0]
    p.style = "SD Small"
    p.paragraph_format.tab_stops.add_tab_stop(
        sec.page_width - sec.left_margin - sec.right_margin, WD_TAB_ALIGNMENT.RIGHT
    )
    identity = number
    if meta.get("volume"):
        identity += "　" + meta["volume"]
    p.add_run(project + "\t" + identity)
    border = el("pBdr")
    border.append(el("bottom", val="single", sz=4, space=4, color="555555"))
    p._p.get_or_add_pPr().append(border)
    if meta.get("classification"):
        doc.add_paragraph("密级　" + meta["classification"])
    p = doc.add_paragraph(identity + "\n" + meta["version"])
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    centered(doc, project, 22, 75)
    centered(doc, meta["title"], 30, 12)
    for i, k in enumerate(["编写", "审核", "会签", "批准"]):
        centered(
            doc,
            k + "　" + meta.get("sign", {}).get(k, "________________"),
            14,
            65 if not i else 6,
        )
    centered(doc, meta.get("organization", ""), 16, 50)
    centered(doc, meta.get("date", ""), 14)
    p = doc.add_paragraph("修改记录", "SD Front")
    p.paragraph_format.page_break_before = True
    table(
        doc,
        [["版本", "日期", "修改章节", "内容及原因", "修改人"]]
        + meta.get("history", [[""] * 5]),
        [13, 20, 16, 38, 13],
    )
    p = doc.add_paragraph("目　录", "SD Front")
    p.paragraph_format.page_break_before = True
    p.paragraph_format.line_spacing = 1.0
    p.paragraph_format.space_before = Pt(0)
    field(doc.add_paragraph(), r'TOC \o "1-9" \h \z \u')
    sec = doc.add_section(WD_SECTION.NEW_PAGE)
    # Avoid reserving a full body line for the empty section break after the TOC.
    doc.paragraphs[-1].paragraph_format.line_spacing = Pt(1)
    sec.different_first_page_header_footer = False
    pages(sec, "decimal", 1)


def add_body(doc, md, root, cfg):
    for key, chunk in blocks(md).items():
        lines = chunk.splitlines()
        head = re.fullmatch(r"(#{1,9}) [\d.]+ (.+)", lines[0])
        if not head:
            raise ValueError("标题必须带层级和编号 " + key)
        # Appendix T starts at 5.2 without a numbered 5.1. Override only this run.
        if md.startswith("<!-- rules:SDSR:") and re.fullmatch(r"5\.(?:[2-9]|10)", key):
            p = doc.add_heading(key + " " + head[2], len(head[1]))
            p._p.get_or_add_pPr().get_or_add_numPr().get_or_add_numId().val = 0
        else:
            p = doc.add_heading(head[2], len(head[1]))
        bookmark(p, key)
        rows = []
        for line in lines[1:] + [""]:
            if line.startswith("|") and line.endswith("|"):
                if not re.fullmatch(r"[| :\-]+", line):
                    rows.append([x.strip() for x in line[1:-1].split("|")])
                continue
            if rows:
                table(doc, rows, shade=cfg["shade"])
                rows = []
            if not line.strip():
                continue
            img = re.fullmatch(r"!\[(.+?)\]\((.+)\)", line)
            if img:
                path = (root / img[2]).resolve()
                if not path.is_relative_to(root) or path.suffix.lower() not in (
                    ".png",
                    ".jpg",
                    ".jpeg",
                ):
                    raise ValueError("仅允许当前文稿目录内的本地图")
                p = doc.add_paragraph()
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p.paragraph_format.keep_with_next = True
                pic = p.add_run().add_picture(str(path), width=Mm(140))
                if pic.height > Mm(180):
                    pic.width = int(pic.width * Mm(180) / pic.height)
                    pic.height = Mm(180)
                line = "图题 " + img[1]
            if line.startswith(("图题 ", "表题 ")):
                p = doc.add_paragraph(style="Caption")
                p.add_run(line[0])
                field(p, r"STYLEREF 1 \s")
                p.add_run("-")
                field(p, "SEQ " + line[0] + r" \* ARABIC \s 1")
                p.add_run("　" + line[3:])
                p.paragraph_format.keep_with_next = line.startswith("表")
            elif line in ("[横向]", "[纵向]"):
                sec = doc.add_section(WD_SECTION.NEW_PAGE)
                landscape = line == "[横向]"
                sec.orientation = int(landscape)
                sec.page_width, sec.page_height = (
                    (Mm(297), Mm(210)) if landscape else (Mm(210), Mm(297))
                )
                pages(sec, "decimal")
            else:
                p = doc.add_paragraph(style="SD Body")
                for i, s in enumerate(re.split(r"\[\[([A-Za-z0-9_.-]+)\]\]", line)):
                    if i % 2:
                        field(p, "REF SD" + digest(s)[:28] + r" \h")
                    else:
                        p.add_run(s)


def sample_styles(path):
    doc = Document(path)
    sec = doc.sections[0]
    result = {
        "margins": [
            round(x.mm, 2)
            for x in (
                sec.top_margin,
                sec.right_margin,
                sec.bottom_margin,
                sec.left_margin,
            )
            if x
        ]
    }
    if len(result["margins"]) != 4:
        del result["margins"]
    for role, key in [("Normal", "font"), ("Heading 1", "heading")]:
        if role not in doc.styles:
            continue
        st = doc.styles[role]
        f = st.element.xpath("./w:rPr/w:rFonts")
        if f and f[0].get(qn("w:eastAsia")):
            result[key] = f[0].get(qn("w:eastAsia"))
        elif (
            not f
            and role == "Heading 1"
            and st.base_style is not None
            and st.base_style.name == "Normal"
            and "font" in result
        ):
            result[key] = result["font"]
        if role == "Normal":
            if st.font.size:
                result["size"] = st.font.size.pt
            else:
                defaults = doc.styles.element.xpath(
                    "./w:docDefaults/w:rPrDefault/w:rPr/w:sz/@w:val"
                )
                if defaults:
                    result["size"] = int(defaults[0]) / 2
            if st.font.name:
                result["latin"] = st.font.name
            spacing = st.paragraph_format.line_spacing
            if isinstance(spacing, float):
                result["line"] = spacing
    return result


def generate(mdfile, meta, out, layout=None, template=None):
    cfg = read(REF / "layout.yaml") | (read(layout) if layout else {})
    doc = blank(cfg)
    if template:
        # Explicitly approved clean, empty DOCX with one body insertion point.
        report = inspect_doc(template)
        if report["issues"] or report["hidden_check"]:
            raise ValueError("请先审核模板外链、隐藏内容和修订")
        target = Document(template)
        marks = [p for p in target.paragraphs if p.text.strip() == "{{BODY}}"]
        if len(marks) != 1:
            raise ValueError("原样模式需要唯一的 {{BODY}} 正文段落")
        for style in doc.styles:
            if style.name.startswith("SD ") and style.name not in target.styles:
                target.styles.element.append(deepcopy(style.element))
        for p in list(target.paragraphs) + [
            p
            for t in target.tables
            for row in t.rows
            for cell in row.cells
            for p in cell.paragraphs
        ]:
            for r in p.runs:
                for k in ("name", "number", "version", "title", "date", "organization"):
                    marker = "{{" + k + "}}"
                    if marker in r.text:
                        r.text = r.text.replace(marker, meta.get(k, ""))
        doc = target
        start = len(doc._element.body) - 1
    else:
        front(doc, meta)
    mdfile = Path(mdfile)
    md = mdfile.read_text(encoding="utf-8-sig")
    add_body(doc, md, mdfile.resolve().parent, cfg)
    if template:
        for node in list(doc._element.body)[start:-1]:
            marks[0]._p.addprevious(node)
        marks[0]._p.getparent().remove(marks[0]._p)
    doc.core_properties.identifier = digest([meta, md])
    stamp = STAMP.match(md)
    if stamp:
        doc.core_properties.version = stamp[1]
    save(doc, out)
