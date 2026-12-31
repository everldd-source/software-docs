"""Two fictional client DOCX forms and controlled manual-edit fixtures."""

from io import BytesIO

from baseline import require
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt, RGBColor
from docx.text.paragraph import Paragraph
from objects import query, regions
from PIL import Image, ImageDraw
from rules import inspect_doc
from word import blank, el, front, save

PROFILES = {
    "lake": ("澄湖资料中心", "18486B", "DEEDF7", "黑体", 25),
    "pine": ("松庭技术馆", "205647", "DCEFE6", "微软雅黑", 23),
}


def template(path, client):
    label, color, _shade, heading, margin = PROFILES[client]
    doc = blank(
        {
            "ink": color,
            "heading": heading,
            "margins": [25, margin, 25, margin],
            "size": 11.5,
            "table_size": 10,
            "line": 1.35,
            "levels": [[15, 12, 6], [13, 8, 4], [12, 6, 3], [11.5, 5, 2]],
        }
    )
    meta = {
        k: "{{" + k + "}}"
        for k in ["name", "number", "version", "title", "date", "organization"]
    }
    meta["sign"] = {
        "编写": "青岚软件组",
        "审核": "未签署",
        "会签": "未签署",
        "批准": "未签署",
    }
    meta["history"] = [["{{history}}", "", "", "", ""]]
    front(doc, meta)
    header = doc.sections[0].header.paragraphs[0]
    header.runs[0].text = label + "　·　模拟件\t{{number}}"
    header.runs[0].font.color.rgb = RGBColor.from_string(color)
    doc.paragraphs[0].runs[0].text = label + "　/　{{number}}\n{{version}}"
    doc.paragraphs[0].runs[0].font.color.rgb = RGBColor.from_string(color)
    for p in doc.paragraphs:
        if p.text == "{{title}}":
            p.runs[0].font.color.rgb = RGBColor.from_string(color)
    doc.core_properties.subject = client
    doc.add_paragraph("{{BODY}}")
    save(doc, path)


def apply_template(path, meta, theme, client, edition):
    doc = Document(path)
    label, color, shade, _, _ = PROFILES[client]
    require(
        doc.core_properties.subject == client and label in doc.paragraphs[0].text,
        "客户模板不符",
    )
    marks = [p for p in doc.paragraphs if p.text == "{{BODY}}"]
    require(
        len(marks) == 1 and doc.tables[0].cell(1, 0).text == "{{history}}",
        "模板插槽不唯一",
    )
    doc._element.body.remove(marks[0]._p)
    for p in [*doc.paragraphs, *doc.sections[0].header.paragraphs]:
        for r in p.runs:
            if "{{" in r.text:
                value = r.text
                for k, v in meta.items():
                    if isinstance(v, str):
                        value = value.replace("{{" + k + "}}", v)
                require("{{" not in value, "模板字段未替换")
                r.text = value
    table = doc.tables[0]
    history = meta["history"] + [
        [f"V1.{i}", "2026-12-31", "全文", reason, "软件组"]
        for i, reason in [
            (2, "修订未命中返回码"),
            (3, "修订重复登记返回码"),
            (4, "调整空查询应答"),
            (5, "调整同号应答"),
            (6, "修订未命中提示"),
        ]
        if edition >= i
    ]
    for i, values in enumerate(history, 1):
        row = table.rows[1] if i == 1 else table.add_row()
        for cell, value in zip(row.cells, values, strict=True):
            cell.text = value
            cell.paragraphs[0].style = "SD Cell"
    return doc, {**theme, "ink": color, "shade": shade}


def scope(client, code):
    return f"QL/{client}/{code}"


def marker(color):
    # Small native test asset: three connected stages, without external resources.
    icon = Image.new("RGB", (180, 42), "white")
    draw = ImageDraw.Draw(icon)
    draw.line((20, 21, 160, 21), fill="#9AAEB9", width=5)
    for x in (20, 90, 160):
        draw.ellipse((x - 15, 6, x + 15, 36), fill="#" + color)
    buffer = BytesIO()
    icon.save(buffer, "PNG")
    return buffer


def insert_card(doc, client, code, missing, duplicate, *, plain=False):
    toc = next(p for p in doc.paragraphs if p.text == "目　录")
    intro = (
        f"按盒号查询时，未命中返回 {missing}。重复登记时返回 {duplicate}。"
        if client == "lake"
        else f"找不到盒号时显示 {missing}。再次录入同一盒号时提示 {duplicate}。"
    )
    toc.insert_paragraph_before(intro, "SD Body")
    box = el("sdt")
    props = el("sdtPr")
    props.append(el("tag", val="SDOBJ/" + scope(client, code) + "/handover"))
    props.append(el("alias", val="现场交接"))
    props.append(el("id", val="921741"))
    box.append(props)
    block = el("sdtContent")
    box.append(block)
    t = doc.add_table(rows=2, cols=2)
    top = t.cell(0, 0).merge(t.cell(0, 1))
    top._tc.get_or_add_tcPr().append(el("shd", fill=PROFILES[client][2]))
    title = top.paragraphs[0].add_run("交接核对　" + code)
    title.bold = True
    title.font.size = Pt(10)
    t.cell(1, 0).paragraphs[0].add_run("取帧、登记、查询")
    p = t.cell(1, 1).paragraphs[0]
    p.add_run().add_picture(marker("777777"), width=Mm(18))
    p.add_run("   ")
    m = OxmlElement("m:oMath")
    r = OxmlElement("m:r")
    term = OxmlElement("m:t")
    term.text = "1 kg = 1000 g"
    r.append(term)
    m.append(r)
    p._p.append(m)
    if plain:
        t.rows[0]._tr.get_or_add_trPr().append(el("tblHeader"))
        toc._p.addprevious(t._tbl)
    else:
        block.append(t._tbl)
        toc._p.addprevious(box)


def edit(doc, client, code, edition):
    obj = regions(doc, scope(client, code))["handover"]
    p = Paragraph(query(obj, ".//w:p")[0], doc)
    if edition == 2:
        r = p.add_run("　" + ("双人复读盒号" if client == "lake" else "交班复核原值"))
        r.bold = True
        r.font.color.rgb = RGBColor.from_string(PROFILES[client][1])
        query(obj, ".//m:t")[0].text = "5 kg = 5000 g"
        img = query(obj, ".//a:blip")[0]
        rid, _ = doc.part.get_or_add_image(marker(PROFILES[client][1]))
        img.set(qn("r:embed"), rid)
    else:
        note = Paragraph(query(obj, ".//w:tr")[1].xpath(".//w:p")[0], doc)
        note.add_run("　逐项核实").italic = True


def audit_template(path):
    report = inspect_doc(path)
    require(not report["issues"] and not report["hidden_check"], "模板需核实")
