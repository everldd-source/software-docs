"""Three clean Word templates, generated from separate customer style briefs."""

import word
from docx import Document
from docx.oxml import OxmlElement
from docx.shared import Mm
from forms import write
from PIL import Image, ImageDraw, ImageFont

THEMES = {
    "PV": {
        "ink": "183E69",
        "shade": "DCE9F6",
        "margins": [25, 24, 25, 28],
        "font": "宋体",
        "size": 12,
        "line": 1.4,
    },
    "NX": {
        "ink": "165448",
        "shade": "D9EEE6",
        "margins": [26, 23, 26, 23],
        "font": "微软雅黑",
        "heading": "微软雅黑",
        "size": 11,
        "line": 1.30,
        "latin": "Arial",
    },
    "MD": {
        "ink": "6B3227",
        "shade": "F5E3D5",
        "margins": [25, 28, 25, 30],
        "font": "仿宋",
        "heading": "楷体",
        "size": 12,
        "line": 1.5,
    },
}


def make(folder, code, s, history):
    theme = THEMES[code]
    write(folder / "theme.yaml", theme)
    template = word.blank(theme)
    word.front(
        template,
        {
            "name": "{{name}}",
            "number": "{{number}}",
            "version": "{{version}}",
            "title": "{{title}}",
            "organization": "{{organization}}",
            "date": "{{date}}",
            "sign": dict.fromkeys(["编写", "审核", "会签", "批准"], "演练未签署"),
            "history": history,
        },
    )
    head = template.sections[0].header.paragraphs[0]
    head.runs[0].text = s["client"] + "　|　接口集成评价"
    head.runs[-1].text = "\t" + code + "　审阅稿"
    template.add_paragraph("{{BODY}}")
    word.save(template, folder / "template.docx")
    image = Image.new("RGB", (1450, 198), "white")
    draw = ImageDraw.Draw(image)
    ink = "#" + theme["ink"]
    font = ImageFont.truetype("msyh.ttc", 34)
    for i, label in enumerate((s["actor"], s["api"], "响应核对")):
        x, y = [(10, 330), (422, 1028), (1120, 1440)][i]
        draw.rounded_rectangle(
            [x, 26, y, 164], 16, fill="#" + theme["shade"], outline=ink, width=3
        )
        draw.text(((x + y) // 2, 94), label, font=font, fill=ink, anchor="mm")
        if i < 2:
            draw.line([y + 9, 95, y + 77, 95], width=5, fill=ink)
            draw.polygon([(y + 77, 95), (y + 57, 83), (y + 57, 107)], fill=ink)
    image.save(folder / "route.png")


def illustrate(docx, graphic, doc_id):
    doc = Document(docx)
    doc.sections[0].header.paragraphs[0].runs[-1].text = "\t" + doc_id + "　审阅稿"
    for p in doc.paragraphs:
        if p.text == "接口路径见图。":
            p.clear().add_run().add_picture(str(graphic), width=Mm(133))
            p.alignment = 1
            p.paragraph_format.keep_with_next = True
        if p.text == "样例符合率计算式":
            p.clear()
            math = OxmlElement("m:oMath")
            run = OxmlElement("m:r")
            text = OxmlElement("m:t")
            text.text = "3 ÷ 3 × 100% = 100%"
            run.append(text)
            math.append(run)
            p._p.append(math)
    doc.save(docx)
