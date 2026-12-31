"""Simulated customer edits. No object identifier or semantic dictionary is supplied."""

from baseline import require
from customer import PROFILES, marker
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor
from docx.text.paragraph import Paragraph
from objects import query

NOTES = [
    "一台机子只安排一位经办人，不安排两人同时登账。",
    "把程序放进只读目录也行，账本所在的工作目录得能落笔。",
    "换班时交代清楚账本存放处，不把工作库装进产品包。",
    "拿最轻和最重两端各试一次，两头都应收下。",
    "上回已经入账的盒子又送来了，别拿这回的读数顶掉头一笔。",
    "小到一克、大到五公斤，含这两头，按整克报数。",
    "秤送来的六个字符里，字母只认大写。",
    "没接外网，取数、入账和回查仍能在本机办完。",
    "盒签的字母要大写，后边跟足四位半角数字。",
    "碰上旧盒签，哪怕分量变了，也只认最早记下的数。",
    "登记前先看盒签合不合规，再核对秤交来的那串数。",
    "两盒同重并不犯规，同一盒签却不能占两行。",
    "把已记过的那盒换个分量再送一遍，随后查它，看到的应是头一次的读数。",
    "这趟故意送错的五串秤码，没有一串进账。",
    "程序和秤的指令文件是一套，少了后者不能完成取数。",
    "换上这一版，原来的账本仍按原来的列来读。",
    "查不到时别补一条零克的记录，先复读盒签。",
    "交接先停写，再把原账妥善留底。",
    "秤里设的天花板往下调，同样的输入就可能被挡回来。",
    "演练通过只说明约定的五件事做到了，不能据此给实物秤出精度证明。",
]


def equation(value):
    eq = OxmlElement("m:oMath")
    term = OxmlElement("m:r")
    text = OxmlElement("m:t")
    text.text = value
    term.append(text)
    eq.append(term)
    return eq


def revise(doc, client, letter, n):
    require(not doc._element.body.xpath(".//w:sdt"), "客户稿含预设控件")
    table = doc.tables[1]
    color = PROFILES[client][1]
    if n == 4:
        first = table.cell(0, 0).paragraphs[0]
        run = first.add_run("　" + ("值班复读" if client == "lake" else "交班确认"))
        run.bold = True
        run.font.color.rgb = RGBColor.from_string(color)
        image = query(table._tbl, ".//a:blip")[0]
        rid, _ = doc.part.get_or_add_image(marker(color))
        image.set(qn("r:embed"), rid)
        query(table._tbl, ".//m:oMath")[0].getparent().replace(
            query(table._tbl, ".//m:oMath")[0], equation("5 kg = 5000 g")
        )
        next_p = Paragraph(table._tbl.getnext(), doc)
        p = next_p.insert_paragraph_before(NOTES[ord(letter) - 65], "SD Body")
        p.paragraph_format.space_before = Pt(5)
        p.add_run("　换算示例　")
        p._p.append(equation("1250 g = 1.25 kg"))
    elif n == 6:
        p = Paragraph(table._tbl.getnext(), doc)
        (old,) = query(p._p, "./m:oMath")
        require(
            "".join(query(old, ".//m:t/text()")) == "2500 g = 2.5 kg", "二轮换算变化"
        )
        p._p.replace(old, equation("3750 g = 3.75 kg"))
        p.add_run("　换班复查。").italic = True
    else:
        table.cell(1, 0).paragraphs[0].add_run("　逐盒核实").italic = True
        p = Paragraph(table._tbl.getnext(), doc)
        require(NOTES[ord(letter) - 65] in p.text, "上轮文字丢失")
        # Word may split a single equation into several math runs.
        (old,) = query(p._p, "./m:oMath")
        require(
            "".join(query(old, ".//m:t/text()")) == "1250 g = 1.25 kg", "上轮公式变化"
        )
        p._p.replace(old, equation("2500 g = 2.5 kg"))
        p.add_run("　已复读。").bold = True
