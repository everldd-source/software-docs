"""Simulated customer edits made on local, generated Word drafts only."""

from binary_sheet import OLE_TYPE, build, build_book, office_layout, reconstruct
from complex_trial import attach
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.part import Part
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from objects import query

WPS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
WPG = "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"


def box(x, width, height, color, text="", geom="rect"):
    tx = ""
    if text:
        tx = f"""<wps:txbx><w:txbxContent><w:p>
           <w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:jc w:val="center"/></w:pPr>
           <w:r><w:rPr><w:b/><w:color w:val="FFFFFF"/><w:sz w:val="18"/></w:rPr><w:t>{text}</w:t></w:r>
           </w:p></w:txbxContent></wps:txbx>"""
    return f"""<wps:wsp><wps:cNvSpPr txBox="{int(bool(text))}"/><wps:spPr>
        <a:xfrm><a:off x="{x}" y="0"/><a:ext cx="{width}" cy="{height}"/></a:xfrm>
        <a:prstGeom prst="{geom}"><a:avLst/></a:prstGeom>
        <a:solidFill><a:srgbClr val="{color}"/></a:solidFill><a:ln><a:noFill/></a:ln>
        </wps:spPr>{tx}<wps:bodyPr lIns="0" tIns="0" rIns="0" bIns="0" anchor="ctr"><a:noAutofit/></wps:bodyPr>
        </wps:wsp>"""


def add_shape(p, group, n, color, *, nested=False):
    width = 1800000 if group else 2196000
    height = 252000
    off = 1260000 if group else 3276000
    label = ["初次交接", "再次复核", "终次复核"][n - 4]
    number = 21 if group else 22
    if group:
        content = f"""<wpg:wgp><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm>
        <a:off x="0" y="0"/><a:ext cx="{width}" cy="{height}"/>
        <a:chOff x="0" y="0"/><a:chExt cx="{width}" cy="{height}"/>
        </a:xfrm></wpg:grpSpPr>
        {box(0, 650000, height, color, "登记")}{box(680000, 440000, height, ["B07B31", "3B8B82", "825B85"][n - 4], geom="rightArrow")}
        {box(1150000, 650000, height, color, "核对")}</wpg:wgp>"""
        if nested:
            marker = ["chevron", "diamond", "rightArrow"][n - 4]
            content = content.replace('prst="rightArrow"', f'prst="{marker}"')
            # The leading state and its transition move as one sub-group.
            prefix = '<wpg:grpSp><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1120000" cy="252000"/><a:chOff x="0" y="0"/><a:chExt cx="1120000" cy="252000"/></a:xfrm></wpg:grpSpPr>'
            content = content.replace("<wps:wsp>", prefix + "<wps:wsp>", 1)
            cut = content.rfind("<wps:wsp>")
            content = content[:cut] + "</wpg:grpSp>" + content[cut:]
    else:
        content = box(0, width, height, color, label + " · 保留首次登记值")
    drawing = parse_xml(f"""<w:drawing {nsdecls("w", "a", "wp")} xmlns:wps="{WPS}" xmlns:wpg="{WPG}">
        <wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="{251659000 + number}"
        behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>
        <wp:positionH relativeFrom="column"><wp:posOffset>{off}</wp:posOffset></wp:positionH>
        <wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>
        <wp:extent cx="{width}" cy="{height}"/><wp:wrapNone/>
        <wp:docPr id="{number}" name="交接示意 {number}"/><wp:cNvGraphicFramePr/>
        <a:graphic><a:graphicData uri="{WPG if group else WPS}">{content}</a:graphicData></a:graphic>
        </wp:anchor></w:drawing>""")
    p.add_run()._r.append(drawing)


def ledger(client, code, n):
    return {
        "登记": [["客户", "文种", "复核轮次"], [client, code, str(n - 3)]],
        "交接记录": [["版本", "复称示例（克）", "已复读"]]
        + [[f"V1.{i}", (i - 3) * 1250, i >= 5] for i in range(4, n + 1)],
        "抽查明细": [["样例", "毛重（千克）", "皮重（千克）", "保留首笔"]]
        + [[f"B{i:04}", 1.125 + i * 0.125, 0.125, True] for i in range(1, 41)],
    }


def add_legacy(p, client, code, n, sheets=None):
    rows = [["客户", "文种", "复核轮次"], [client, code, str(n - 3)]]
    data = office_layout(build_book(sheets) if sheets else build(rows))
    run = p.add_run()
    attach(run, b"", "486577")
    obj = query(run._r, ".//w:object")[0]
    obj[-2].set("id", "_x0000_i1210")
    obj[-1].set("ShapeID", "_x0000_i1210")
    obj[-1].set("ObjectID", "_1712345412")
    obj[-1].set("ProgID", "Excel.Sheet.8")
    d = p.part
    d.drop_rel(obj[-1].get(qn("r:id")))
    pkg = d.package
    part = Part(
        pkg.next_partname("/word/embeddings/oleObject%d.bin"), OLE_TYPE, data, pkg
    )
    obj[-1].set(qn("r:id"), d.relate_to(part, RT.OLE_OBJECT))
    return data


def revise_native(doc, client, code, n, *, portfolio=False):
    from baseline import require
    from customer import PROFILES
    from docx.shared import Pt
    from docx.text.paragraph import Paragraph
    from drawings import primary

    end = doc.tables[1]._tbl.getnext().getnext()
    color = PROFILES[client][1]
    sheets = ledger(client, code, n) if portfolio else None
    if n == 4:
        p = doc.add_paragraph()
        end.addnext(p._p)
        p.paragraph_format.line_spacing = Pt(35)
    else:
        p = Paragraph(end.getnext(), doc)
        primary(p._p)
        require(len(query(p._p, ".//wp:anchor")) == 2, "上轮图形丢失")
        if portfolio:
            rid = query(p._p, ".//w:object")[0][-1].get(qn("r:id"))
            _, old = reconstruct(doc.part.rels[rid].target_part.blob)
            require(old == ledger(client, code, n - 1), "上轮交接工作簿不一致")
            old["登记"][1][2] = str(n - 3)
            old["交接记录"].append(sheets["交接记录"][-1])
            sheets = old
        for run in query(p._p, "./w:r[w:object or w:drawing]"):
            for obj in query(run, ".//w:object"):
                doc.part.drop_rel(obj[-1].get(qn("r:id")))
            p._p.remove(run)
    payload = add_legacy(p, client, code, n, sheets)
    add_shape(p, True, n, color, nested=portfolio)
    add_shape(p, False, n, color)
    return payload
