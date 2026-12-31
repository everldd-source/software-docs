"""Only synthetic data for the local Word revision trial."""

from io import BytesIO

from binary_sheet import OLE_TYPE
from complex_trial import attach
from data_package import build, preview
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.part import Part
from docx.oxml.ns import qn
from objects import query


def materials(client, code, n):
    text = f"{client} {code} 复核记录\n" + "\n".join(
        ["核对交接表与图示。", "复读首次登记值。", "复查附件并交接。"][: n - 3]
    )
    csv = "文种,批次,复核示例克数\r\n" + "".join(
        f"{code},V1.{v},{1250 * (v - 3)}\r\n" for v in range(4, n + 1)
    )
    return {f"{code}-notes.txt": text.encode(), f"{code}-audit.csv": csv.encode()}


def append_package(p, name, payload, index):
    part = p.part
    run = p.add_run()
    attach(run, b"", "426577")
    obj = query(run._r, ".//w:object")[0]
    rid = qn("r:id")
    part.drop_rel(obj[-1].get(rid))
    part.drop_rel(obj[-2][0].get(rid))
    obj[-2][0].set(rid, part.get_or_add_image(BytesIO(preview(name, payload)))[0])
    obj[-2].set("id", f"_x0000_i{1300 + index}")
    obj[-1].set("ShapeID", obj[-2].get("id"))
    obj[-1].set("ProgID", "Package")
    obj[-1].set("ObjectID", f"_{1712345900 + index}")
    pkg = part.package
    data = build(name, payload)
    target = Part(
        pkg.next_partname("/word/embeddings/oleObject%d.bin"), OLE_TYPE, data, pkg
    )
    obj[-1].set(rid, part.relate_to(target, RT.OLE_OBJECT))


def deepen(anchor, n):
    from docx.oxml import parse_xml
    from docx.oxml.ns import nsdecls
    from drawings import WPG, G

    group = next(anchor.iter(WPG + "grpSp"))
    # Move the two original shapes into a scaled coordinate system.
    inner = parse_xml(
        f'<wpg:grpSp xmlns:wpg="{G}" {nsdecls("a")}><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="650000" cy="252000"/><a:chOff x="0" y="0"/><a:chExt cx="1300000" cy="504000"/></a:xfrm></wpg:grpSpPr></wpg:grpSp>'
    )
    left = next(
        group.iterchildren(
            tag="{http://schemas.microsoft.com/office/word/2010/wordprocessingShape}wsp"
        )
    )
    from drawing_trial import WPS, box

    marker = parse_xml(
        box(
            0,
            200000,
            200000,
            ["CE8533", "379587", "825B85"][n - 4],
            geom=["triangle", "hexagon", "plus"][n - 4],
        ).replace("<wps:wsp>", f'<wps:wsp xmlns:wps="{WPS}" {nsdecls("a", "w")}>')
    )
    next(marker.iter(qn("a:off"))).set("y", "152000")
    next(left.iter(qn("a:off"))).set("x", "240000")
    size = next(left.iter(qn("a:ext")))
    size.set("cx", "1060000")
    size.set("cy", "504000")
    group.replace(left, inner)
    inner.extend([marker, left])


def revise(doc, client, code, n):
    from attachments import embedded
    from baseline import require
    from docx.text.paragraph import Paragraph

    anchor_p = doc.tables[1]._tbl.getnext().getnext().getnext()
    deepen(query(anchor_p, ".//wp:anchor")[0], n)
    values = materials(client, code, n)
    if n == 4:
        p = doc.add_paragraph()
        anchor_p.addnext(p._p)
    else:
        p = Paragraph(anchor_p.getnext(), doc)
        old = [embedded(doc, obj) for obj in query(p._p, ".//w:object")]
        require(
            [(e["name"], e["text"].encode()) for e in old]
            == list(materials(client, code, n - 1).items()),
            "上轮交接附件变化",
        )
        for row in old:
            require(
                values[row["name"]].startswith(row["text"].encode()), "附件历史丢失"
            )
        for elem in query(p._p, ".//w:object"):
            doc.part.drop_rel(elem[-1].get(qn("r:id")))
            doc.part.drop_rel(elem[-2][0].get(qn("r:id")))
        p.clear()
    p.add_run("交接附件　")
    for i, (name, data) in enumerate(values.items()):
        if i:
            p.add_run("　")
        append_package(p, name, data, i)
    return values
