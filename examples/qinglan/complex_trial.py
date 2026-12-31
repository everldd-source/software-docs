"""Benign, locally created OOXML samples. No Office application or linked data."""

from io import BytesIO
from zipfile import ZIP_DEFLATED, ZipFile, ZipInfo

from customer import marker
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.part import Part
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Mm

XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def workbook(value):
    from xml.sax.saxutils import escape

    rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    sheet = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    package = "http://schemas.openxmlformats.org/package/2006"

    def links(kind, target):
        return (
            f'<Relationships xmlns="{package}/relationships">'
            f'<Relationship Id="rId1" Type="{rel}/{kind}" Target="{target}"/></Relationships>'
        )

    stream = BytesIO()
    with ZipFile(stream, "w") as z:

        def add(name, data):
            z.writestr(ZipInfo(name), data.encode(), compress_type=ZIP_DEFLATED)

        add(
            "[Content_Types].xml",
            f'<Types xmlns="{package}/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            f'<Override PartName="/xl/workbook.xml" ContentType="{XLSX}.main+xml"/>'
            f'<Override PartName="/xl/worksheets/sheet1.xml" ContentType="{XLSX[:-5]}worksheet+xml"/></Types>',
        )
        add("_rels/.rels", links("officeDocument", "xl/workbook.xml"))
        add(
            "xl/workbook.xml",
            f'<workbook xmlns="{sheet}" xmlns:r="{rel}"><sheets>'
            '<sheet name="交接" sheetId="1" r:id="rId1"/></sheets></workbook>',
        )
        add("xl/_rels/workbook.xml.rels", links("worksheet", "worksheets/sheet1.xml"))
        add(
            "xl/worksheets/sheet1.xml",
            f'<worksheet xmlns="{sheet}"><sheetData><row r="1">'
            f'<c r="A1" t="inlineStr"><is><t>{escape(value)}</t></is></c></row></sheetData></worksheet>',
        )
    return stream.getvalue()


def attach(run, payload, color):
    part = run.part
    pkg = part.package
    target = Part(
        pkg.next_partname("/word/embeddings/Sheet%d.xlsx"), XLSX, payload, pkg
    )
    book = part.relate_to(target, RT.PACKAGE)
    preview, _ = part.get_or_add_image(marker(color))
    run._r.append(
        parse_xml(f"""
    <w:object {nsdecls("w", "r")} xmlns:v="urn:schemas-microsoft-com:vml"
        xmlns:o="urn:schemas-microsoft-com:office:office" w:dxaOrig="1200" w:dyaOrig="280">
      <v:shape id="_x0000_i1026" type="#_x0000_t75" style="width:60pt;height:14.25pt" o:ole="">
        <v:imagedata r:id="{preview}" o:title=""/>
      </v:shape>
      <o:OLEObject Type="Embed" ProgID="Excel.Sheet.12" ShapeID="_x0000_i1026"
         DrawAspect="Content" ObjectID="_1712345689" r:id="{book}"/>
    </w:object>""")
    )


def floating(run, color, offset):
    inline = run.add_picture(marker(color), width=Mm(20))._inline
    anchor = parse_xml(f"""<wp:anchor {nsdecls("wp")} distT="0" distB="0" distL="114300"
        distR="114300" simplePos="0" relativeHeight="251658240" behindDoc="0"
        locked="0" layoutInCell="1" allowOverlap="1">
        <wp:simplePos x="0" y="0"/>
        <wp:positionH relativeFrom="column"><wp:posOffset>{offset}</wp:posOffset></wp:positionH>
        <wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>
        <wp:wrapSquare wrapText="bothSides"/></wp:anchor>""")
    anchor.insert(3, inline.find(qn("wp:extent")))
    for child in list(inline):
        anchor.append(child)
    inline.getparent().replace(inline, anchor)
    return anchor


def annotate(doc, client, name, n):
    from customer import PROFILES
    from docx.text.paragraph import Paragraph
    from objects import query

    if n == 4:
        p = doc.add_paragraph("随附交接单　")
        doc.tables[1]._tbl.getnext().addnext(p._p)
    else:
        p = Paragraph(doc.tables[1]._tbl.getnext().getnext(), doc)
        for child in query(p._p, "./w:r[w:drawing or w:object]"):
            for obj in query(child, "./w:object"):
                doc.part.drop_rel(obj[-1].get(qn("r:id")))
            p._p.remove(child)
    color = PROFILES[client][1]
    payload = workbook(f"{client} / {name} / 第{n - 3}次核对")
    attach(p.add_run(), payload, ["1E5971", "815F28", "246650"][n - 4])
    floating(p.add_run(), color, (100 + 7 * (n - 4)) * 36000)
    return payload
