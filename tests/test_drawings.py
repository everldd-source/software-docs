"""Pass through Word data, never invoke or activate embedded servers."""

import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path[:0] = [str(ROOT / "software-docs/scripts"), str(ROOT / "examples/qinglan")]
from binary_sheet import build, office_layout, reconstruct
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from drawing_trial import add_legacy, add_shape
from drawings import MC, V, primary
from lxml import etree as ET
from objects import query
from reading import passages
from unmarked import proposal, reconcile, snapshot


class Native(unittest.TestCase):
    def setUp(self):
        base = ROOT / "build/tests"
        base.mkdir(exist_ok=True, parents=True)
        tmp = tempfile.TemporaryDirectory(dir=base)
        self.addCleanup(tmp.cleanup)
        self.work = Path(tmp.name)

    def test_two_layouts_and_rejected_bytes(self):
        rows = [["盒号", "说明"], ["X0037", "已交接"]]
        original = build(rows)
        expected = office_layout(original)
        for data in original, expected:
            self.assertEqual(reconstruct(data), (expected, rows))
            for offset in [0, 64, 512, 1028, 1244, 3030, 4766, 5376]:
                bad = bytearray(data)
                bad[offset] ^= 1
                with self.assertRaises(ValueError):
                    reconstruct(bytes(bad))
        for bad in [original + b"extra", original[:300], build([["=1+1"]])]:
            with self.assertRaises(ValueError):
                reconstruct(bad)

    def test_sheet_and_textbox_survive(self):
        paths = []
        for i in range(3):
            d = Document()
            d.add_paragraph("核对")
            p = d.add_paragraph()
            add_legacy(p, "lake", "SUM", 4 + i % 2)
            add_shape(p, True, 4 + i % 2, "335577")
            add_shape(p, False, 4 + i % 2, "335577")
            d.add_paragraph("后文")
            f = self.work / f"{i}.docx"
            d.save(f)
            paths.append(f)
        out = self.work / "merged.docx"
        with self.assertRaises(ValueError):
            reconcile(*paths, out)
        proof = proposal(*paths)
        proof["approved"] = True
        reconcile(*paths, out, decision=proof)
        self.assertEqual(snapshot(Document(out)), snapshot(Document(paths[1])))
        text = "".join(v[-1] for v in passages(out))
        self.assertEqual(text.count("保留首次登记值"), 1)
        self.assertIn("再次复核", text)
        self.assertNotIn("初次交接", text)

    def test_unsafe_shape_and_rotation(self):
        for attr in ("rot", qn("r:link"), "flipH"):
            d = Document()
            add_shape(d.add_paragraph(), True, 4, "123456")
            query(d._element, ".//a:xfrm")[0].set(attr, "1")
            with self.assertRaises(ValueError):
                snapshot(d)

    def test_alternate_text_disagreement(self):
        d = Document()
        p = d.add_paragraph()
        add_shape(p, False, 4, "123456")
        drawing = query(p._p, ".//w:drawing")[0]
        alt = ET.Element(MC + "AlternateContent")
        drawing.getparent().replace(drawing, alt)
        choice = ET.SubElement(alt, MC + "Choice", Requires="wps")
        choice.append(drawing)
        fallback = ET.SubElement(alt, MC + "Fallback")
        pict = OxmlElement("w:pict")
        fallback.append(pict)
        shape = ET.SubElement(pict, V + "shape")
        with self.assertRaisesRegex(ValueError, "主备文字"):
            primary(p._p)
        shape.set(qn("r:id"), "rId7")
        with self.assertRaisesRegex(ValueError, "链接"):
            primary(p._p)

    def test_mixed_book_and_noncanonical_records(self):
        import datetime
        from struct import unpack_from

        import xlwt
        from binary_sheet import build_book
        from drawing_trial import ledger

        tables = ledger("pine", "STR", 6)
        tables["历史"] = [[-12, True, False, 3.145], [-0.25, 0, 2, 9.875]]
        raw = build_book(tables)
        self.assertGreater(len(raw), 5632)
        for blob in raw, office_layout(raw):
            clean, values = reconstruct(blob)
            self.assertEqual(values, tables)
            self.assertIs(values["历史"][0][1], True)
            self.assertEqual(clean, office_layout(raw))
        from io import BytesIO

        book = xlwt.Workbook()
        book.add_sheet("登记").write(
            0, 0, datetime.date(2026, 1, 1), xlwt.easyxf(num_format_str="YYYY-MM-DD")
        )
        buf = BytesIO()
        book.save(buf)
        for corrupt in [
            buf.getvalue(),
            build([[xlwt.Formula("1+1")]]),
            build_book({"甲": [[1]], "乙": [["@外部"]]}),
            build_book({"登记": [[1]] * 257}),
        ]:
            with self.assertRaises(ValueError):
                reconstruct(corrupt)
        pos = 512
        changes = {0x205: 7, 0x85: 4, 0xFD: 6}
        while changes:
            tag, size = unpack_from("<HH", raw, pos)
            if tag in changes:
                bad = bytearray(raw)
                bad[pos + 4 + changes.pop(tag)] ^= 1
                with self.assertRaises(ValueError):
                    reconstruct(bad)
            pos += 4 + size

    def test_nested_group_and_unsupported_child(self):
        from drawings import WPG

        doc = Document()
        add_shape(doc.add_paragraph(), True, 5, "285577", nested=True)
        tree = snapshot(doc)[0]["floating"][0]["drawing"]
        self.assertEqual(tree["children"][0]["children"][1]["kind"], "diamond")
        sub = next(doc._element.iter(WPG + "grpSp"))
        sub.remove(sub[-1])
        with self.assertRaises(ValueError):
            snapshot(doc)
