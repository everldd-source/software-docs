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
