"""Native content, relationship remapping, and rejection without overwriting."""

import sys
import tempfile
import unittest
from io import BytesIO
from pathlib import Path

from docx import Document
from docx.oxml import OxmlElement
from docx.shared import Mm
from PIL import Image

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "software-docs/scripts"))
from objects import observed, regions, transfer
from word import el


def picture(color):
    data = BytesIO()
    Image.new("RGB", (8, 8), color).save(data, "PNG")
    return data


def example(path, color, client="A", extra=False):
    doc = Document()
    if extra:
        doc.add_picture(picture("yellow"), width=Mm(4))
    sdt = el("sdt")
    props = el("sdtPr")
    props.append(el("tag", val="SDOBJ/P/" + client + "/J/card"))
    sdt.append(props)
    body = el("sdtContent")
    sdt.append(body)
    t = doc.add_table(2, 2)
    cell = t.cell(0, 0).merge(t.cell(0, 1))
    p = cell.paragraphs[0]
    p.add_run("交接").bold = True
    p.add_run().add_picture(picture(color), width=Mm(4))
    math = OxmlElement("m:oMath")
    mr = OxmlElement("m:r")
    term = OxmlElement("m:t")
    term.text = "x=5"
    mr.append(term)
    math.append(mr)
    p._p.append(math)
    body.append(t._tbl)
    doc._element.body.insert(-1, sdt)
    doc.save(path)


class NativeObjects(unittest.TestCase):
    def setUp(self):
        tests = ROOT / "build/tests"
        tests.mkdir(parents=True, exist_ok=True)
        tmp = tempfile.TemporaryDirectory(dir=tests)
        self.addCleanup(tmp.cleanup)
        self.old, self.edit, self.new, self.out = [
            Path(tmp.name) / (k + ".docx") for k in ("old", "edit", "new", "merged")
        ]
        self.args = (self.old, self.edit, self.new, "P/A/J", self.out)
        example(self.old, "red")
        example(self.edit, "blue")
        example(self.new, "red", extra=True)

    def test_media_content_and_repeat(self):
        self.assertEqual(transfer(*self.args)["transferred"], ["card"])
        self.assertEqual(
            observed(Document(self.edit), "P/A/J"),
            observed(Document(self.out), "P/A/J"),
        )
        self.assertEqual(len(Document(self.out).inline_shapes), 2)
        self.assertEqual(
            Document(self.out).inline_shapes[0]._inline.docPr.name, "Picture 1"
        )
        again = self.out.with_name("again.docx")
        transfer(self.new, self.out, self.new, "P/A/J", again)
        self.assertEqual(
            observed(Document(again), "P/A/J"), observed(Document(self.out), "P/A/J")
        )

    def test_script_run_split(self):
        from docx.text.paragraph import Paragraph
        from objects import query

        doc = Document(self.old)
        before = observed(doc, "P/A/J")
        node = regions(doc, "P/A/J")["card"]
        p = Paragraph(query(node, ".//w:p")[0], doc)
        p.runs[0].text = "交"
        tail = p.add_run("接")
        tail.bold = True
        self.assertEqual(observed(doc, "P/A/J"), before)
        tail.italic = True
        self.assertNotEqual(observed(doc, "P/A/J"), before)

    def test_both_changed(self):
        example(self.new, "green")
        with self.assertRaisesRegex(ValueError, "冲突"):
            transfer(*self.args)
        self.assertFalse(self.out.exists())

    def test_scope_and_duplicate(self):
        example(self.edit, "blue", "B")
        with self.assertRaisesRegex(ValueError, "跨客户"):
            transfer(*self.args)
        doc = Document(self.old)
        from copy import deepcopy

        doc._element.body.insert(-1, deepcopy(regions(doc, "P/A/J")["card"]))
        doc.save(self.edit)
        with self.assertRaisesRegex(ValueError, "重复"):
            transfer(*self.args)

    def test_comments_preserved_in_original(self):
        doc = Document(self.edit)
        doc.add_comment(doc.add_paragraph("意见").runs[0], text="待定", author="模拟")
        doc.save(self.edit)
        with self.assertRaisesRegex(ValueError, "批注"):
            transfer(*self.args)
        self.assertFalse(self.out.exists())
        self.assertEqual(len(Document(self.edit).comments), 1)
