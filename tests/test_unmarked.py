"""A real Word table, math and image, without a machine-readable anchor."""

import sys
import tempfile
import unittest
from pathlib import Path

from docx import Document
from docx.shared import Mm
from test_objects import example, picture

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "software-docs/scripts"))
from objects import query
from unmarked import reconcile, snapshot


class Unmarked(unittest.TestCase):
    def adjacent(self, two=False):
        from docx.oxml import OxmlElement

        for path in self.args[:3]:
            d = Document()
            d.add_paragraph("开始")
            for key in ["A", "B"] if two else ["A"]:
                table = d.add_table(1, 2)
                table.cell(0, 0).merge(table.cell(0, 1)).text = (
                    "新表" if path == self.c else "原表"
                ) + key
                p = d.add_paragraph()
                eq = OxmlElement("m:oMath")
                r = OxmlElement("m:r")
                t = OxmlElement("m:t")
                t.text = key + ("=2" if path == self.b else "=1")
                r.append(t)
                eq.append(r)
                p._p.append(eq)
                d.add_paragraph("结束" + key)
            d.save(path)

    def test_adjacent_independent_changes(self):
        self.adjacent()
        reconcile(*self.args)
        result = snapshot(Document(self.out))
        self.assertEqual(result[0], snapshot(Document(self.c))[0])
        self.assertEqual(result[1], snapshot(Document(self.b))[1])

    def test_adjacent_structural_changes(self):
        from copy import deepcopy

        for operation in (
            "delete",
            "space",
            "duplicate",
            "anchor",
            "conflict",
            "client",
        ):
            self.adjacent()
            d = Document(self.c)
            obj = d.paragraphs[1]._p
            if operation == "delete":
                d._element.body.remove(obj)
            elif operation == "space":
                d.paragraphs[1].insert_paragraph_before("新位置")
            elif operation == "duplicate":
                obj.addnext(deepcopy(obj))
            elif operation == "anchor":
                d.paragraphs[0].text = "其他入口"
            elif operation == "client":
                d.core_properties.subject = "另一客户"
            else:
                obj.xpath(".//m:t")[0].text = "A=3"
            d.save(self.c)
            with self.subTest(operation=operation), self.assertRaises(ValueError):
                reconcile(*self.args)
            self.assertFalse(self.out.exists())

    def test_swap_between_intervals(self):
        self.adjacent(two=True)
        d = Document(self.a)
        x, y = d._element.body.xpath(".//m:t")
        x.text, y.text = y.text, x.text
        d.save(self.b)
        with self.assertRaises(ValueError):
            reconcile(*self.args)
        self.assertFalse(self.out.exists())

    def test_implicit_paragraph_style(self):
        from docx.shared import Pt

        self.adjacent()
        d = Document(self.c)
        d.styles["Normal"].font.size = Pt(17)
        d.save(self.c)
        with self.assertRaisesRegex(ValueError, "样式"):
            reconcile(*self.args)
        self.assertFalse(self.out.exists())

    def setUp(self):
        root = ROOT / "build/tests"
        root.mkdir(parents=True, exist_ok=True)
        tmp = tempfile.TemporaryDirectory(dir=root)
        self.addCleanup(tmp.cleanup)
        self.a, self.b, self.c, self.out = [
            Path(tmp.name) / f"{k}.docx" for k in "abcf"
        ]
        self.args = self.a, self.b, self.c, self.out
        for path, color in zip(self.args, ["red", "green", "red"]):
            example(path, color)
            d = Document(path)
            body = d._element.body
            sdt = body[0]
            body.remove(sdt)
            d.add_paragraph("工作说明")
            d.add_paragraph("现场交接")
            body.insert(-1, query(sdt, ".//w:tbl")[0])
            d.add_paragraph("附录")
            if path == self.c:
                d.paragraphs[0].text = "新版工作说明"
            d.save(path)

    def test_repeat_and_preserve(self):
        r = reconcile(*self.args)
        self.assertEqual(len(r["changes"]), 1)
        self.assertEqual(snapshot(Document(self.out)), snapshot(Document(self.b)))
        self.assertEqual(Document(self.out).paragraphs[0].text, "新版工作说明")
        again = self.out.with_name("again.docx")
        reconcile(self.c, self.out, self.c, again)
        self.assertEqual(snapshot(Document(again)), r["objects"])

    def test_word_rewrites_parent_but_not_formatting(self):
        from docx.oxml.ns import qn
        from docx.shared import Pt
        from objects import styles

        doc = Document(self.a)
        child = doc.styles.add_style("现场说明", 1)
        child.base_style = doc.styles["Normal"]
        p = doc.tables[0].cell(0, 0).paragraphs[0]
        p.style = child
        parent = child.base_style
        parent.font.size = child.font.size = Pt(12)
        before = styles(doc, doc.tables[0]._tbl)
        parent.element.set(qn("w:styleId"), "renamed")
        child.base_style = parent
        child.font.size = None
        child.font.bold = False
        self.assertEqual(before, styles(doc, doc.tables[0]._tbl))
        parent.font.size = Pt(13)
        self.assertNotEqual(before, styles(doc, doc.tables[0]._tbl))
        parent.font.size = Pt(12)
        parent.font.bold = True
        self.assertNotEqual(before, styles(doc, doc.tables[0]._tbl))
        parent.font.bold = None
        parent.paragraph_format.widow_control = False
        self.assertNotEqual(before, styles(doc, doc.tables[0]._tbl))
        parent.base_style = child
        with self.assertRaisesRegex(ValueError, "循环"):
            styles(doc, doc.tables[0]._tbl)

    def test_new_picture_without_markers(self):
        for path in self.args[:3]:
            d = Document(path)
            d._element.body.remove(d.tables[0]._tbl)
            if path == self.b:
                d.paragraphs[1].insert_paragraph_before().add_run().add_picture(
                    picture("blue"), width=Mm(6)
                )
            d.save(path)
        # The changed left anchor is not sufficiently specific.
        with self.assertRaises(ValueError):
            reconcile(*self.args)
        d = Document(self.c)
        d.paragraphs[0].text = "工作说明"
        d.save(self.c)
        reconcile(*self.args)
        self.assertEqual(len(Document(self.out).inline_shapes), 1)

    def test_replaced_deleted_or_ambiguous(self):
        from copy import deepcopy

        source = self.c.read_bytes()
        for action in ("replaced", "deleted", "duplicate", "client"):
            with self.subTest(action=action):
                self.c.write_bytes(source)
                doc = Document(self.c)
                t = doc.tables[0]._tbl
                if action == "replaced":
                    query(t, ".//m:t")[0].text = "x=2"
                elif action == "deleted":
                    doc._element.body.remove(t)
                elif action == "duplicate":
                    t.addnext(deepcopy(t))
                else:
                    doc.core_properties.subject = "另一客户"
                doc.save(self.c)
                with self.assertRaises(ValueError):
                    reconcile(*self.args)
                self.assertFalse(self.out.exists())
