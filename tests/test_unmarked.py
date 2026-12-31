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
