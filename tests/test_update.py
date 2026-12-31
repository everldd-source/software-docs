"""Saved Word edits must survive repeat updates without bypassing review."""

import sys
import tempfile
import unittest
from pathlib import Path

from docx import Document
from docx.oxml import OxmlElement

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "software-docs/scripts"))
from flow import recover
from rules import merge
from sample import META
from word import generate

BASE = """<!-- block:3 -->
# 3 设计

表题 约束
|软件|动作|结果|
|SW05|查询|MISS|

<!-- block:4 -->
# 4 备注

保留记录。
"""


class WordUpdate(unittest.TestCase):
    def setUp(self):
        root = ROOT / "build/tests"
        root.mkdir(parents=True, exist_ok=True)
        tmp = tempfile.TemporaryDirectory(dir=root)
        self.addCleanup(tmp.cleanup)
        self.md, self.src, self.edit, self.out = [
            Path(tmp.name) / s
            for s in ("base.md", "base.docx", "edit.docx", "manual.md")
        ]
        self.md.write_text(BASE, encoding="utf8")
        generate(self.md, META, self.src)
        self.doc = Document(self.src)

    def collect(self):
        self.doc.save(self.edit)
        return recover(self.md, self.src, self.edit, self.out)[
            "review_original_objects"
        ]

    def test_caption_and_repeat(self):
        self.doc.tables[-1].cell(1, 1).text = "按号查询"
        self.doc.paragraphs[-1].text = "交班保留记录。"
        self.assertEqual(self.collect(), [])
        human = self.out.read_text("utf8")
        fresh = BASE.replace("MISS", "NONE")
        combined, flags = merge(BASE, human, fresh)
        self.assertFalse(flags)
        self.assertIn("表题 约束\n|软件|动作|结果|\n|SW05|按号查询|NONE|", combined)
        self.assertIn("交班保留记录。", combined)
        self.assertEqual(merge(fresh, combined, fresh), (combined, []))
        for clash in (BASE.replace("查询", "查找"), BASE.replace("SW05", "SW06")):
            for _ in range(2):
                candidate, flags = merge(BASE, human, clash)
                self.assertEqual(flags, ["3"])
                self.assertIn("按号查询", candidate)

    def test_edited_caption_not_discarded(self):
        next(
            p for p in self.doc.paragraphs if p.style.name == "Caption"
        ).text = "表3-1　新题"
        self.assertEqual(self.collect(), ["3"])

    def test_tracked_revision(self):
        self.doc.paragraphs[-1]._p.append(OxmlElement("w:del"))
        with self.assertRaisesRegex(ValueError, "修订"):
            self.collect()
        self.assertFalse(self.out.exists())

    def test_literal_markers_pending(self):
        self.doc.paragraphs[-1].text = "{{fact:old}}"
        self.assertEqual(self.collect(), ["4"])
