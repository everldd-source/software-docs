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

    def natural(self):
        t = (
            BASE.replace("软件", "检查位置")
            .replace("SW05", "传送点")
            .replace("|传送点", "|工作图|检查|OK|\n|传送点")
        )
        self.md.write_text(t, encoding="utf8")
        self.src = self.src.with_name("natural.docx")
        generate(self.md, META, self.src)
        self.doc = Document(self.src)
        return t

    def test_natural_cell_roundtrip(self):
        old = self.natural()
        self.doc.tables[-1].cell(2, 1).paragraphs[0].runs[0].text = "双人查询"
        self.assertEqual(self.collect(), [])
        manual = self.out.read_text("utf8")
        updated, flags = merge(old, manual, old.replace("MISS", "新版"))
        self.assertFalse(flags)
        self.assertIn("|传送点|双人查询|新版|", updated)
        self.assertEqual(merge(old, manual, manual), (manual, []))
        self.assertEqual(merge(old, manual, old.replace("查询", "搜索"))[1], ["3"])

    def test_natural_unsafe_structure_even_on_fast_path(self):
        old = self.natural()
        for fresh in (
            old.replace("工作图", "传送点"),
            old.replace("工作图", ""),
            old.replace("工作图", "另一图"),
            old.replace("|工作图|检查|OK|\n", ""),
            old.replace(
                "|工作图|检查|OK|\n|传送点|查询|MISS|",
                "|传送点|查询|MISS|\n|工作图|检查|OK|",
            ),
        ):
            for manual in (old, fresh):
                self.assertEqual(merge(old, manual, fresh)[1], ["3"])

    def test_natural_format_and_grid_must_not_disappear(self):
        self.natural()
        for what in ("bold", "field", "missing", "merge", "style"):
            self.doc = Document(self.src)
            table = self.doc.tables[-1]
            p = table.cell(1, 1).paragraphs[0]
            if what == "bold":
                p.runs[0].bold = True
            elif what == "field":
                p._p.append(OxmlElement("w:fldSimple"))
            elif what == "missing":
                row = table.rows[-1]._tr
                row.remove(row.tc_lst[-1])
            elif what == "merge":
                table.cell(1, 1).merge(table.cell(1, 2))
            else:
                p.style.font.italic = True
            self.out = self.src.with_name(what + ".md")
            with self.subTest(what=what):
                self.assertEqual(self.collect(), ["3"])
                old = self.md.read_text("utf8")
                with self.assertRaisesRegex(ValueError, "待核"):
                    merge(old, self.out.read_text("utf8"), old)

    def test_natural_property_revision(self):
        self.natural()
        p = self.doc.tables[-1].cell(1, 1).paragraphs[0]
        p._p.get_or_add_pPr().append(OxmlElement("w:pPrChange"))
        with self.assertRaisesRegex(ValueError, "修订"):
            self.collect()
        self.assertFalse(self.out.exists())

    def test_same_title_wrong_customer_or_export(self):
        self.natural()
        for field in ("subject", "identifier", "category", "version"):
            self.doc = Document(self.src)
            setattr(self.doc.core_properties, field, "other")
            with self.subTest(field=field), self.assertRaisesRegex(ValueError, "身份"):
                self.collect()
            self.assertFalse(self.out.exists())
