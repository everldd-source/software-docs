"""Tests exercise evidence accounting. Semantic judgments come from the Skill."""

import sys
import tempfile
import unittest
from pathlib import Path

from docx import Document

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "software-docs/scripts"))
from reading import collect, evaluate


class Reading(unittest.TestCase):
    def setUp(self):
        root = ROOT / "build/tests"
        root.mkdir(exist_ok=True, parents=True)
        t = tempfile.TemporaryDirectory(dir=root)
        self.addCleanup(t.cleanup)
        self.path = Path(t.name)
        self.source = self.path / "basis.md"
        self.source.write_text("夜班归还时当面清点。", encoding="utf8")
        a = Document()
        a.add_paragraph("天黑以后交回，双方得一起数。")
        a.save(self.path / "a.docx")
        b = Document()
        b.add_table(1, 1).cell(0, 0).text = "晚班只管搁下，隔天再点。"
        b.save(self.path / "b.docx")
        self.packet = collect(self.path, self.source)
        self.fact = {
            "topic": "清点时机",
            "scope": "夜班归还",
            "claims": [
                {"value": "交还时", "ids": ["S1", "1"]},
                {"value": "次日", "ids": ["2"]},
            ],
        }
        self.review = {
            "batch": self.packet["batch"],
            "facts": [self.fact],
            "dispositions": [],
        }

    def test_document_and_table_locators(self):
        r = evaluate(self.packet, self.review)
        self.assertEqual(r["status"], "冲突")
        group = r["conflicts"][0]
        self.assertEqual(group["documents"], ["a.docx", "b.docx"])
        self.assertIn("隔天", group["claims"][1]["evidence"][0]["text"])

    def test_scope_and_unread(self):
        self.fact["claims"].pop()
        r = evaluate(self.packet, self.review)
        self.assertEqual(r["unread"], ["2"])
        self.assertEqual(r["status"], "待核")
        self.review["dispositions"] = [
            {"state": "待核", "reason": "条件不清", "ids": ["2"]}
        ]
        self.assertTrue(evaluate(self.packet, self.review)["pending"])

    def test_mutation_and_wrong_citation(self):
        self.fact["claims"][0]["ids"].append("404")
        with self.assertRaisesRegex(ValueError, "不存在"):
            evaluate(self.packet, self.review)
        self.source.write_text("夜班归还次日清点。", encoding="utf8")
        with self.assertRaisesRegex(ValueError, "过期"):
            evaluate(collect(self.path, self.source), self.review)
        self.packet["items"]["2"]["text"] = "未经确认的改写"
        with self.assertRaisesRegex(ValueError, "过期"):
            evaluate(self.packet, self.review)

    def test_agreement_and_missing_reference(self):
        d = Document()
        d.add_paragraph("晚班交回时两人一同核数。")
        d.save(self.path / "b.docx")
        packet = collect(self.path, self.source)
        self.review["batch"] = packet["batch"]
        self.fact["claims"] = [{"value": "交还时", "ids": ["S1", "1", "2"]}]
        self.assertEqual(evaluate(packet, self.review)["status"], "已核对")
        self.fact["claims"][0]["ids"].remove("S1")
        self.assertEqual(evaluate(packet, self.review)["status"], "待核")
