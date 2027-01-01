"""Four snapshots distinguish a deliberate revert from an untouched value."""

import sys
import tempfile
import unittest
from pathlib import Path

from docx import Document
from docx.oxml import OxmlElement

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "software-docs/scripts"))
import table_merge as tm
from flow import recover
from rules import merge
from sample import META
from unmarked import proposal, reconcile, snapshot
from word import generate

KEYS = {"3": ["位置", "项目"]}
BASE = """<!-- block:3 -->
# 3 设计

表题 约束
|位置|项目|值|复核|
|入口|长度|5|甲|
|入口|宽度|3|乙|

<!-- block:4 -->
# 4 备注

保留。"""


class Structural(unittest.TestCase):
    def setUp(self):
        folder = ROOT / "build/tests"
        folder.mkdir(parents=True, exist_ok=True)
        tmp = tempfile.TemporaryDirectory(dir=folder)
        self.addCleanup(tmp.cleanup)
        self.folder = Path(tmp.name)
        self.a, self.b, self.c, self.d, self.out = [
            self.folder / (n + ".docx") for n in "abcdo"
        ]

    def combine(self, human, fresh, issued=BASE):
        h = tm.marker(KEYS) + human
        decision = tm.review([BASE, issued, h, fresh], KEYS)
        decision.update(approved=True, reason="按原始规格和交接记录比对")
        return merge(BASE, h, fresh, issued=issued, decision=decision)

    def test_reorder_columns_and_add_row(self):
        human = BASE.replace(
            "|位置|项目|值|复核|\n|入口|长度|5|甲|\n|入口|宽度|3|乙|",
            "|项目|复核|位置|值|\n|宽度|丙|入口|3|\n|高度|丁|入口|9|\n|长度|甲|入口|5|",
        )
        data, flags = self.combine(human, BASE.replace("|3|", "|7|"))
        self.assertFalse(flags)
        self.assertEqual(data.strip(), human.replace("|3|", "|7|"))

    def test_generator_can_reorder_and_remove(self):
        fresh = (
            BASE.replace("|入口|长度|5|甲|\n", "")
            .replace("项目|值", "值|项目")
            .replace("宽度|3", "3|宽度")
        )
        data, flags = self.combine(BASE.replace("乙", "丙"), fresh)
        self.assertFalse(flags)
        self.assertEqual(data.strip(), fresh.replace("乙", "丙"))

    def test_conflict_preserves_manual_and_blocks_reuse(self):
        removed = BASE.replace("|入口|宽度|3|乙|\n", "")
        added = (
            BASE.replace("复核|", "复核|班次|")
            .replace("甲|", "甲|早|")
            .replace("乙|", "乙|晚|")
        )
        for issued, human, fresh in [
            (BASE, removed, BASE.replace("乙", "丙")),
            (BASE, BASE.replace("乙", "丙"), removed),
            (BASE, added, BASE.replace("乙|", "乙|\n|出口|高度|9|丁|")),
            (BASE, removed, BASE.replace("甲|\n", "甲|\n|出口|高度|9|丁|\n")),
            (BASE.replace("乙", "丙"), BASE, BASE.replace("乙", "丁")),
            (removed, BASE, BASE.replace("乙", "丙")),
        ]:
            with self.subTest(human=human):
                data, flags = self.combine(human, fresh, issued)
                self.assertEqual(flags, ["3"])
                self.assertIn(human, data)
                with self.assertRaises(ValueError):
                    merge(BASE, data, fresh)

    def test_revert_in_neighbour_chapter(self):
        data, flags = self.combine(
            BASE, BASE.replace("保留。", "自动。"), BASE.replace("保留。", "上次。")
        )
        self.assertEqual(flags, ["4"])
        self.assertIn("保留。", data)

    def test_identity_and_history_review_required(self):
        human = tm.marker(KEYS) + BASE.replace("长度", "横").replace(
            "宽度", "长度"
        ).replace("横", "宽度")
        record = tm.review([BASE, BASE, human, BASE], KEYS)
        with self.assertRaises(ValueError):
            merge(BASE, human, BASE)
        with self.assertRaises(ValueError):
            merge(BASE, human, BASE, issued=BASE, decision=record)
        record.update(approved=True, reason="核对")
        with self.assertRaises(ValueError):
            merge(BASE, human, BASE, issued=BASE.replace("5", "6"), decision=record)
        for broken in [
            BASE.replace("长度", "宽度"),
            BASE.replace("宽度", ""),
            BASE.replace("复核", "项目"),
        ]:
            with self.assertRaises(ValueError):
                self.combine(broken, BASE)

    def test_word_roundtrip_and_format(self):
        md = self.folder / "body.md"
        md.write_text(BASE, encoding="utf8")
        generate(md, META, self.a)
        d = Document(self.a)
        t = d.tables[-1]
        t.rows[1]._tr.addprevious(t.rows[2]._tr)
        r = t.cell(1, 3).paragraphs[0].runs[0]
        r.text = "改"
        d.save(self.b)
        target = self.folder / "back.md"
        recover(md, self.a, self.b, target, table_keys=KEYS)
        recovered = tm.recovered(target.read_text("utf8"), KEYS)
        self.assertIn("|入口|宽度|3|改|\n|入口|长度|5|甲|", recovered)
        self.assertIn("保留。", recovered)
        r.italic = True
        d.save(self.c)
        with self.assertRaises(ValueError):
            recover(md, self.a, self.c, self.out, table_keys=KEYS)
        self.assertFalse(self.out.exists())

    def equation(self, path, text):
        d = Document()
        d.add_paragraph("开始")
        p = d.add_paragraph()
        eq, r, t = [OxmlElement(tag) for tag in ("m:oMath", "m:r", "m:t")]
        t.text = text
        r.append(t)
        eq.append(r)
        p._p.append(eq)
        d.add_paragraph("结束")
        d.save(path)

    def test_revert_equation_and_decision_binding(self):
        for path, text in zip([self.a, self.b, self.c, self.d], ["A", "A", "C", "B"]):
            self.equation(path, text)
        args = self.a, self.b, self.c
        dec = proposal(*args, issued=self.d)
        dec.update(approved=True, reason="已确认客户主动恢复原式")
        pick = {"blocks": [2] * 4, "keep": "human", "reason": "保留回退"}
        for rows in [
            [],
            [pick, pick],
            [dict(pick, blocks=[3] * 4)],
            [dict(pick, reason="")],
        ]:
            with self.assertRaises(ValueError):
                reconcile(
                    *args, self.out, issued=self.d, decision=dict(dec, resolutions=rows)
                )
            self.assertFalse(self.out.exists())
        dec["resolutions"] = [pick]
        with self.assertRaises(ValueError):
            reconcile(*args, self.out, issued=self.a, decision=dec)
        for keep, value in [("human", "A"), ("fresh", "C")]:
            pick["keep"] = keep
            dst = self.folder / (keep + ".docx")
            reconcile(*args, dst, issued=self.d, decision=dec)
            self.assertEqual(snapshot(Document(dst))[0]["math"], [value])
