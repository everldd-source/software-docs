"""Regression checks against the printed section sequence, independent of both packs."""

import sys
import tempfile
import unittest
from pathlib import Path

from docx import Document

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "software-docs/scripts"))
from check import evidence_checks
from flow import recover
from forms import read, write
from rules import PACK, audit, draft, guide, merge, outline
from sample import META
from word import generate

# A token such as 5:1-27 expands only the numbered children, in printed order.
REQUIREMENTS = "3 3.1 3.2 3.2.X 3.3 3.3.1 3.3.X 3:4-11 3.11:1-4 3:12-18 4 5 6"
BASE = {
    "SDP": "3 4 4.1 4.2 4.2:1-3 4.2.3:1-2 4.2:4-7 5 5:1-27 6 7 7.1 7.2 8",
    "SIP": "3 3:1-7 4 4.X 4.X:1-6 5 5.X 5.X:1-3 6",
    "STrP": "3 3:1-7 4 5 6 7 8",
    "STP": "3 3.X 3.X:1-11 4 4.1 4.1:1-6 4.2 4.2.X 4.2.X.Y 5 6 7 8",
    "OCD": "3 3:1-5 4 4:1-5 5 5:1-5 6 7 7:1-3 8 8:1-3 9",
    "SSS": REQUIREMENTS,
    "IRS": "3 3.1 3.X 3.Y 4 5 6",
    "SSDD": "3 4 4:1-3 4.3.1 4.3.X 5 6",
    "IDD": "3 3.1 3.X 4 5",
    "SRS": REQUIREMENTS,
    "SDD": "3 4 4:1-3 4.3.1 4.3.X 5 5.X 6 7",
    "DBDD": "3 4 4.X 5 5.X 6 7",
    "STD": "3 3.X 3.X:1-3 4 4.X 4.X.Y 4.X.Y:1-7 5 6",
    "STR": "3 3:1-3 4 4.X 4.X.1 4.X.2 4.X.2.Y 4.X.3 4.X.3.Y 5 6",
    "SPS": "3 3:1-3 4 5 5:1-4 6 7",
    "SVD": "3 3:1-7 4",
    "SUM": "3 3:1-7 4 4.1 4.1:1-3 4.2 4.3 5 5:1-3 5.3.X 5:4-8 6",
    "CPM": "3 3:1-3 4 4:1-6 5",
    "FSM": "3 3.X 3.X:1-7 4",
    "SDSR": "3 4 5 5:2-10 6 7 7.1 7.2 8 9 9:1-3 10 11 12 13 14 15",
}


def baseline(annex, code):
    yield from ["1", "1.1", "1.2", "1.3"]
    if annex in "ABCD":
        yield "1.4"
    yield "2"
    for token in BASE[code].split():
        if ":" not in token:
            yield token
            continue
        parent, limits = token.split(":")
        first, last = map(int, limits.split("-"))
        for n in range(first, last + 1):
            yield f"{parent}.{n}"


class Clauses(unittest.TestCase):
    def setUp(self):
        root = ROOT / "build/tests"
        root.mkdir(parents=True, exist_ok=True)
        tmp = tempfile.TemporaryDirectory(dir=root)
        self.addCleanup(tmp.cleanup)
        self.folder = Path(tmp.name)
        self.md = self.folder / "test.md"
        self.doc = self.folder / "test.docx"

    def build(self, code, plan):
        self.md.write_text(draft(code, plan), encoding="utf-8")
        generate(self.md, META, self.doc)
        return Document(self.doc)

    def test_printed_sequence(self):
        pack = read(PACK)
        data = read(PACK.with_name("clauses.yaml"))
        self.assertEqual(list(pack["documents"]), list(BASE))
        count = 0
        starts = [
            8,
            13,
            16,
            19,
            23,
            26,
            32,
            35,
            39,
            42,
            47,
            52,
            56,
            60,
            62,
            65,
            67,
            70,
            72,
            74,
            77,
        ]
        for i, code in enumerate(BASE):
            a = chr(65 + i)
            with self.subTest(code=code):
                g = guide(code, {})
                self.assertEqual(g["annex"], a)
                self.assertEqual(g["nature"], "资料性" if a in "BCQRST" else "规范性")
                expected = list(baseline(a, code))
                self.assertEqual([s["pattern"] for s in g["sections"]], expected)
                self.assertEqual(list(data["documents"][a]["sections"]), expected)
                pages = [s["page"] for s in g["sections"]]
                self.assertEqual(pages, sorted(pages))
                self.assertEqual(
                    [min(pages), max(pages)], [starts[i], starts[i + 1] - 1]
                )
                count += len(expected)
        self.assertEqual(count, 464)

    def test_interfaces(self):
        p = {"items": {"3": {"i1": "接口甲", "i2": "接口乙"}}}
        rows = guide("IRS", p)["sections"]
        self.assertEqual(
            [(r["number"], r["pattern"]) for r in rows[7:10]],
            [("3.2", "3.X"), ("3.3", "3.X"), ("3.4", "3.Y")],
        )
        self.assertIn("protocol", rows[7]["details"])
        self.assertEqual(rows[9]["key"], "3._priority")
        self.assertIn("3.4 需求的优先顺序和关键性", draft("IRS", p))

    def test_multiple_users(self):
        for code in ("SIP", "SUM"):
            rows = guide(code, {"groups": {"u": "维护人员", "v": "使用人员"}})[
                "sections"
            ]
            self.assertEqual(rows[-1]["number"], "7")
            self.assertEqual(rows[-1]["key"], "6")
            self.assertEqual(next(x["number"] for x in rows if x["key"] == "5.v"), "6")
            self.assertEqual(len({x["id"] for x in rows}), len(rows))

    def test_cases(self):
        p = {"items": {"4": {"t": "登录"}, "4.t": {"a": "同名", "b": "同名"}}}
        self.build("STD", p)
        p["items"]["4.t"] = {"b": "同名", "a": "同名"}
        r = audit("STD", p, self.doc)
        rows = {x["key"]: x for x in r["guide"]["sections"]}
        self.assertEqual(rows["4.t.a"]["id"], "M/4.X.Y/4.t.a")
        self.assertEqual(rows["4.t.a"]["number"], "4.1.2")
        self.assertTrue(rows["4.t.a"]["findings"])
        p["items"]["4.t"] = {"c": "新增"}
        self.assertTrue(any("4.t.c" in s for s in audit("STD", p, self.doc)["issues"]))

    def test_zero_and_cut(self):
        plan = {
            "items": {"4": {"t": "登录"}, "4.t.2": {}, "4.t.3": {}},
            "body": {"4.t.2": "无问题", "4.t.3": "无偏差"},
        }
        self.assertNotIn("4.t.3.pending", draft("STR", plan))
        with self.assertRaises(ValueError):
            outline("STD", {"items": {"4": {}}})
        for plan in (
            {"cut": {"3": " "}},
            {"cut": {"3": "无", "3.2": "冲突"}},
            {"cut": {"3": "无"}, "links": {"3.2": []}},
            {"cut": {"3": False}},
        ):
            with self.assertRaises(ValueError):
                outline("SRS", plan)

    def test_body_and_cut(self):
        p = {"cut": {"3": "依据任务范围"}, "body": {"2": "引用文档表", "4": "缩略语"}}
        doc = self.build("SVD", p)
        for par in doc.paragraphs:
            if par.text in ("引用文档表", "本章无内容。依据任务范围"):
                par.clear()
            if par.text == "标识":
                par.style = "Heading 3"
        doc.save(self.doc)
        r = audit("SVD", p, self.doc)
        self.assertIn("2 [2] 引用文档 正文为空", r["issues"])
        self.assertTrue(any("剪裁声明" in i for i in r["issues"]))
        self.assertTrue(any("层级" in i for i in r["issues"]))

    def test_version_and_recover(self):
        doc = self.build("SDSR", {})
        self.assertIn("5.10 系统合格性测试", [p.text for p in doc.paragraphs])
        out = self.folder / "human.md"
        recover(self.md, self.doc, self.doc, out)
        md = self.md.read_text(encoding="utf8")
        merged, conflicts = merge(md, out.read_text(encoding="utf8"), md)
        self.assertFalse(conflicts)
        self.assertEqual(merged, md)
        doc.core_properties.version = "old"
        doc.save(self.doc)
        self.assertIn("规则版本或摘要不匹配", audit("SDSR", {}, self.doc)["issues"])
        doc.core_properties.version = ""
        doc.save(self.doc)
        self.assertIn("无规则摘要，来源待核", audit("SDSR", {}, self.doc)["issues"])

    def test_invalid_rules(self):
        temp = self.folder / "clauses.yaml"
        for data in ("x: 1\nx: 2\n", "x: &x [*x]\n"):
            temp.write_text(data, encoding="utf8")
            with self.assertRaises(ValueError):
                read(temp)
        pack = self.folder / PACK.name
        pack.write_bytes(PACK.read_bytes())
        data = read(PACK.with_name(temp.name))
        del data["details"]["protocol"]
        write(temp, data, replace=True)
        with self.assertRaises(KeyError):
            guide("IRS", {}, pack)

    def test_system_scope(self):
        for code in ("SSS", "IRS"):
            row = guide(code, {"level": "system"})["sections"][-2]
            self.assertEqual(row["cut"]["evidence"], "level")
            self.assertIn("本章无内容", row["write"])
            self.assertNotIn("cut", guide(code, {"level": "subsystem"})["sections"][-2])
        self.assertNotIn("cut", guide("SRS", {"level": "system"})["sections"][-2])

    def test_rule_change_and_removed_group(self):
        p = {"items": {"3": {"a": "接口"}}}
        doc = self.build("IDD", p)
        section = next(x for x in doc.paragraphs if x.text == "接口")
        section._p.getparent().remove(section._p)
        doc.save(self.doc)
        self.assertTrue(any("3.a" in s for s in audit("IDD", p, self.doc)["issues"]))
        pack = self.folder / PACK.name
        pack.write_bytes(PACK.read_bytes())
        data = read(PACK.with_name("clauses.yaml"))
        data["details"]["channel"] += "。"
        write(self.folder / "clauses.yaml", data)
        self.assertIn("规则版本或摘要不匹配", audit("IDD", p, self.doc, pack)["issues"])

    def test_evidence(self):
        for code, level, missing in [
            ("SSS", "system", False),
            ("IRS", "system", False),
            ("IRS", "component", True),
            ("SSS", "subsystem", True),
            ("SRS", None, True),
        ]:
            report = {
                "issues": [],
                "trace": {},
                "coverage": [{"block": "3", "reason": None, "sources": ["R"]}],
            }
            evidence_checks(
                code,
                {"level": level},
                {"R": {"kind": "requirement", "method": "测试"}},
                report,
            )
            self.assertEqual(
                report["issues"], ["缺上级或派生依据 R"] if missing else []
            )
        report = {
            "issues": [],
            "trace": {},
            "coverage": [
                {"block": "4.a", "reason": None, "sources": ["E"]},
                {"block": "4.b", "reason": None, "sources": []},
                {"block": "4.b.2", "reason": "剪裁", "sources": ["E"]},
            ],
        }
        evidence_checks("STR", {}, {"E": {"kind": "result", "evidence": "log"}}, report)
        self.assertEqual(report["issues"], ["未找到实测依据 4.b"])


if __name__ == "__main__":
    unittest.main(verbosity=2)
