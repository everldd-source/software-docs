"""Regressions for multi-edition, single-customer publication."""

import sys
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory

root = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(root / "software-docs/scripts"))
from baseline import sha
from docx import Document
from docx.oxml import OxmlElement
from forms import digest, write
from suite import check_return, locate, previous_run, reconcile, save


def chapter(body):
    return "<!-- block:1 -->\n# 1 内容\n\n" + body + "\n"


class EntryReview(unittest.TestCase):
    def test_independent_list_catches_whole_omission_and_source_swap(self):
        from suite import review_entries

        a = dict(id="A", name="查询", sources=["src/a.py:1"])
        b = dict(id="B", name="取消", sources=["src/a.py:2"])
        hit = dict(a, old=["SUM.md:2"], status="已述", note="操作与结果")
        self.assertEqual(review_entries([a, b], [hit])["missing"], ["B"])
        self.assertEqual(review_entries([a], [hit])["gaps"], [])
        for bad in ([hit, hit], [dict(hit, sources=b["sources"])],
                    [dict(hit, id="other")], [dict(hit, old=[])],
                    [dict(hit, status="排除", note=" ")]):
            with self.assertRaises(ValueError):
                review_entries([a], bad)

    def test_pending_is_not_coverage(self):
        from suite import review_entries

        row = dict(id="B", name="取消", sources=["app.py:2"])
        item = dict(row, old=["SRS.md:1"], status="部分", note="只写成功")
        self.assertEqual(review_entries([row], [item])["gaps"], [item])
        with self.assertRaises(ValueError):
            review_entries([row, row], [item])


class BranchReview(unittest.TestCase):
    def test_wrong_fact_in_same_section(self):
        from suite import review_branches

        row = dict(id="B1", fact="F2", book="SUM", block="5.a", paragraph="拒绝删除。")
        docs = {"SUM": {"5.a": ["拒绝删除。", "允许查询。"]}}
        links = {key: {"SUM": ["5.a"]} for key in ("F1", "F2")}
        facts = {"F1": {"value": "拒绝删除。"}, "F2": {"value": "允许查询。"}}
        self.assertIn("分支事实与约定段落不符", review_branches([row], docs, links, facts)[0]["issues"])

    def test_reference_and_wrong_section_do_not_prove_failure_branch(self):
        from suite import review_branches

        row = dict(id="B1", fact="F1", book="SUM", block="5.a", paragraph="已引用时拒绝删除。")
        sections = {"5.a": ["允许删除。"], "5.b": [row["paragraph"]]}
        review = review_branches(
            [row], {"SUM": sections}, {"F1": {"SUM": ["5.a"]}},
            {"F1": {"value": row["paragraph"]}},
        )
        self.assertEqual(review[0]["issues"], ["缺少对应正文段落"])


    def test_scope_and_exact_paragraph(self):
        from suite import review_branches

        row = dict(id="B1", fact="F1", book="SUM", block="5.a", paragraph="拒绝删除。")
        docs = {"SUM": {"5.a": ["不拒绝删除。"]}}
        links = {"F1": {"SUM": ["5.a"]}}
        facts = {"F1": {"value": row["paragraph"]}}
        self.assertTrue(review_branches([row], docs, links, facts)[0]["issues"])
        docs["SUM"]["5.a"] = ["拒绝删除。"]
        self.assertEqual(review_branches([row], docs, links, facts)[0]["issues"], [])
        self.assertTrue(review_branches([row], docs, {}, facts)[0]["issues"])
        self.assertTrue(review_branches([row], {}, links, facts)[0]["issues"])
        for invalid in ([], None, [row, row], [dict(row, paragraph=" ")]):
            with self.assertRaises(ValueError):
                review_branches(invalid, docs, links, facts)


class Suite(unittest.TestCase):
    def setUp(self):
        tmp = TemporaryDirectory(dir=root / "build/tests")
        self.addCleanup(tmp.cleanup)
        self.folder = Path(tmp.name)

    def test_literal_anchor_must_be_unique(self):
        f = self.folder / "app.txt"
        for s in ["moved\nstart\nvalue", "start\nstart", "lost"]:
            f.write_text(s, encoding="utf8")
            request = {
                "extracts": {
                    "A": {"file": "app.txt", "anchor": "start", "offset": [0, 1]}
                }
            }
            if s.startswith("moved"):
                self.assertEqual(
                    locate(self.folder, request)["extracts"]["A"]["lines"], [2, 3]
                )
            else:
                with self.assertRaisesRegex(ValueError, "定位"):
                    locate(self.folder, request)

    def test_cumulative_edits_and_reversion(self):
        auto, manual, new = map(chapter, ["旧句", "人工句", "新版"])
        result, changes = reconcile(auto, manual, manual, auto, {})
        self.assertFalse(changes["1"]["pending"])
        self.assertTrue(result["1"].endswith("人工句"))
        for args in [
            (auto, manual, auto, auto),
            (auto, manual, manual, new),
            (auto, auto, manual, new),
        ]:
            self.assertTrue(reconcile(*args, {})[1]["1"]["pending"])
            selected, changes = reconcile(
                *args, {"1": {"body": "复核", "reason": "现场意见"}}
            )
            self.assertTrue(selected["1"].endswith("复核"))
            self.assertFalse(changes["1"]["pending"])

    def test_reject_unmanaged_picture(self):
        path = self.folder / "demo.docx"
        doc = Document()
        doc.add_paragraph("图").add_run()._r.append(OxmlElement("w:drawing"))
        doc.save(path)
        with self.assertRaisesRegex(ValueError, "复杂对象"):
            check_return(path)

    def test_manifest_receipt_edition_and_missing_book(self):
        old = self.folder
        ret = old / "returned"
        ret.mkdir()
        write(old / "facts.yaml", {"version": "a"})
        good = {"intake": {"previous": digest({"version": "a"})}}
        bad = {"intake": {"previous": digest({"version": "b"})}}
        record = {
            "books": ["SUM"],
            "issues": [],
            "hashes": {"facts.yaml": sha(old / "facts.yaml")},
        }
        save(old / "audit.json", record)
        save(
            old / "review.json",
            {"status": "已复核", "notes": "核读通过", "audit": sha(old / "audit.json")},
        )
        with self.assertRaisesRegex(ValueError, "完整回传"):
            previous_run(old, ret, ["SUM"], good)
        (ret / "SUM.docx").touch()
        previous_run(old, ret, ["SUM"], good)
        with self.assertRaisesRegex(ValueError, "批次"):
            previous_run(old, ret, ["SUM"], bad)
        (old / "facts.yaml").write_text("changed")
        with self.assertRaisesRegex(ValueError, "文件变化"):
            previous_run(old, ret, ["SUM"], good)
