"""Focused regression cases for replay, scope isolation and document preservation."""

import sys
import tempfile
import unittest
from pathlib import Path

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "software-docs/scripts"))
from flow import recover, validate_plan
from forms import ALL, RECONFIRM, export_form, import_form, read, write
from rules import PACK, audit, blocks, draft, impact, inspect_doc, merge
from sample import META, example
from word import generate


def edit_form(source, target, values):
    doc = Document(source)
    for s in doc._element.xpath("//w:sdt"):
        tag = s.find(qn("w:sdtPr")).find(qn("w:tag")).get(qn("w:val"))
        if tag in values:
            next(s.find(qn("w:sdtContent")).iter(qn("w:t"))).text = values[tag]
    doc.save(target)


class RoundTrip(unittest.TestCase):
    def setUp(self):
        folder = ROOT / "build/tests"
        folder.mkdir(parents=True, exist_ok=True)
        tmp = tempfile.TemporaryDirectory(dir=folder)
        self.addCleanup(tmp.cleanup)
        self.path = d = Path(tmp.name)
        example(d)
        self.db = d / "facts.yaml"
        self.form = d / "review.docx"
        self.edit = d / "edited.docx"

    def test_preview_apply_replay(self):
        edit_form(self.form, self.edit, {"s:REQ-002": RECONFIRM, "v:REQ-002": "当前页"})
        original = self.db.read_bytes()
        self.assertEqual(len(import_form(self.db, self.edit)["changes"]), 1)
        self.assertEqual(original, self.db.read_bytes())
        self.assertEqual(import_form(self.db, self.edit, True)["written"], 1)
        db = read(self.db)
        self.assertEqual(db["facts"]["REQ-002"]["value"], "当前页")
        db["facts"]["REQ-002"]["value"] = "新值"
        write(self.db, db, replace=True)
        self.edit.rename(self.path / "renamed.docx")
        self.assertEqual(
            import_form(self.db, self.path / "renamed.docx", True)["written"], 0
        )
        self.assertEqual(read(self.db)["facts"]["REQ-002"]["value"], "新值")

    def test_form_keeps_source_indentation(self):
        db = read(self.db)
        value = "if (ok) {\n\treturn true;\n}"
        db["facts"]["REQ-002"]["value"] = value
        write(self.db, db, replace=True)
        export_form(self.db, self.edit, "代码片段")
        reply = self.path / "confirmed.docx"
        edit_form(self.edit, reply, {"s:REQ-002": RECONFIRM})
        result = import_form(self.db, reply, True)
        self.assertEqual(result["written"], 1)
        self.assertEqual(read(self.db)["facts"]["REQ-002"]["value"], value)

    def test_cross_customer(self):
        db = read(self.db)
        db["client"] = "other"
        for row in db["facts"].values():
            row["scope"] = "other"
        write(self.db, db, replace=True)
        before = self.db.read_bytes()
        with self.assertRaises(ValueError):
            import_form(self.db, self.form, True)
        self.assertEqual(before, self.db.read_bytes())
        with self.assertRaises(ValueError):
            validate_plan(dict(db, links={"1": ["UNKNOWN"]}), db)

    def test_form_rows_allow_long_values_and_later_word_edits(self):
        db = read(self.db)
        db["facts"]["REQ-001"]["value"] = "读取原件并复核。\n" * 100 + "最后一行"
        write(self.db, db, replace=True)
        export_form(self.db, self.edit, "详细")
        doc = Document(self.edit)
        self.assertIn("最后一行", doc._element.xml)
        for table in doc.tables:
            self.assertTrue(table.rows[0]._tr.xpath("./w:trPr/w:tblHeader"))
            for row in table.rows[1:]:
                self.assertFalse(row._tr.xpath("./w:trPr/w:cantSplit"))
        self.assertEqual(import_form(self.db, self.edit, True)["written"], 0)

    def test_incremental_does_not_delete(self):
        export_form(self.db, self.edit, "增量")
        doc = Document(self.edit)
        self.assertEqual(len(doc.tables), 1)
        self.assertEqual(len(doc.tables[0].rows), 2)
        self.assertEqual(import_form(self.db, self.edit, True)["written"], 0)
        self.assertEqual(len(read(self.db)["facts"]), 5)

    def test_stale_bulk(self):
        db = read(self.db)
        db["facts"]["REQ-001"]["value"] = "已更新"
        write(self.db, db, replace=True)
        edit_form(self.form, self.edit, {"all": ALL[1]})
        out = import_form(self.db, self.edit, True)
        self.assertEqual(out["written"], 1)
        self.assertEqual(out["pending"][0][0], "REQ-001")
        self.assertEqual(read(self.db)["facts"]["REQ-001"]["status"], "待确认")

    def test_duplicate(self):
        from copy import deepcopy

        doc = Document(self.form)
        item = doc._element.xpath("//w:sdt")[0]
        item.addnext(deepcopy(item))
        doc.save(self.edit)
        with self.assertRaises(ValueError):
            import_form(self.db, self.edit, True)

    def test_two_upgrades(self):
        a = "<!-- block:1 -->\n# 1 标识\n\n首句\n\n删除句\n\n事实1\n"
        b = a.replace("首句", "改句").replace("删除句\n\n", "")
        c = a.replace("事实1", "事实2")
        first, issues = merge(a, b, c)
        self.assertFalse(issues)
        second, issues = merge(
            c, first.replace("改句", "改句\n增句"), c.replace("事实2", "事实3")
        )
        self.assertFalse(issues)
        self.assertIn("改句", second)
        self.assertIn("事实3", second)
        self.assertEqual(second.count("增句"), 1)
        self.assertNotIn("删除句", second)
        self.assertEqual(merge(a, b, a.replace("首句", "其他修改"))[1], ["1"])

    def test_template_change(self):
        style = self.path / "style.yaml"
        write(style, {"font": "仿宋"})
        generate(self.path / "sample.md", META, self.edit, style)
        self.assertEqual(
            inspect_doc(self.edit)["body_digest"],
            inspect_doc(self.path / "layout.docx")["body_digest"],
        )
        self.assertEqual(
            Document(self.edit)
            .styles["Normal"]
            .element.rPr.rFonts.get(qn("w:eastAsia")),
            "仿宋",
        )

    def test_recover_paragraph(self):
        src = self.path / "layout.docx"
        doc = Document(src)
        p = next(p for p in doc.paragraphs if "资料管理员每天" in p.text)
        p.text = p.text.replace("每天", "定期")
        doc.save(self.edit)
        out = self.path / "human.md"
        report = recover(self.path / "sample.md", src, self.edit, out)
        self.assertIn("资料管理员定期", out.read_text(encoding="utf8"))
        self.assertNotIn("2", report["review_original_objects"])
        self.assertIn("表题 引用资料", out.read_text(encoding="utf8"))
        self.assertIn("DEMO-DATA | 运行记录字段说明 | 1.0", out.read_text(encoding="utf8"))
        # The unnumbered field names are unique. Preserve even the original
        # spacing around the cells when the customer edited a different block.
        self.assertNotIn("3.2.query", report["review_original_objects"])
        original = blocks((self.path / "sample.md").read_text("utf8"))
        recovered = out.read_text("utf8")
        self.assertIn(original["3.2.query"], recovered)
        self.assertIn("5", report["review_original_objects"])

    def test_repeated_labels_are_only_safe_without_changes(self):
        from docx.enum.text import WD_BREAK
        from docx.oxml import OxmlElement
        from suite import reconcile

        md = self.path / "category.md"
        old = "<!-- block:1 -->\n# 1 判据\n\n核查\n|类别|说明|\n|值|甲|\n|值|乙|\n"
        md.write_text(old, encoding="utf8")
        source = self.path / "issued.docx"
        generate(md, META, source)
        for change in (
            "cache",
            "break",
            "format",
            "strike",
            "swap",
            "move",
            "edit",
            "merge",
            "field",
            "duplicate_id",
        ):
            with self.subTest(change=change):
                doc = Document(source)
                t = doc.tables[-1]
                r = t.cell(1, 1).paragraphs[0].runs[0]
                r._r.append(OxmlElement("w:lastRenderedPageBreak"))
                if change == "break":
                    r.add_break(WD_BREAK.PAGE)
                elif change == "format":
                    r.italic = True
                elif change == "strike":
                    note = next(p for p in doc.paragraphs if p.text == "核查")
                    note.runs[0].font.strike = True
                elif change == "swap":
                    t.rows[1]._tr.addprevious(t.rows[2]._tr)
                elif change == "move":
                    t._tbl.addnext(
                        next(p._p for p in doc.paragraphs if p.text == "核查")
                    )
                elif change == "edit":
                    r.text = "丙"
                elif change == "merge":
                    t.cell(1, 0).merge(t.cell(2, 0))
                elif change == "field":
                    r._r.append(OxmlElement("w:fldChar"))
                elif change == "duplicate_id":
                    md.write_text(old.replace("类别", "编号"), encoding="utf8")
                    t.cell(0, 0).text = "编号"
                    doc.save(source)
                doc.save(self.edit)
                out = self.path / (change + ".md")
                review = recover(md, source, self.edit, out)
                if change == "cache":
                    self.assertFalse(review["review_original_objects"])
                    returned = out.read_text("utf8")
                    self.assertEqual(reconcile(old, old, returned, old, {})[1], {})
                    result = reconcile(old, old, returned, old.replace("乙", "丙"), {})
                    self.assertTrue(result[1]["1"]["pending"])
                else:
                    self.assertIn("1", review["review_original_objects"])

    def test_manual_break_moved_across_table(self):
        md = self.path / "page.md"
        md.write_text("<!-- block:1 -->\n# 1 测试\n\n|类别|值|\n|组|甲|\n|组|乙|\n", encoding="utf8")
        source = self.path / "page.docx"
        generate(md, META, source)
        doc = Document(source)
        page = doc.add_page_break()
        doc.save(source)
        doc.tables[-1]._tbl.addprevious(page._p)
        doc.save(self.edit)
        result = recover(md, source, self.edit, self.path / "moved.md")
        self.assertIn("1", result["review_original_objects"])

    def test_word_joins_space_to_following_word(self):
        md = self.path / "spaced.md"
        md.write_text("<!-- block:1 -->\n# 1 测试\n\n主键 uuid\n|类别|值|\n|组|甲|\n|组|乙|\n", encoding="utf8")
        source = self.path / "spaced.docx"
        generate(md, META, source)
        doc = Document(source)
        p = next(p for p in doc.paragraphs if p.text == "主键 uuid")
        p.text = "主键"
        p.add_run(" ")
        p.add_run("uuid")
        doc.save(source)
        p.text = "主键 uuid"
        doc.save(self.edit)
        a = recover(md, source, self.edit, self.path / "joined.md")
        self.assertFalse(a["review_original_objects"])
        p.runs[0].font.strike = True
        doc.save(self.edit)
        b = recover(md, source, self.edit, self.path / "strike.md")
        self.assertEqual(b["review_original_objects"], ["1"])
        p.text = "主键 uuid"
        symbol = OxmlElement("w:sym")
        symbol.set(qn("w:font"), "Wingdings")
        symbol.set(qn("w:char"), "F0FC")
        p.runs[0]._r.append(symbol)
        doc.save(self.edit)
        c = recover(md, source, self.edit, self.path / "symbol.md")
        self.assertEqual(c["review_original_objects"], ["1"])

    def test_separator_is_not_a_silent_row(self):
        from flow import unchanged_category_table

        grid = [["类别", "说明"], ["值", "甲"], ["值", "乙"]]
        sample = "# 1 正文\n\n|类别|说明|\n{}|值|甲|\n{}|值|乙|"
        def check(first, second):
            return unchanged_category_table(sample.format(first, second), [grid])

        self.assertTrue(check("|---|:---:|\n", ""))
        self.assertFalse(check("", "|-|-|\n"))
        self.assertFalse(check("", "|---|---|\n"))
        self.assertFalse(check("|---|\n", ""))
        self.assertFalse(check("|---|---|\n|---|---|\n", ""))
        self.assertFalse(check("", "\n"))

    def test_all_document_types(self):
        pack = read(PACK)["documents"]
        self.assertEqual(
            [v["ref"][0] for v in pack.values()], list("ABCDEFGHIJKLMNOPQRST")
        )
        for code in pack:
            with self.subTest(code=code):
                md = self.path / (code + ".md")
                dest = md.with_suffix(".docx")
                md.write_text(draft(code, {}), encoding="utf8")
                generate(md, dict(META, title=pack[code]["ref"][3]), dest)
                report = audit(code, {}, dest)
                self.assertEqual(report["issues"], ["有占位或引用错误"])
                self.assertEqual(report["headings"][0], "范围")
                self.assertEqual(report["headings"][-1], "注释")

    def test_original_template(self):
        doc = Document()
        doc.add_paragraph("{{name}}")
        doc.add_paragraph("{{BODY}}")
        doc.add_paragraph("专属结束语")
        template = self.path / "template.docx"
        doc.save(template)
        generate(self.path / "sample.md", META, self.edit, template=template)
        output = Document(self.edit)
        self.assertEqual(output.paragraphs[0].text, META["name"])
        self.assertEqual(output.paragraphs[-1].text, "专属结束语")
        self.assertEqual(len(output.tables), 3)
        self.assertIn("软件能力需求", [p.text for p in output.paragraphs])

    def test_tracked_change(self):
        from docx.oxml import OxmlElement

        doc = Document(self.form)
        doc.paragraphs[0]._p.append(OxmlElement("w:ins"))
        doc.save(self.edit)
        with self.assertRaisesRegex(ValueError, "未决修订"):
            import_form(self.db, self.edit, True)

    def test_scope(self):
        from forms import library

        db = read(self.db)
        db["facts"]["REQ-002"]["scope"] = "wrong"
        write(self.db, db, replace=True)
        with self.assertRaisesRegex(ValueError, "越界来源"):
            library(self.db)

    def test_dynamic_case(self):
        plan = {
            "items": {
                "3": {"T1": "登录"},
                "4": {"T1": "登录"},
                "4.T1": {"C1": "有效输入", "C2": "无效输入"},
            }
        }
        md = draft("STD", plan)
        self.assertIn("4.1.2.6 测试规程", md)
        self.assertIn("4.T1.C2.6", md)
        self.assertNotIn("【待补】测试用例", md)

    def test_impact_ignores_only_the_incremental_form_flag(self):
        before = read(self.db)
        for row in before["facts"].values():
            row["changed"] = True
        write(self.db, before, replace=True)
        after = read(self.db)
        for row in after["facts"].values():
            row["changed"] = False
        after["facts"]["REQ-001"]["source"] = "修订依据第 7 条"
        after["facts"]["REQ-002"]["status"] = "需核实"
        target = self.path / "next.yaml"
        write(target, after)
        self.assertEqual(impact(self.db, target, [])["changes"], ["REQ-001", "REQ-002"])

    def test_cut_and_impact(self):
        md = draft("SRS", {"cut": {"3.3": "无外部接口"}})
        self.assertIn("本条无内容。无外部接口", md)
        self.assertNotIn("3.3.1", md)
        after = read(self.db)
        after["facts"]["REQ-001"]["value"] = "变化"
        after["facts"]["REQ-003"]["depends"] = ["REQ-001"]
        write(self.path / "after.yaml", after)
        p = self.path / "plan.yaml"
        write(p, {"links": {"3.1": ["REQ-003"], "4": ["ID-01"]}})
        report = impact(self.db, self.path / "after.yaml", [p])
        self.assertEqual(report["review"][str(p)], ["3.1"])


if __name__ == "__main__":
    unittest.main(verbosity=2)
