import sys
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory

root = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(root / "software-docs/scripts"))
from forms import library, write
from intake import prepare
from sources import changed, inventory


class Intake(unittest.TestCase):
    def setUp(self):
        folder = root / "build/tests"
        folder.mkdir(parents=True, exist_ok=True)
        tmp = TemporaryDirectory(dir=folder)
        self.addCleanup(tmp.cleanup)
        self.d = Path(tmp.name)
        self.src = self.d / "src"
        self.src.mkdir()
        self.f = self.src / "tool.py"
        self.f.write_text("raise RuntimeError()\nLIMIT=1\ndef run():return 1")
        self.req = self.src / "brief.txt"
        self.req.write_text("require one", encoding="utf8")
        self.spec = {
            "project": "App",
            "client": "Example",
            "version": "1",
            "files": {"tool.py": ["run"]},
            "extracts": {"REQ": {"file": "brief.txt", "lines": [1, 1], "name": "数量"}},
        }

    def test_text_only_requires_explicit_classification_and_reconfirmation(self):
        from check import check_snapshot
        from forms import import_form

        for files in (None, [], {}):
            with self.assertRaises(ValueError):
                prepare(self.src, dict(self.spec, files=files), self.d / "bad")
        self.spec["files"] = {}
        self.spec["extracts"]["REQ"]["kind"] = "context"
        first = self.d / "first"
        prepare(self.src, self.spec, first)
        path = first / "facts.yaml"
        report = import_form(path, first / "项目信息确认表.docx")
        self.assertFalse(report["pending"])
        self.assertEqual(report["unresolved_after_changes"], ["REQ"])
        db = library(path)
        db["facts"]["REQ"]["status"] = "已确认"
        write(path, db, replace=True)
        new = self.d / "new"
        prepare(self.src, dict(self.spec, version="2"), new, path)
        selected = library(new / "facts.yaml")
        self.assertTrue(selected["facts"]["REQ"]["conflict"])
        self.assertFalse(check_snapshot(selected, self.src))
        self.req.write_text("changed", encoding="utf8")
        self.assertTrue(check_snapshot(selected, self.src))

    def test_word_inherited_styles(self):
        from docx.oxml.ns import qn
        from word import blank, sample_styles

        doc = blank({"font": "微软雅黑", "heading": "微软雅黑", "size": 11})
        for name, key in [("Heading 1", "rFonts"), ("Normal", "sz")]:
            props = doc.styles[name].element.rPr
            props.remove(props.find(qn("w:" + key)))
        path = self.d / "inherited.docx"
        doc.save(path)
        styles = sample_styles(path)
        self.assertEqual(styles["heading"], "微软雅黑")
        self.assertEqual(styles["size"], 11)

    def test_reclassification_requires_new_review(self):
        from docx import Document
        from docx.oxml.ns import qn
        from forms import ACCEPT_SOURCE, ALL, RECONFIRM, can_accept, import_form

        item = self.spec["extracts"]["REQ"]
        for bad in (None, "", "unknown", "result", []):
            item["kind"] = bad
            with self.assertRaisesRegex(ValueError, "类别"):
                prepare(self.src, self.spec, self.d / "bad")
        for old, new in [
            ("requirement", "context"),
            ("context", "requirement"),
            ("implementation", "context"),
        ]:
            base = self.d / old
            item["kind"] = old
            prepare(self.src, self.spec, base)
            prior = base / "facts.yaml"
            db = library(prior)
            db["facts"]["REQ"].update(status="已确认", value="保留旧稿")
            write(prior, db, replace=True)
            item["kind"] = new
            dest = base / "next"
            prepare(self.src, self.spec, dest, prior)
            current = dest / "facts.yaml"
            row = library(current)["facts"]["REQ"]
            self.assertEqual(row["value"], "保留旧稿")
            self.assertEqual(row["status"], "需核实")
            self.assertTrue(row["conflict"])
            self.assertEqual(row["proposed"]["kind"], new)
            self.assertFalse(can_accept(row))
            for index, option in enumerate(
                ["已确认", RECONFIRM, ACCEPT_SOURCE, ALL[1]]
            ):
                doc = Document(dest / "项目信息确认表.docx")
                tag = "all" if option == ALL[1] else "s:REQ"
                node = doc._element.xpath(f"//w:sdt[w:sdtPr/w:tag[@w:val='{tag}']]")[0]
                next(node.find(qn("w:sdtContent")).iter(qn("w:t"))).text = option
                target = dest / f"trial{index}.docx"
                doc.save(target)
                before = library(current)["facts"]["REQ"]
                import_form(current, target, True)
                self.assertEqual(library(current)["facts"]["REQ"], before)
            fresh = base / "fresh"
            prepare(self.src, self.spec, fresh)
            record = library(fresh / "facts.yaml")["facts"]["REQ"]
            self.assertEqual((record["kind"], record["status"]), (new, "待确认"))

    def test_changed_sources(self):
        from check import check_snapshot

        folder = self.d / "review"
        prepare(self.src, self.spec, folder)
        db = library(folder / "facts.yaml")
        self.assertFalse(check_snapshot(db, self.src))
        self.assertTrue(check_snapshot(db, None))
        db["facts"]["REQ"]["origin"]["sha256"] = "obsolete"
        self.f.write_text("LIMIT=2")
        self.req.unlink()
        issues = check_snapshot(db, self.src)
        self.assertEqual(len(issues), 3)
        for name in ["REQ", "tool.py", "brief.txt"]:
            self.assertIn(name, str(issues))

    def test_incremental(self):
        first = self.d / "one"
        result = prepare(self.src, self.spec, first)
        self.assertEqual(result["count"], 2)
        path = first / "facts.yaml"
        db = library(path)
        db["facts"]["REQ"].update(value="人工限定数量", status="已确认")
        write(path, db, replace=True)
        self.req.write_text("require\ttwo", encoding="utf8")
        self.f.write_text("LIMIT=2\ndef run():return 2")
        self.spec.update(version="2")
        prepare(self.src, self.spec, self.d / "next", path)
        rows = library(self.d / "next/facts.yaml")["facts"]
        self.assertEqual(rows.keys(), db["facts"].keys())
        self.assertEqual(rows["REQ"]["value"], "人工限定数量")
        self.assertEqual(rows["REQ"]["proposed"]["value"], "require\ttwo")
        self.assertTrue(all(x["conflict"] for x in rows.values()))
        from docx import Document
        from docx.oxml.ns import qn
        from forms import ACCEPT_SOURCE, import_form

        doc = Document(self.d / "next/项目信息确认表.docx")
        s = doc._element.xpath("//w:sdt[w:sdtPr/w:tag[@w:val='s:REQ']]")[0]
        next(s.find(qn("w:sdtContent")).iter(qn("w:t"))).text = ACCEPT_SOURCE
        doc.save(self.d / "yes.docx")
        cell = doc._element.xpath("//w:tr[.//w:tag[@w:val='s:REQ']]/w:tc[1]")[0]
        tab = cell.xpath(".//w:r/w:tab")[0]
        parent = tab.getparent()
        index = parent.index(tab)
        parent.remove(tab)
        doc.save(self.d / "no-tab.docx")
        parent.insert(index, tab)
        next(t for t in cell.iter(qn("w:t")) if t.text == "two").text = "tamper"
        doc.save(self.d / "no.docx")
        updated = self.d / "next/facts.yaml"
        self.assertEqual(import_form(updated, self.d / "no-tab.docx", True)["written"], 0)
        self.assertEqual(import_form(updated, self.d / "no.docx", True)["written"], 0)
        self.assertEqual(import_form(updated, self.d / "yes.docx", True)["written"], 1)
        self.assertEqual(import_form(updated, self.d / "yes.docx", True)["written"], 0)
        self.assertEqual(library(updated)["facts"]["REQ"]["value"], "require\ttwo")
        self.spec["client"] = "other"
        with self.assertRaisesRegex(ValueError, "归属"):
            prepare(self.src, self.spec, self.d / "third", path)

    def test_coverage_and_scope(self):
        for raw, expected in [
            ("n=1", "parsed"),
            ("def bad(", "failed"),
            ("def f():pass\ndef f():pass", "partial"),
        ]:
            self.f.write_text(raw)
            report = inventory(self.src, ["tool.py", "brief.txt"])
            self.assertEqual(report["tool.py"]["analysis"], expected)
            self.assertTrue(report["brief.txt"]["partial"])
        with self.assertRaisesRegex(ValueError, "目录外"):
            prepare(self.src, self.spec, self.src / "bad")
        (self.d / "other.txt").write_text("abc")
        self.spec["extracts"]["REQ"]["file"] = "../other.txt"
        with self.assertRaisesRegex(ValueError, "工作区"):
            prepare(self.src, self.spec, self.d / "bad")

    def test_word_resaved_caption(self):
        from docx import Document
        from docx.oxml import OxmlElement
        from docx.oxml.ns import qn
        from flow import view
        from word import bookmark

        doc = Document()
        bookmark(doc.add_heading("说明", 1), "3")
        p = doc.add_paragraph("图", "Caption")
        fld = OxmlElement("w:fldSimple")
        fld.set(qn("w:instr"), r" STYLEREF 1 \s ")
        p._p.append(fld)
        fld.append(p.add_run("3")._r)
        p.add_run("-1　说明")
        path = self.d / "caption.docx"
        doc.save(path)
        self.assertEqual(view(path, ["3"], captions=True)[0]["3"][1], ["图3-1　说明"])

    def test_simultaneous_module_change(self):
        before = inventory(self.src, ["tool.py"])
        self.f.write_text("LIMIT=2\ndef run():return 2")
        patch = changed(
            before,
            inventory(self.src, ["tool.py"]),
            [
                {"file": "tool.py", "symbol": "run", "sections": ["A"]},
                {"file": "tool.py", "symbol": "other", "sections": ["B"]},
            ],
        )
        self.assertTrue(patch[0]["review_file"])
        self.assertEqual(patch[0]["review"], ["A", "B"])
