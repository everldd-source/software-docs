"""Exercise schema disclosure limits and reviewed project handoff."""

import csv
import json
import sqlite3
import sys
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "software-docs/scripts"))
from engineering import dictionary, files, restore, schema, seal, sha
from forms import digest
from suite import draft, save


class RestoreDiagnostics(unittest.TestCase):
    def rejected(self, expected, actual):
        receipt = {"files": {}, "environment": expected}
        with (
            patch.object(Path, "exists", return_value=False),
            patch("engineering.sha", return_value="stamp"),
            patch("engineering.read", return_value=receipt),
            patch("engineering.files", return_value={}),
            patch("engineering.installation", return_value=actual),
            patch("engineering.shutil.copytree") as copy,
            self.assertRaisesRegex(ValueError, "请按清单恢复工具、依赖及模板版本") as error,
        ):
            restore(Path("archive"), Path("proof"), "stamp", Path("next"))
        copy.assert_not_called()
        return str(error.exception)

    def test_missing_distribution_names_package(self):
        from importlib.metadata import PackageNotFoundError
        from engineering import installation

        with patch("engineering.version", side_effect=PackageNotFoundError("missing")):
            with self.assertRaisesRegex(ValueError, "缺少依赖 python-docx"):
                installation()

    def test_restore_explains_environment_drift_before_copy(self):
        message = self.rejected(
            {
                "python": "3.11.2",
                "dependencies": {"Pillow": "10.0", "lxml": "5.0"},
                "skill": {"scripts/a.py": "private", "templates/a.docx": "old"},
            },
            {
                "python": "3.12.0",
                "dependencies": {"Pillow": "11.0", "lxml": "5.0"},
                "skill": {"scripts/b.py": "private", "templates/a.docx": "new"},
            },
        )
        for detail in (
            "Python 期望 3.11.2，实际 3.12.0",
            "Pillow 期望 10.0，实际 11.0",
            "缺少 scripts/a.py",
            "多余 scripts/b.py",
            "内容变化 templates/a.docx",
        ):
            self.assertEqual(message.count(detail), 1, message)
        self.assertNotRegex(message, "private|old|new|lxml")

    def test_restore_bounds_each_group_and_hides_unsafe_values(self):
        message = self.rejected(
            {
                "dependencies": {"Pillow": "10.0", "bad": "C:/private"},
                "skill": {"/private": "secret", "templates/a.docx": "secret"},
            },
            {
                "dependencies": {"lxml": "5.0"},
                "skill": {
                    **{f"scripts/{i:02}.py": "secret" for i in range(50)},
                    "templates/b.docx": "secret",
                },
            },
        )
        self.assertIn("Pillow 期望 10.0，实际 缺少", message)
        self.assertIn("lxml 期望 缺少，实际 5.0", message)
        self.assertIn("模板缺少 templates/a.docx", message)
        self.assertIn("模板多余 templates/b.docx", message)
        self.assertNotRegex(message, "private|secret|scripts/49")
        self.assertIn("另有 45 项", message)


class Engineering(unittest.TestCase):
    def setUp(self):
        tmp = TemporaryDirectory(dir=ROOT / "build/tests")
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)
        self.folder = self.root / "project"
        src = self.folder / "input"
        work = self.folder / "issue"
        src.mkdir(parents=True)
        work.mkdir()
        for d in (src, work):
            save(
                d / "facts.yaml",
                {
                    "version": "1",
                    "facts": {},
                    "intake": {
                        "previous": "sample",
                        "selection": digest({"version": "1"}),
                    },
                },
            )
            save(d / "case.yaml", {"books": ["SUM"]})
        save(src / "selection.yaml", {"version": "1"})
        save(src / "SUM.yaml", {"links": {}})
        save(work / "SUM.plan.yaml", {"links": {}})
        (work / "SUM.auto.md").write_text(draft("SUM", {"links": {}}), encoding="utf8")
        save(
            work / "db.yaml",
            {"project": "demo", "client": "example", "version": "1", "facts": {}},
        )
        for name in (
            "index.csv",
            "SUM.md",
            "SUM.audit.json",
            "SUM.returned.md",
            "drafts/SUM.docx",
            "word/SUM.docx",
            "word/SUM.pdf",
            "../returns/SUM.docx",
        ):
            path = work / name
            path.parent.mkdir(exist_ok=True)
            path.write_bytes(b"fixture")
        save(work / "prepared.json", {"books": ["SUM"]})
        save(
            work / "changes.json",
            {"SUM": {"returned": sha(self.folder / "returns/SUM.docx"), "changes": {}}},
        )
        self.freeze()
        self.receipt = self.root / "proof.json"
        self.dest = self.root / "next"

    def freeze(self):
        work = self.folder / "issue"
        for name in ("audit.json", "review.json"):
            (work / name).unlink(missing_ok=True)
        save(
            work / "audit.json", {"issues": [], "books": ["SUM"], "hashes": files(work)}
        )
        save(
            work / "review.json",
            {"status": "已复核", "notes": "样本", "audit": sha(work / "audit.json")},
        )

    def test_missing_book_even_when_audit_recreated(self):
        (self.folder / "issue/word/SUM.pdf").unlink()
        self.freeze()
        with self.assertRaisesRegex(ValueError, "必备"):
            seal(self.folder, self.receipt)

    def test_unchanged_book_must_have_return(self):
        (self.folder / "issue/changes.json").write_text('{"SUM":{}}')
        self.freeze()
        with self.assertRaisesRegex(ValueError, "回传记录"):
            seal(self.folder, self.receipt)

    def test_unchanged_book_missing_original(self):
        (self.folder / "returns/SUM.docx").unlink()
        with self.assertRaises((ValueError, OSError)):
            seal(self.folder, self.receipt)

    def test_escaped_names(self):
        path = self.root / "test.db"
        db = sqlite3.connect(path)
        db.execute("""CREATE TABLE t("=a" TEXT, "'=a" TEXT)""")
        db.close()
        out = self.root / "index.csv"
        dictionary(schema(path, ["t"]), out)
        with out.open(encoding="utf-8-sig") as stream:
            rows = list(csv.DictReader(stream))
        self.assertEqual(
            [(r["列号"], r["列"]) for r in rows], [("0", "'=a"), ("1", "''=a")]
        )

    def test_no_rows_or_defaults(self):
        path = self.root / "a.db"
        db = sqlite3.connect(path)
        db.executescript("""
        CREATE TABLE team(id INTEGER PRIMARY KEY);
        CREATE TABLE member(id INTEGER, team INTEGER REFERENCES team(id),
          note TEXT DEFAULT 'private_default',PRIMARY KEY(team,id));
        CREATE INDEX ix ON member(lower(note)) WHERE team IS NOT NULL;
        INSERT INTO member VALUES(1,2,'private_record');
        """)
        db.close()
        before = sha(path)
        result = schema(path, ["member"])
        self.assertEqual(sha(path), before)
        self.assertNotIn("private", json.dumps(result))
        data = result["tables"]["member"]
        self.assertEqual([x["pk"] for x in data["columns"]], [2, 1, 0])
        self.assertEqual(data["foreign_keys"][0]["table"], "team")
        ix = next(x for x in data["indexes"] if x["name"] == "ix")
        self.assertEqual(ix["partial"], 1)
        self.assertIsNone(ix["keys"][0]["name"])
        with self.assertRaises(ValueError):
            schema(path, ["missing"])

    def test_relocate_then_detect_extra_missing_and_changed(self):
        stamp = seal(self.folder, self.receipt)["receipt"]
        restore(self.folder, self.receipt, stamp, self.dest)
        self.assertEqual(files(self.dest), files(self.folder))
        for operation in ["extra", "edit", "remove"]:
            p = (
                self.dest
                / "input"
                / ("notes" if operation == "extra" else "facts.yaml")
            )
            prev = p.read_bytes() if p.exists() else None
            if operation == "remove":
                p.unlink()
            else:
                p.write_text("edit")
            with self.assertRaisesRegex(ValueError, "增删改"):
                restore(self.dest, self.receipt, stamp, self.root / "again")
            if prev is None:
                p.unlink()
            else:
                p.write_bytes(prev)

    def test_reject_untrusted_receipt_or_changed_issue(self):
        seal(self.folder, self.receipt)
        with self.assertRaisesRegex(ValueError, "摘要"):
            restore(self.folder, self.receipt, "0" * 64, self.dest)
        (self.folder / "issue" / "db.yaml").write_text("{}")
        with self.assertRaisesRegex(ValueError, "发稿"):
            seal(self.folder, self.root / "new.json")

    def test_link_is_not_portable(self):
        (self.folder / "copy").hardlink_to(self.folder / "input" / "facts.yaml")
        with self.assertRaisesRegex(ValueError, "独立"):
            files(self.folder)

    def test_input_must_match_auto_text(self):
        (self.folder / "input" / "SUM.yaml").write_text(
            '{"body":{"1.1":"new"},"links":{}}'
        )
        with self.assertRaisesRegex(ValueError, "自动稿"):
            seal(self.folder, self.receipt)

    def test_selection_not_interchangeable(self):
        (self.folder / "input/selection.yaml").write_text('{"version":"1","files":[]}')
        with self.assertRaisesRegex(ValueError, "选材"):
            seal(self.folder, self.receipt)
