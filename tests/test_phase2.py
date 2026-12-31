"""Independent sources, execution verdicts, saved values and edits."""

import copy
import sys
import tempfile
import unittest
from pathlib import Path

from docx import Document

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "software-docs/scripts"))
from acceptance import match_binding
from baseline import execution, graph, local, sha
from flow import bind_fields, recover, view
from rules import merge
from sample import META
from sources import changed, inventory
from word import generate


class PhaseTwo(unittest.TestCase):
    def setUp(self):
        tests = ROOT / "build/tests"
        tests.mkdir(parents=True, exist_ok=True)
        tmp = tempfile.TemporaryDirectory(dir=tests)
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)
        spec = self.root / "spec.md"
        spec.write_text("REQ-A 查询\nREQ-B 保存\n", encoding="utf8")
        self.ledger = {
            "confirmed": True,
            "sources": [
                {
                    "id": "S" + n,
                    "status": "allocated",
                    "location": n,
                    "line": i,
                    "file": spec.name,
                    "sha256": sha(spec),
                    "text": "REQ-" + n,
                    "requirements": [n],
                }
                for i, n in enumerate("AB", 1)
            ],
        }
        self.model = {
            "project": "demo",
            "client": "c",
            "version": "2",
            "build": "build-3",
            "suite": "suite-1",
            "baseline": {"spec": sha(spec)},
        }
        self.log = {**self.model, "steps": [], "operator": "test", "time": "2026-12-31"}
        self.model.update(requirements=[], designs=[], cases=[])
        for uid in "AB":
            self.model["requirements"].append(
                {
                    "id": uid,
                    "statement": "检查" + uid,
                    "method": "测试",
                    "criterion": "≤2秒",
                    "sources": ["S" + uid],
                }
            )
            self.model["designs"].append(
                {"id": "D" + uid, "name": "设计" + uid, "requirements": [uid]}
            )
            steps = [
                {"step": i, "input": uid + str(i), "op": "<=", "target": 2, "unit": "s"}
                for i in (1, 2)
            ]
            self.model["cases"].append(
                {
                    "id": "T" + uid,
                    "requirements": [uid],
                    "designs": ["D" + uid],
                    "steps": steps,
                }
            )
            for s in steps:
                self.log["steps"].append(
                    {
                        "case": "T" + uid,
                        "step": s["step"],
                        "input": s["input"],
                        "actual": 2,
                        "unit": "s",
                        "passed": True,
                    }
                )

    def test_missing_complete_chain(self):
        self.assertEqual(
            graph(self.ledger, self.model, self.root)["reverse"]["TA"], ["A"]
        )
        for kind in ("requirements", "designs", "cases"):
            self.model[kind].pop()
        with self.assertRaisesRegex(ValueError, "未覆盖"):
            graph(self.ledger, self.model, self.root)

    def test_design_mismatch_and_many_to_many(self):
        self.model["cases"][0]["designs"] = ["DB"]
        with self.assertRaisesRegex(ValueError, "无关设计"):
            graph(self.ledger, self.model, self.root)
        self.model["cases"][0].update(designs=["DA", "DB"], requirements=["A", "B"])
        self.assertEqual(
            graph(self.ledger, self.model, self.root)["forward"]["B"]["cases"],
            ["TA", "TB"],
        )

    def test_same_revision_source_changed(self):
        (self.root / "spec.md").write_text("new", encoding="utf8")
        with self.assertRaisesRegex(ValueError, "来源已变化"):
            graph(self.ledger, self.model, self.root)
        with self.assertRaises(ValueError):
            local(self.root, "../")

    def test_rejudge_threshold(self):
        self.assertEqual(execution(self.model, self.log)["TA/1"], 2)
        for k, v in (("op", "<"), ("op", "?"), ("unit", "ms"), ("target", True)):
            model = copy.deepcopy(self.model)
            model["cases"][0]["steps"][0][k] = v
            with self.subTest(k=k, v=v), self.assertRaises(ValueError):
                execution(model, self.log)

    def test_reject_wrong_step_and_version(self):
        for k, v in (
            ("step", 2),
            ("step", True),
            ("case", "TB"),
            ("input", "A2"),
            ("passed", 1),
            ("actual", 3),
        ):
            log = copy.deepcopy(self.log)
            log["steps"][0][k] = v
            with self.subTest(k=k), self.assertRaises(ValueError):
                execution(self.model, log)
        for k in ("client", "build", "suite", "version", "baseline"):
            with self.subTest(k=k), self.assertRaises(ValueError):
                execution(self.model, {**self.log, k: "old"})
        with self.assertRaisesRegex(ValueError, "缺实测"):
            execution(self.model, {**self.log, "steps": self.log["steps"][:-1]})

    def test_fact_binding(self):
        plan = {"links": {"3": ["R"]}, "body": {"3": "响应 {{fact:R}}"}}
        db = {"facts": {"R": {"status": "已确认", "value": "≤2秒"}}}
        self.assertEqual(bind_fields(plan, db)["body"]["3"], "响应 ≤2秒")
        db["facts"]["R"]["value"] = "≤3秒"
        self.assertEqual(bind_fields(plan, db)["body"]["3"], "响应 ≤3秒")
        db["facts"]["R"]["status"] = "待确认"
        with self.assertRaises(ValueError):
            bind_fields(plan, db)

    def test_recover_and_merge_table(self):
        t = "<!-- block:3 -->\n# 3 需求\n\n|编号|条件|判据|\n|A|交流|≤2秒|\n|B|直流|≤3秒|\n"
        md = self.root / "old.md"
        md.write_text(t, encoding="utf8")
        src = self.root / "original.docx"
        human = self.root / "edited.docx"
        revised = self.root / "revised.md"
        generate(md, META, src)
        d = Document(src)
        d.tables[-1].cell(1, 1).text = "交流供电"
        d.save(human)
        self.assertEqual(
            recover(md, src, human, revised)["review_original_objects"], []
        )
        text = revised.read_text(encoding="utf8")
        merged, flags = merge(t, text, t.replace("≤2", "≤1"))
        self.assertFalse(flags)
        self.assertIn("|A|交流供电|≤1秒|", merged)
        for other in (
            t.replace("交流", "其他"),
            t.replace("|B|", "|A|"),
            t.replace("|A|交流|≤2秒|\n", ""),
        ):
            out, issues = merge(t, text, other)
            self.assertEqual(issues, ["3"])
            self.assertIn("交流供电", out)

    def test_word_pairing(self):
        md = self.root / "values.md"
        md.write_text(
            "<!-- block:3 -->\n# 3 需求\n\n|对象|条件|判据|\n|A|快|≤2秒|\n|A|慢|≤3秒|\n",
            encoding="utf8",
        )
        src = self.root / "result.docx"
        generate(md, META, src)
        rule = {
            "block": "3",
            "object": "A",
            "field": "criterion",
            "column": "判据",
            "row": {"对象": "A", "条件": "快"},
        }
        values = {"A": {"criterion": "≤2秒"}}
        match_binding(view(src, ["3"])[0], rule, values)
        with self.assertRaises(ValueError):
            match_binding(view(src, ["3"])[0], dict(rule, row={"对象": "A"}), values)
        doc = Document(src)
        a, b = doc.tables[-1].cell(1, 2), doc.tables[-1].cell(2, 2)
        a.text, b.text = b.text, a.text
        doc.save(src)
        with self.assertRaises(ValueError):
            match_binding(view(src, ["3"])[0], rule, values)

    def test_source_impact(self):
        f = self.root / "app.py"
        f.write_text(
            "raise RuntimeError()\nclass C:\n def run(self):return 1\n", encoding="utf8"
        )
        first = inventory(self.root, [f.name])
        f.write_text(f.read_text("utf8").replace("1", "2"), encoding="utf8")
        delta = changed(
            first,
            inventory(self.root, [f.name]),
            [{"file": f.name, "symbol": "C.run", "sections": ["SDD/5.u"]}],
        )
        self.assertEqual(delta[0]["review"], ["SDD/5.u"])

    def test_qt_export_offsets_and_unknown_macros(self):
        try:
            import tree_sitter_cpp
            from tree_sitter import Language, Parser
        except ImportError:
            self.skipTest("选装 C++ 解析器未安装")
        import hashlib

        from sources import qt_source

        parser = Parser(Language(tree_sitter_cpp.language()))
        protected = (
            b"// class API_EXPORT Hidden { Q_OBJECT\n"
            b"#define X Q_OBJECT\n"
            b"#if defined(Q_OBJECT)\n#endif\n"
            b'const char *s = "Q_OBJECT";\n'
            b'const char *r = R"tag(\nQTEST_MAIN(Dummy)\n)tag";\n'
        )
        self.assertEqual(qt_source(protected, parser), protected)
        cpp = self.root / "case.hpp"
        line = "void setProperty(int n) {\n    emit changed(n);\n}"
        data = (
            "// 中文位置\nnamespace Scene {\nclass VIEW_EXPORT Object {\n"
            "Q_OBJECT\nQ_DECLARE_TR_FUNCTIONS(Object)\npublic:\n"
            + line
            + "\nvoid setProperty(double n);\nsignals: void changed(int);\n};\n}\n"
            "QTEST_MAIN(Panel)\n"
        ).encode()
        cpp.write_bytes(data)
        item = inventory(self.root, [cpp.name])[cpp.name]
        self.assertFalse(item["partial"])
        symbols = item["symbols"]
        self.assertEqual(
            set(symbols),
            {
                "Scene::Object::setProperty(int n)",
                "Scene::Object::setProperty(double n)",
                "Scene::Object::changed(int)",
            },
        )
        entry = symbols["Scene::Object::setProperty(int n)"]
        self.assertEqual(entry["lines"], [7, 9])
        self.assertEqual(entry["sha256"], hashlib.sha256(line.encode()).hexdigest())
        for broken in [b"OTHER_DECL(Panel)\n", b"void f() {", b"void ) bad;"]:
            cpp.write_bytes(data + broken)
            self.assertTrue(inventory(self.root, [cpp.name])[cpp.name]["partial"])

    def test_cpp_overloads(self):
        try:
            import tree_sitter_cpp
        except ImportError:
            self.skipTest("选装 C++ 解析器未安装")
        self.assertIsNotNone(tree_sitter_cpp.language())
        cpp = self.root / "widget.hpp"
        cpp.write_text(
            "class Panel { Q_OBJECT signals: void done(int); public slots: void send(int); void send(double); };",
            encoding="utf8",
        )
        data = inventory(self.root, [cpp.name])[cpp.name]
        self.assertFalse(data["partial"])
        self.assertEqual(
            set(data["symbols"]),
            {"Panel::done(int)", "Panel::send(int)", "Panel::send(double)"},
        )
