"""Regression coverage for floating pictures, reviewed spreadsheets and placement."""

import sys
import tempfile
import unittest
from io import BytesIO
from pathlib import Path
from zipfile import ZipFile

from docx import Document
from docx.oxml.ns import qn

ROOT = Path(__file__).resolve().parents[1]
sys.path[:0] = [str(ROOT / "software-docs/scripts"), str(ROOT / "examples/qinglan")]
from attachments import spreadsheet
from complex_trial import attach, floating, workbook
from objects import query
from unmarked import proposal, reconcile, snapshot


class Recovery(unittest.TestCase):
    def setUp(self):
        root = ROOT / "build/tests"
        root.mkdir(parents=True, exist_ok=True)
        tmp = tempfile.TemporaryDirectory(dir=root)
        self.addCleanup(tmp.cleanup)
        self.inputs = [
            Path(tmp.name) / (s + ".docx") for s in ("base", "human", "next")
        ]
        self.out = Path(tmp.name) / "candidate.docx"

    def sample(self, kind="attachment"):
        for i, path in enumerate(self.inputs):
            doc = Document()
            doc.core_properties.subject = "客户甲"
            doc.core_properties.title = "交接"
            doc.add_paragraph("上文")
            for j in range(1 if kind == "attachment" else 2):
                p = doc.add_paragraph("同题" if kind == "repeat" else f"插图{j}")
                if kind == "attachment":
                    attach(p.add_run(), workbook("新" if i == 1 else "旧"), "346789")
                floating(
                    p.add_run(), "336699", 10000 * (j + 1) + (100 if i == 1 else 0)
                )
            doc.add_paragraph("下文")
            doc.save(path)

    def decision(self):
        return dict(proposal(*self.inputs), approved=True)

    def test_reviewed_attachment_and_floating_position(self):
        self.sample()
        with self.assertRaises(ValueError):
            reconcile(*self.inputs, self.out)
        result = reconcile(*self.inputs, self.out, decision=self.decision())
        self.assertEqual(
            snapshot(Document(self.out)), snapshot(Document(self.inputs[1]))
        )
        self.assertEqual(result["objects"][0]["floating"][0]["positionH"][-1], "10100")
        with ZipFile(self.out) as z:
            self.assertEqual(
                [z.read(n) for n in z.namelist() if n.startswith("word/embeddings/")],
                [workbook("新")],
            )

    def test_tampered_preview_or_proposal(self):
        self.sample()
        decision = self.decision()
        doc = Document(self.inputs[1])
        item = query(doc._element, ".//w:object")[0][-2][0]
        item.set(qn("r:id"), query(doc._element, ".//a:blip")[0].get(qn("r:embed")))
        doc.save(self.inputs[1])
        with self.assertRaisesRegex(ValueError, "证据变化"):
            reconcile(*self.inputs, self.out, decision=decision)
        self.assertFalse(self.out.exists())

    def test_reject_external_and_binary(self):
        self.sample()
        doc = Document(self.inputs[1])
        obj = query(doc._element, ".//w:object")[0][-1]
        obj.set("Type", "Link")
        doc.save(self.inputs[1])
        with self.assertRaises(ValueError):
            self.decision()
        with self.assertRaises(ValueError):
            spreadsheet(b"not an xlsx")
        for name, body in (
            ("xl/vbaProject.bin", b"<vba/>"),
            ("xl/externalLinks/link1.xml", b"<links/>"),
        ):
            data = BytesIO(workbook("合规"))
            with ZipFile(data, "a") as zipfile:
                zipfile.writestr(name, body)
            with self.assertRaises(ValueError):
                spreadsheet(data.getvalue())

    def test_floating_conflict(self):
        self.sample()
        doc = Document(self.inputs[2])
        query(doc._element, ".//wp:posOffset")[0].text = "3000"
        doc.save(self.inputs[2])
        with self.assertRaisesRegex(ValueError, "双方修改"):
            reconcile(*self.inputs, self.out, decision=self.decision())
        self.assertFalse(self.out.exists())

    def test_distinct_labels_without_markers(self):
        self.sample("label")
        result = reconcile(*self.inputs, self.out)
        self.assertEqual(len(result["changes"]), 2)
        self.assertEqual(
            snapshot(Document(self.out)), snapshot(Document(self.inputs[1]))
        )

    def test_same_caption_swapped_and_confirmed(self):
        self.sample("repeat")
        doc = Document(self.inputs[1])
        a, b = doc.paragraphs[1:3]
        a._p.addprevious(b._p)
        doc.save(self.inputs[1])
        for pairs in ([], [[2, 3, 2]], [[2, 2, 2], [3, 2, 3]]):
            with self.assertRaises(ValueError):
                reconcile(
                    *self.inputs, self.out, decision=dict(self.decision(), pairs=pairs)
                )
            self.assertFalse(self.out.exists())
        decision = dict(self.decision(), pairs=[[2, 3, 2], [3, 2, 3]])
        reconcile(*self.inputs, self.out, decision=decision)
        self.assertEqual(snapshot(Document(self.out)), snapshot(doc)[::-1])

    def test_repeated_separator_and_swapped_pair(self):
        self.sample("repeat")
        for path in self.inputs:
            doc = Document(path)
            if path == self.inputs[1]:
                doc.paragraphs[1]._p.addprevious(doc.paragraphs[2]._p)
            doc.paragraphs[2].insert_paragraph_before("图例")
            doc.paragraphs[-1].insert_paragraph_before("图例")
            doc.save(path)
        with self.assertRaisesRegex(ValueError, "歧义"):
            reconcile(*self.inputs, self.out)
        selection = dict(self.decision(), pairs=[[2, 4, 2], [4, 2, 4]])
        reconcile(*self.inputs, self.out, decision=selection)
        self.assertEqual(
            snapshot(Document(self.out)), snapshot(Document(self.inputs[1]))[::-1]
        )
        self.assertEqual(
            [p.text for p in Document(self.out).paragraphs].count("图例"), 2
        )

    def test_opaque_object_inventory_does_not_activate_or_approve(self):
        from hashlib import sha256

        from attachments import inventory
        from docx.oxml import OxmlElement

        self.sample()
        path = self.inputs[1]
        doc = Document(path)
        obj = query(doc._element, ".//w:object")[0][-1]
        obj.set("ProgID", "Package")
        data = b"opaque test data"
        doc.part.rels[obj.get(qn("r:id"))].target_part._blob = data
        pict = OxmlElement("w:pict")
        pict.append(OxmlElement("w:txbxContent"))
        doc.sections[0].header.paragraphs[0].add_run()._r.append(pict)
        doc.save(path)
        before = path.read_bytes()
        result = inventory(path)
        self.assertEqual(before, path.read_bytes())
        self.assertTrue(
            any(
                row["textbox"] and "header" in row["story"] for row in result["objects"]
            )
        )
        self.assertIn(sha256(data).hexdigest(), result["parts"].values())
        with self.assertRaises(ValueError):
            self.decision()

    def test_styled_workbook(self):
        from importlib.util import find_spec

        if find_spec("openpyxl") is None:
            self.skipTest("可选的办公工作簿演练依赖 openpyxl")
        from openpyxl import Workbook
        from openpyxl.styles import Font

        book = Workbook()
        sheet = book.active
        sheet["A1"] = "交接"
        sheet["A1"].font = Font(bold=True)
        sheet["B1"] = 5
        data = BytesIO()
        book.save(data)
        spreadsheet(data.getvalue())
        for old, new in [(b's="1"', b's="997"'), (b"<v>5</v>", b"<f>1+4</f><v>5</v>")]:
            bad = BytesIO()
            with ZipFile(data) as z, ZipFile(bad, "w") as out:
                for name in z.namelist():
                    raw = z.read(name)
                    if name.endswith("/sheet1.xml"):
                        self.assertIn(old, raw)
                        raw = raw.replace(old, new)
                    out.writestr(name, raw)
            with self.assertRaises(ValueError):
                spreadsheet(bad.getvalue())
        sheet["B1"].number_format = ";;;"
        hidden = BytesIO()
        book.save(hidden)
        with self.assertRaises(ValueError):
            spreadsheet(hidden.getvalue())
