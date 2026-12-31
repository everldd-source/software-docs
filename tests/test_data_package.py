"""Package allowlist, attachment binding and scaled drawings."""

import sys
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path[:0] = [str(ROOT / "software-docs/scripts"), str(ROOT / "examples/qinglan")]
from data_package import build, reconstruct
from docx import Document
from docx.oxml.ns import qn
from drawing_trial import add_shape
from drawings import WPG
from packet_trial import append_package, deepen
from unmarked import snapshot


class Packages(unittest.TestCase):
    def test_container(self):
        for suffix, data in [
            ("csv", b'x,y\r\n"one,two",3\r\n'),
            ("txt", "备忘录".encode() * 300),
        ]:
            name = "file." + suffix
            blob = build(name, data)
            self.assertEqual(reconstruct(blob), (blob, name, data))
            for offset in [10, 512, 1155, 1290, 1536, 2048, 2068, 2089]:
                altered = bytearray(blob)
                altered[offset] ^= 1
                with self.assertRaises(ValueError):
                    reconstruct(bytes(altered))
            for invalid in (blob + b"x", blob[:-512]):
                with self.assertRaises(ValueError):
                    reconstruct(invalid)

    def test_reject_unsafe(self):
        for name in (
            "bad.bin",
            "x.exe.txt",
            "A.TXT",
            "../x.txt",
            "d:x.txt",
            "NUL.txt",
            "Com1.csv",
        ):
            with self.assertRaises(ValueError):
                build(name, b"data")
        for row in (
            "a,b\n1,  =1+1",
            'a," @test"',
            "a,＋23",
            "a,\t-1",
            "a,\x00",
            "a,b\nc",
            "a,1;=2",
        ):
            with self.assertRaises(ValueError):
                build("values.csv", row.encode())

    def test_reject_substitution(self):
        d = Document()
        append_package(d.add_paragraph(), "audit.txt", b"saved", 0)
        self.assertEqual(snapshot(d)[0]["attachments"][0]["text"], "saved")
        obj = next(d._element.iter(qn("w:object")))
        part = d.part.rels[obj[-1].get(qn("r:id"))].target_part
        part._blob = build("audit.txt", b"replaced")
        with self.assertRaisesRegex(ValueError, "预览"):
            snapshot(d)

    def test_scale_and_offset(self):
        for field, value in [("cx", "0"), ("cx", "220000"), ("x", "-1000")]:
            d = Document()
            p = d.add_paragraph()
            add_shape(p, True, 4, "336677", nested=True)
            anchor = next(p._p.iter(qn("wp:anchor")))
            deepen(anchor, 4)
            snapshot(d)
            inner = list(anchor.iter(WPG + "grpSp"))[-1]
            tag = "a:chExt" if field == "cx" else "a:off"
            next(inner.iter(qn(tag))).set(field, value)
            with self.assertRaises(ValueError):
                snapshot(d)
