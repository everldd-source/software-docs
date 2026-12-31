"""Cross-document discovery without scenario vocabulary."""

import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "software-docs/scripts"))
from discovery import discover, pairs
from forms import digest


class Discovery(unittest.TestCase):
    def setUp(self):
        rows = [
            ("纸票限一次", "A"),
            ("纸票限一次！", "A"),
            ("纸票可以多次使用", "B"),
            ("废弃", "C"),
            ("！？", "C"),
        ]
        self.p = {
            "items": {
                str(i): {"text": s, "locations": [[name, "一", i, 1]]}
                for i, (s, name) in enumerate(rows)
            }
        }
        self.p["batch"] = digest(self.p)

    def test_cross_doc_and_shared_text(self):
        first = discover(self.p)["candidates"]
        self.assertEqual([r["id"] for r in first["0"]], ["2"])
        self.assertEqual(first["4"], [])
        del self.p["batch"]
        self.p["items"]["0"]["locations"].append(["D", "二", 6, 1])
        self.p["batch"] = digest(self.p)
        self.assertEqual(discover(self.p)["candidates"]["0"][0]["id"], "1")

    def test_off_list_and_stale(self):
        g = {
            "batch": self.p["batch"],
            "topics": [{"topic": "适用期限", "ids": ["0", "1", "3"]}],
            "singletons": ["2"],
        }
        r = pairs(self.p, g)
        self.assertEqual([e["ids"] for e in r["pairs"]], [["0", "3"], ["1", "3"]])
        self.assertIn(("0", "2"), r["review_singletons"])
        g["singletons"] = ["3"]
        with self.assertRaises(ValueError):
            pairs(self.p, g)
        self.p["items"]["0"]["text"] = "已修订"
        with self.assertRaises(ValueError):
            discover(self.p)
