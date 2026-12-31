"""Cross-document discovery without scenario vocabulary."""

import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "software-docs/scripts"))
from discovery import discover, pairs, semantic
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
        self.assertEqual(r["outside_shortlist"], [("0", "3"), ("1", "3")])
        self.assertEqual(len(r["review_queue"]), 4)
        self.assertIn(("1", "3"), r["review_queue"])
        g["singletons"] = ["3"]
        with self.assertRaises(ValueError):
            pairs(self.p, g)
        self.p["items"]["0"]["text"] = "已修订"
        with self.assertRaises(ValueError):
            discover(self.p)

    def test_new_passages_get_an_extra_search_without_displacing_old_hits(self):
        from unittest.mock import patch

        try:
            import numpy as np
        except ImportError:
            self.skipTest("optional semantic dependencies unavailable")
        current = {"items": self.p["items"], "files": dict.fromkeys("ABC")}
        previous = {
            "items": {i: current["items"][i] for i in "024"},
            "files": current["files"],
        }
        for obj in (current, previous):
            obj["batch"] = digest(obj)
        vectors = np.array([[0, 1], [1, 0], [1, 0], [0, 1], [0, -1]])
        with patch("discovery.encode", return_value=(vectors, [3])):
            base = semantic(current, None, 1)
            extra = semantic(current, None, 1, previous=previous)
            self.assertEqual(base["candidates"], extra["candidates"])
            self.assertEqual(extra["truncated"], ["3"])
            self.assertEqual(
                extra["change_candidates"]["1"], [{"id": "3", "score": 0.0}]
            )
            groups = {"batch": current["batch"], "topics": [], "singletons": ["3"]}
            self.assertNotIn(("1", "3"), pairs(current, groups, base)["review_queue"])
            self.assertIn(
                ("1", "3"), pairs(current, groups, extra)["review_singletons"]
            )
            previous.pop("batch")
            previous["files"] = {"X": None}
            previous["batch"] = digest(previous)
            with self.assertRaisesRegex(ValueError, "文件集"):
                semantic(current, None, 1, previous=previous)

    def test_reordered_blind_lines_invalidate_score(self):
        import tempfile
        from contextlib import redirect_stdout
        from io import StringIO

        sys.path.insert(
            0, str(Path(__file__).resolve().parents[1] / "examples/qinglan")
        )
        from discovery_trial import lock, read, save, score, sha

        base = Path(__file__).resolve().parents[1] / "build/tests"
        base.mkdir(parents=True, exist_ok=True)
        with tempfile.TemporaryDirectory(dir=base) as td, redirect_stdout(StringIO()):
            folder = Path(td)
            lines = folder / "lines.txt"
            labels = folder / "key.txt"
            topics = folder / "topics.json"
            delta = {str(i): f"证据第{i}项" for i in range(120)}
            lines.write_text("\n".join(delta.values()), encoding="utf8")
            labels.write_text("001-002A", encoding="utf8")
            packet = {
                "items": {
                    k: {"locations": [[k, "正文", 1, 1]], "text": v}
                    for k, v in delta.items()
                }
            }
            batch = digest(packet)
            packet["batch"] = batch
            save(folder / "packet.json", packet)
            save(folder / "delta.json", delta)
            save(folder / "shortlist.json", discover(packet))
            save(
                folder / "sample.json",
                {"batch": batch, "source": sha(lines), "count": 120},
            )
            save(
                topics,
                {
                    "batch": batch,
                    "topics": [{"topic": "证据", "ids": ["0", "1"]}],
                    "singletons": list(delta)[2:],
                    "conflicts": [],
                },
            )
            lock(folder, topics)
            frozen = sha(folder / "locked.json")
            lines.write_text("\n".join(reversed(delta.values())), encoding="utf8")
            with self.assertRaisesRegex(ValueError, "样本不匹配"):
                score(folder, lines, labels, frozen)
            lines.write_text("\n".join(delta.values()), encoding="utf8")
            score(folder, lines, labels, frozen)
            self.assertEqual(read(folder / "score.json")["total"], 7140)
