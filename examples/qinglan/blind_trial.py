"""Place independent question pairs in isolated Word copies. No answer key at extraction."""

import json
import sys
from pathlib import Path

from docx import Document

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "software-docs/scripts"))
from baseline import require, sha
from reading import collect
from word import save


def exercise(source, out, questions, reference):
    raw = json.loads(questions.read_text("utf8"))
    names = sorted(p.name for p in source.glob("*.docx") if not p.name.startswith("~$"))
    require(len(names) == 20 and len(raw["pairs"]) == 60, "需要二十册及六十组句对")
    require(not out.exists(), "演练目录须全新")
    out.mkdir(parents=True)
    docs = [Document(source / name) for name in names]
    expected = []
    for i, pair in enumerate(raw["pairs"]):
        left, right = pair.split("|")
        a = i % 20
        b = (i + 1 + 6 * (i // 20)) % 20
        # Run fragmentation, table cells and ordinary body paragraphs.
        docs[a].add_paragraph(left)
        p = (
            docs[b].add_table(rows=1, cols=1).cell(0, 0).paragraphs[0]
            if i % 2
            else docs[b].add_paragraph()
        )
        split = len(right) // 2
        p.add_run(right[:split]).bold = True
        p.add_run(right[split:])
        expected.append([(names[a], left), (names[b], right)])
    for name, doc in zip(names, docs, strict=True):
        save(doc, out / name)
    packet = collect(out, reference)
    items = {
        row["text"]: (key, row["locations"]) for key, row in packet["items"].items()
    }
    cases = []
    for i, pair in enumerate(expected, 1):
        evidence = []
        for name, text in pair:
            key, locations = items[text]
            require(len(locations) == 1 and locations[0][0] == name, "跨册证据定位异常")
            evidence.append({"id": key, "text": text, "location": locations[0]})
        cases.append({"number": i, "left": evidence[0], "right": evidence[1]})
    result = {
        "batch": packet["batch"],
        "input": sha(questions),
        "sources": packet["references"],
        "cases": cases,
    }
    with (out / "cases.json").open("x", encoding="utf8") as f:
        json.dump(result, f, ensure_ascii=False, indent=2)
    return result


if __name__ == "__main__":
    print(exercise(*map(Path, sys.argv[1:]))["batch"])
