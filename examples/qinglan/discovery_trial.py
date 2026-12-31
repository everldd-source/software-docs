"""Unpaired trial. Keep the answer key out of the discovery and review steps."""

import json
import sys
from pathlib import Path

from docx import Document

sys.path.insert(0, str(Path(__file__).resolve().parents[2] / "software-docs/scripts"))
from baseline import require, sha
from discovery import discover, pairs
from reading import collect


def save(path, data):
    with path.open("x", encoding="utf8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


def read(path):
    return json.loads(path.read_text("utf-8-sig"))


def prepare(work, folder, ref, lines):
    phrases = lines.read_text("utf-8-sig").splitlines()
    files = sorted(folder.glob("*.docx"))
    require(
        20 <= len(phrases) <= 500
        and len(phrases) == len(set(phrases))
        and all(s.strip() for s in phrases)
        and len(files) == 20,
        "需要20至500条不同的陈述和20份文件",
    )
    dest = work / "documents"
    dest.mkdir(parents=True)
    for i, file in enumerate(files):
        doc = Document(file)
        # Two occurrences guarantee cross-document evidence even for co-located statements.
        for j in range(i, len(phrases), len(files)):
            s = phrases[j]
            p = doc.add_paragraph()
            p.add_run(s[:4]).bold = True
            p.add_run(s[4:])
            doc.add_table(rows=1, cols=1).cell(0, 0).text = phrases[
                (j + 7) % len(phrases)
            ]
        doc.save(dest / file.name)
    packet = collect(dest, ref)
    save(work / "packet.json", packet)
    save(work / "shortlist.json", discover(packet))
    baseline = {row["text"] for row in collect(folder, ref)["items"].values()}
    delta = {
        i: r["text"] for i, r in packet["items"].items() if r["text"] not in baseline
    }
    require(set(delta.values()) == set(phrases), "有句子未进入盲测")
    save(work / "delta.json", delta)
    save(
        work / "sample.json",
        {"batch": packet["batch"], "source": sha(lines), "count": len(phrases)},
    )


def lock(work, topics):
    p = read(work / "packet.json")
    groups = read(topics)
    proposed = pairs(p, groups)
    sample = read(work / "sample.json")
    require(sample["batch"] == p["batch"], "样本批次不一致")
    proposed["sample"] = sample
    assigned = set(groups.get("singletons", [])) | {
        i for g in groups["topics"] for i in g["ids"]
    }
    require(
        assigned == read(work / "delta.json").keys(), "新增段落未完全归组或包含无关段落"
    )
    allowed = {tuple(e["ids"]) for e in proposed["pairs"]}
    disputed = {}
    for row in groups["conflicts"]:
        edge = tuple(sorted(row["ids"]))
        require(
            edge in allowed and edge not in disputed and row["reason"].strip(),
            "冲突缺少跨文档证据或理由",
        )
        disputed[edge] = row["reason"]
    for e in proposed["pairs"]:
        e["conflict"] = disputed.get(tuple(e["ids"]))
    proposed["shortlist_sha256"] = sha(work / "shortlist.json")
    proposed["topics_sha256"] = sha(topics)
    save(work / "locked.json", proposed)
    print(sha(work / "locked.json"))


def score(work, lines, key, expected_hash):
    locked = read(work / "locked.json")
    packet = read(work / "packet.json")
    shortlist = read(work / "shortlist.json")
    require(
        sha(work / "locked.json") == expected_hash
        and sha(work / "shortlist.json") == locked["shortlist_sha256"]
        and shortlist == discover(packet)
        and locked["batch"] == packet["batch"],
        "预测或样本已变化",
    )
    texts = lines.read_text("utf-8-sig").splitlines()
    ids = {row["text"]: i for i, row in packet["items"].items()}
    require(
        locked.get(
            "sample", {"source": sha(lines), "count": 60, "batch": packet["batch"]}
        )
        == {"source": sha(lines), "count": len(texts), "batch": packet["batch"]}
        and 20 <= len(texts) <= 500
        and len(texts) == len(set(texts))
        and set(texts) == set(read(work / "delta.json").values()),
        "样本不匹配",
    )
    numbers = {ids[t]: j for j, t in enumerate(texts, 1)}

    size = len(texts)
    width = len(str(size))

    def pair(a, b):
        i, j = sorted((numbers[a], numbers[b]))
        return f"{i:0{width}d}-{j:0{width}d}"

    ranked = {
        pair(i, r["id"])
        for i, rows in shortlist["candidates"].items()
        if i in numbers
        for r in rows
        if r["id"] in numbers
    }
    proposed = {pair(*r["ids"]) for r in locked["pairs"]}
    found = {pair(*r["ids"]) for r in locked["pairs"] if r["conflict"]}
    labels = key.read_text("utf-8-sig").strip().split(",")
    universe = {
        f"{i:0{width}d}-{j:0{width}d}"
        for i in range(1, size + 1)
        for j in range(i + 1, size + 1)
    }
    related = {v[:-1] for v in labels}
    require(
        len(labels) == len(related)
        and related <= universe
        and all(v[-1] in "AB" for v in labels),
        "答案无效",
    )
    positive = {v[:-1] for v in labels if v.endswith("B")}

    def metrics(edges):
        return {
            "count": len(edges),
            "hit": len(edges & related),
            "missing": sorted(related - edges),
            "conflicts": len(edges & positive),
            "missed_conflicts": sorted(positive - edges),
        }

    result = {
        "total": len(universe),
        "related": len(related),
        "positive": len(positive),
        "shortlist": metrics(ranked),
        "topics": metrics(proposed),
        "union": metrics(proposed | ranked),
        "correct": len(positive & found),
        "false_alarm": sorted(found - positive),
        "missed": sorted(positive - found),
        "locked": expected_hash,
    }
    save(work / "score.json", result)
    print(result)


if __name__ == "__main__":
    if sys.argv[1] == "score":
        score(*map(Path, sys.argv[2:5]), sys.argv[5])
    else:
        {"prepare": prepare, "lock": lock}[sys.argv[1]](*map(Path, sys.argv[2:]))
