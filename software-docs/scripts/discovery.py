"""Unpaired cross-document retrieval. Similarity is not a verdict."""

import json
import math
import sys
import unicodedata
from collections import Counter, defaultdict
from pathlib import Path

from baseline import require
from forms import digest


def features(text):
    text = "".join(
        c for c in unicodedata.normalize("NFKC", text).casefold() if c.isalnum()
    )
    return {text[i : i + n] for n in (1, 2, 3) for i in range(len(text) - n + 1)}


def discover(packet, limit=5):
    require(
        packet["batch"] == digest({k: v for k, v in packet.items() if k != "batch"}),
        "材料已变化",
    )
    require(type(limit) is int and limit > 0, "候选数应为正整数")
    items = packet["items"]
    files = {i: {p[0] for p in row["locations"]} for i, row in items.items()}
    terms = {i: sorted(features(row["text"])) for i, row in items.items()}
    index = defaultdict(list)
    for i, words in terms.items():
        for word in words:
            index[word].append(i)
    weights = {
        t: math.log((1 + len(items)) / (1 + len(ids))) ** 2 for t, ids in index.items()
    }
    norm = {i: math.sqrt(sum(weights[t] for t in words)) for i, words in terms.items()}
    candidates = {}
    for i, words in terms.items():
        scores = Counter()
        for t in words:
            if weights[t]:
                for j in index[t]:
                    if j != i and len(files[i] | files[j]) > 1:
                        scores[j] += weights[t]
        ranked = sorted(
            ((v / (norm[i] * norm[j]), j) for j, v in scores.items()),
            key=lambda p: (-p[0], p[1]),
        )
        candidates[i] = [{"id": j, "score": round(v, 6)} for v, j in ranked[:limit]]
    return {"batch": packet["batch"], "limit": limit, "candidates": candidates}


def pairs(packet, groups):
    """Expand independently proposed topic clusters, including off-list evidence."""
    require(groups["batch"] == packet["batch"], "材料已变化")
    shortlist = discover(packet)["candidates"]
    items = packet["items"]
    edges = {}
    for group in groups["topics"]:
        ids = group["ids"]
        require(
            group["topic"].strip()
            and len(ids) >= 2
            and len(ids) == len(set(ids))
            and set(ids) <= items.keys(),
            "无效主题或段号",
        )
        for pos, i in enumerate(ids):
            for j in ids[pos + 1 :]:
                a, b = sorted((i, j))
                places = next(
                    (
                        [x, y]
                        for x in items[a]["locations"]
                        for y in items[b]["locations"]
                        if x[0] != y[0]
                    ),
                    None,
                )
                if places:
                    edges.setdefault(
                        (a, b), {"ids": [a, b], "locations": places, "topics": []}
                    )["topics"].append(group["topic"])
    singles = set(groups.get("singletons", []))
    require(
        singles <= items.keys()
        and not singles.intersection(i for g in groups["topics"] for i in g["ids"]),
        "孤立段落与分组不一致",
    )
    ranked = {
        tuple(sorted((i, row["id"]))) for i, rows in shortlist.items() for row in rows
    }
    pending = {edge for edge in ranked if singles.intersection(edge)}
    return {
        "batch": packet["batch"],
        "pairs": list(edges.values()),
        "review_singletons": sorted(pending),
        "review_queue": sorted(ranked | edges.keys()),
        "outside_shortlist": sorted(edges.keys() - ranked),
    }


if __name__ == "__main__":
    packet = json.loads(Path(sys.argv[1]).read_text("utf8"))
    data = (
        pairs(packet, json.loads(Path(sys.argv[3]).read_text("utf8")))
        if len(sys.argv) > 3
        else discover(packet)
    )
    with Path(sys.argv[2]).open("x", encoding="utf8") as out:
        json.dump(data, out, ensure_ascii=False, indent=2)
