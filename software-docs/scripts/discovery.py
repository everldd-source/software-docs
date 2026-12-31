"""Unpaired cross-document retrieval. Similarity is not a verdict."""

import json
import math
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


MODEL_FILES = {
    "model_quantized.onnx": "15b717c382bcb518ba457b93ea6850ede7f4f1cd8937454aa06972366cd19bcc",
    "tokenizer.json": "48cea5d44424912a6fd1ea647bf4fe50b55ab8b1e5879c3275f80e339e8fae26",
}


def encode(texts, folder):
    """Run the pinned quantized Chinese encoder locally. Never load customer code."""
    from hashlib import sha256

    import numpy as np
    import onnxruntime as ort
    from tokenizers import Tokenizer

    contents = {}
    for name, expected in MODEL_FILES.items():
        data = (folder / name).read_bytes()
        require(sha256(data).hexdigest() == expected, "本地模型或分词器摘要不符")
        contents[name] = data
    tokenizer = Tokenizer.from_str(contents["tokenizer.json"].decode())
    tokenizer.enable_truncation(max_length=512)
    tokenizer.enable_padding(pad_id=0, pad_token="[PAD]")
    options = ort.SessionOptions()
    options.intra_op_num_threads = 2
    session = ort.InferenceSession(
        contents["model_quantized.onnx"],
        sess_options=options,
        providers=["CPUExecutionProvider"],
    )
    vectors = np.empty((len(texts), 512), dtype=np.float32)
    truncated = []
    order = sorted(range(len(texts)), key=lambda i: len(texts[i]))
    for start in range(0, len(order), 16):
        batch = order[start : start + 16]
        encoded = tokenizer.encode_batch([texts[i] for i in batch])
        truncated.extend(
            i for i, e in zip(batch, encoded, strict=True) if e.overflowing
        )
        inputs = {
            name: np.array([getattr(e, attr) for e in encoded], dtype=np.int64)
            for name, attr in (
                ("input_ids", "ids"),
                ("attention_mask", "attention_mask"),
                ("token_type_ids", "type_ids"),
            )
        }
        vectors[batch] = session.run(["last_hidden_state"], inputs)[0][:, 0, :]
    norm = np.linalg.norm(vectors, axis=1, keepdims=True)
    require(np.isfinite(norm).all() and (norm > 0).all(), "语义向量无效")
    return vectors / norm, truncated


def semantic(packet, folder, limit=5, *, previous=None):
    import numpy as np

    require(
        packet["batch"] == digest({k: v for k, v in packet.items() if k != "batch"}),
        "材料已变化",
    )
    require(type(limit) is int and limit > 0, "候选数应为正整数")
    rows = packet["items"]
    ids = list(rows)
    files = [{p[0] for p in rows[i]["locations"]} for i in ids]
    changed = set()
    if previous is not None:
        require(
            previous["batch"]
            == digest({k: v for k, v in previous.items() if k != "batch"})
            and previous["files"].keys() == packet["files"].keys(),
            "上版分段摘要或文件集不匹配",
        )
        known = {e["text"] for e in previous["items"].values()}
        changed = {i for i in ids if rows[i]["text"] not in known}
    vectors, truncated = encode([rows[i]["text"] for i in ids], folder)
    supplementary = {}
    candidates = {}
    for i, key in enumerate(ids):
        scores = vectors @ vectors[i]
        hits = []
        changed_hits = []
        for j in np.argsort(-scores, kind="stable"):
            if j != i and len(files[i] | files[j]) > 1:
                hit = {"id": ids[j], "score": round(float(scores[j]), 6)}
                if len(hits) < limit:
                    hits.append(hit)
                if key in changed and ids[j] in changed:
                    changed_hits.append(hit)
                if len(hits) == limit and (
                    key not in changed or len(changed_hits) == limit
                ):
                    break
        candidates[key] = hits
        if key in changed:
            supplementary[key] = [r for r in changed_hits if r not in hits]
    return {
        "batch": packet["batch"],
        "limit": limit,
        "model": MODEL_FILES,
        "previous": previous["batch"] if previous else None,
        "change_candidates": supplementary,
        "truncated": [ids[i] for i in truncated],
        "candidates": candidates,
    }


def pairs(packet, groups, vectors=None):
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
    additional = set()
    if vectors is not None:
        require(
            vectors["batch"] == packet["batch"]
            and vectors["model"] == MODEL_FILES
            and vectors["candidates"].keys() == items.keys(),
            "向量与批次不匹配",
        )
        additional = {
            tuple(sorted((i, r["id"])))
            for source in (vectors["candidates"], vectors.get("change_candidates", {}))
            for i, rows in source.items()
            for r in rows
        }
        require(
            all(i != j and j in items and i in items for i, j in additional),
            "向量段号无效",
        )
    supplements = additional - ranked
    ranked.update(additional)
    pending = {edge for edge in ranked if singles.intersection(edge)}
    return {
        "batch": packet["batch"],
        "pairs": list(edges.values()),
        "review_singletons": sorted(pending),
        "review_queue": sorted(ranked | edges.keys()),
        "semantic_only": sorted(supplements),
        "outside_shortlist": sorted(edges.keys() - ranked),
    }


if __name__ == "__main__":
    import argparse

    parser = argparse.ArgumentParser()
    parser.add_argument("packet", type=Path)
    parser.add_argument("output", type=Path)
    parser.add_argument("groups", nargs="?", type=Path)
    parser.add_argument("--model", type=Path)
    parser.add_argument("--previous", type=Path)
    args = parser.parse_args()
    if args.previous and not args.model:
        parser.error("--previous 需要 --model")
    packet = json.loads(args.packet.read_text("utf8"))
    vec = (
        semantic(
            packet,
            args.model,
            previous=json.loads(args.previous.read_text("utf8"))
            if args.previous
            else None,
        )
        if args.model
        else None
    )
    data = (
        pairs(packet, json.loads(args.groups.read_text("utf8")), vec)
        if args.groups
        else vec or discover(packet)
    )
    with args.output.open("x", encoding="utf8") as out:
        json.dump(data, out, ensure_ascii=False, indent=2)
