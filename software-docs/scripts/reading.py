"""Evidence-bound open reading for the Skill's host model. No text classifiers."""

import argparse
import json
from hashlib import sha256
from io import BytesIO
from pathlib import Path
from zipfile import ZipFile

from baseline import local, nonempty, require
from docx import Document
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph
from forms import digest
from objects import query


def passages(stream):
    doc = Document(stream)
    from drawings import primary

    primary(doc._element.body)
    section = "前置页"
    styles = {s.style_id: s.name.lower() for s in doc.styles if s.name}
    for i, node in enumerate(doc._element.body, 1):
        require(
            not query(node, ".//w:ins|.//w:del|.//w:moveFrom|.//w:moveTo"), "修订待核"
        )
        if node.tag == qn("w:p"):
            p = Paragraph(node, doc)
            style = styles.get(node.style, "")
            if style.startswith("heading"):
                section = p.text
            # A generated TOC repeats titles. Its page numbers are audited separately.
            if style.startswith("toc ") and query(node, ".//w:hyperlink|.//w:fldChar"):
                continue
        rows = query(node, "./w:tr") or [node]
        for j, row in enumerate(rows, 1):
            cells = query(row, "./w:tc") or [row]
            text = " | ".join(
                " / ".join(
                    "".join(
                        t.text or ""
                        for t in query(p, ".//w:t|.//m:t")
                        if next(t.iterancestors(qn("w:p")), None) is p
                    )
                    for p in cell.iter(qn("w:p"))
                )
                for cell in cells
            )
            if text.strip():
                yield section, i, j, text


def collect(source, reference=None, *, documents=None):
    """Extract all main-story paragraphs/rows, retaining every occurrence."""
    refs = {}
    rows = {}
    files = {}

    def add(name, data):
        require(name not in files, "重复文档名")
        files[name] = sha256(data).hexdigest()
        for section, block, row, text in passages(BytesIO(data)):
            rows.setdefault(text, []).append([name, section, block, row])

    if documents is not None:
        for name in sorted(documents):
            add(name, local(source, name).read_bytes())
    elif source.is_dir():
        for path in sorted(source.glob("*.docx")):
            if not path.name.startswith("~$"):
                add(path.name, path.read_bytes())
    else:
        with ZipFile(source) as z:
            for name in sorted(z.namelist()):
                if name.startswith("Word/") and name.endswith(".docx"):
                    add(name, z.read(name))
            if not reference:
                reference_data = z.read("验证/contract.md")
    require(len(files) >= 2 and rows, "需要至少两份有正文的文档")
    if reference:
        reference_data = reference.read_bytes()
    else:
        require(not source.is_dir(), "请指定已确认的文本依据")
    for line, value in enumerate(reference_data.decode("utf-8-sig").splitlines(), 1):
        if value.strip():
            refs[f"S{line}"] = value
    require(refs, "缺少独立依据")
    items = {
        str(i): {"text": t, "locations": loc}
        for i, (t, loc) in enumerate(rows.items(), 1)
    }
    packet = {
        "files": files,
        "source": sha256(reference_data).hexdigest(),
        "references": refs,
        "items": items,
    }
    return {"batch": digest(packet), **packet}


def evaluate(packet, review):
    require(
        review["batch"]
        == packet["batch"]
        == digest({k: v for k, v in packet.items() if k != "batch"}),
        "材料变化，原结论过期",
    )
    items = packet["items"]
    refs = packet["references"]
    dispositions = {}
    pending = []
    conflicts = []
    compared = []
    singles = []
    used_sources = set()
    covered = set()
    topics = set()
    referenced = set()

    def cite(keys):
        require(
            isinstance(keys, list) and keys and len(set(keys)) == len(keys),
            "证据缺失或重复",
        )
        citations = []
        for key in keys:
            if key in refs:
                used_sources.add(key)
                citations.append({"id": key, "text": refs[key]})
            else:
                require(key in items, "引文不存在 " + str(key))
                citations.append({"id": key, **items[key]})
        return citations

    for entry in review["facts"]:
        topic = entry["topic"]
        pair = (topic, entry["scope"])
        require(
            nonempty(topic) and pair not in topics and nonempty(entry["scope"]),
            "断言重复或缺少适用范围",
        )
        topics.add(pair)
        claims = []
        docs = set()
        seen = set()
        values = set()
        for claim in entry["claims"]:
            value = claim["value"]
            require(nonempty(value) and value not in values, "同义结论须合并，不能重复")
            values.add(value)
            evidence = cite(claim["ids"])
            require(
                not seen.intersection(claim["ids"]),
                "同一引文支持了相反断言，需拆分或待核",
            )
            seen.update(claim["ids"])
            for row in evidence:
                for name, *_ in row.get("locations", []):
                    docs.add(name)
            claims.append({"value": value, "evidence": evidence})
        require(docs, "缺少文档引文")
        covered.update(seen.intersection(items))
        referenced.update(seen.intersection(refs))
        group = {
            "topic": topic,
            "scope": entry["scope"],
            "claims": claims,
            "documents": sorted(docs),
        }
        if len(values) > 1:
            conflicts.append(group)
        elif len(docs) > 1 or seen.intersection(refs):
            compared.append(group)
        else:
            singles.append(group)

    for entry in review["dispositions"]:
        state = entry["state"]
        require(
            state in ("非断言", "单册说明", "待核", "依据说明")
            and nonempty(entry["reason"]),
            "缺少处置依据",
        )
        for quote in cite(entry["ids"]):
            key = quote["id"]
            require((key in refs) == (state == "依据说明"), "来源与正文混用")
            require(
                key not in dispositions and (key not in covered or state == "待核"),
                "重复或矛盾的处置",
            )
            require(key not in referenced, "已引用依据不可再排除")
            dispositions[key] = state
            if state == "待核":
                pending.append({"reason": entry["reason"], **quote})
    missing = sorted(items.keys() - covered - dispositions.keys(), key=int)
    unseen = sorted(refs.keys() - used_sources)
    linked = {
        name
        for group in compared + conflicts
        if len(group["documents"]) > 1
        for name in group["documents"]
    }
    isolated = sorted(packet["files"].keys() - linked)
    status = (
        "冲突"
        if conflicts
        else "待核"
        if pending or missing or unseen or isolated or not referenced
        else "已核对"
    )
    return {
        "batch": packet["batch"],
        "status": status,
        "documents": len(packet["files"]),
        "passages": len(items),
        "occurrences": sum(len(x["locations"]) for x in items.values()),
        "compared": compared,
        "conflicts": conflicts,
        "pending": pending,
        "single": singles,
        "unread": missing,
        "unchecked_sources": unseen,
        "linked_sources": sorted(referenced),
        "unlinked_documents": isolated,
        "dispositions": review["dispositions"],
    }


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input", type=Path)
    parser.add_argument("output", type=Path)
    parser.add_argument("--reference", type=Path)
    parser.add_argument("--review", type=Path)
    args = parser.parse_args()
    data = collect(args.input, args.reference)
    if args.review:
        data = evaluate(data, json.loads(args.review.read_text("utf-8-sig")))
    with args.output.open("x", encoding="utf8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    if args.review:
        raise SystemExit({"已核对": 0, "冲突": 1, "待核": 2}[data["status"]])
