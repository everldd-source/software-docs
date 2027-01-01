"""Recover native body objects without bookmarks, captions or content controls."""

import itertools
from collections import Counter
from copy import deepcopy
from pathlib import Path

from baseline import require, sha
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from objects import (
    checked,
    describe,
    fingerprint,
    query,
    roundtrip,
    styles,
    transplant,
)
from word import save


def rich(node):
    return bool(
        query(
            node,
            ".//w:gridSpan|.//w:vMerge|.//w:tbl|.//w:drawing|.//m:oMath|.//w:object|.//w:pict",
        )
    )


def wrapper(nodes):
    body = OxmlElement("w:body")
    for node in nodes:
        body.append(deepcopy(node))
    return body


def snapshot(doc):
    """Post-Word comparison independent of volatile relationship and run IDs."""
    from drawings import primary

    return [
        describe(doc, primary(wrapper([node])))
        for node in doc._element.body
        if rich(node)
    ]


def anchors(body):
    result = {}
    for i, node in enumerate(body):
        if (
            node.tag == qn("w:p")
            and not rich(node)
            and not query(node, ".//w:fldChar|.//w:hyperlink")
        ):
            text = "".join(query(node, ".//w:t/text()")).strip()
            if text:
                result[i] = text
    return result


def locate(body, labels, shared):
    # An interval must be bounded on both sides. Never infer identity by ordinal.
    groups = {}
    for i, node in enumerate(body):
        if not rich(node):
            continue
        require(node.tag in (qn("w:tbl"), qn("w:p")), "嵌套控件或非正文对象待核")
        left = next(
            (labels[k] for k in range(i - 1, -1, -1) if labels.get(k) in shared), None
        )
        right = next(
            (labels[k] for k in range(i + 1, len(body)) if labels.get(k) in shared),
            None,
        )
        require(left and right, f"第{i + 1}块缺唯一上下文，保留原件")
        group = groups.setdefault((left, right), [])
        group.append(i)
    return groups


def shape(node):
    if node.tag == qn("w:tbl"):
        return ("table", len(query(node, "./w:tblGrid/w:gridCol")))
    return (
        "paragraph",
        bool(query(node, ".//w:drawing")),
        bool(query(node, ".//m:oMath")),
        bool(query(node, ".//w:txbxContent")),
    )


def proposal(old, human, fresh, *, issued=None):
    """Bind evidence and an optional one-to-one selection to immutable inputs."""
    paths = [Path(old), Path(human), Path(fresh)]
    if issued is not None:
        paths.append(Path(issued))
    inputs = [sha(p) for p in paths]
    candidates = []
    for path in paths:
        doc = checked(path, reviewed=True)
        from drawings import primary

        primary(doc._element.body)
        body = list(doc._element.body)
        labels = anchors(body)
        rows = []
        for i, node in enumerate(body):
            if rich(node):
                block = wrapper([node])
                rows.append(
                    {
                        "block": i + 1,
                        "before": next(
                            (labels[j] for j in range(i - 1, -1, -1) if j in labels), ""
                        ),
                        "after": next(
                            (labels[j] for j in range(i + 1, len(body)) if j in labels),
                            "",
                        ),
                        "fingerprint": fingerprint(doc, block),
                        "content": describe(doc, block),
                    }
                )
        candidates.append(
            {
                "subject": doc.core_properties.subject,
                "title": doc.core_properties.title,
                "rows": rows,
            }
        )
    require(inputs == [sha(p) for p in paths], "取证期间稿件变化")
    result = {
        "inputs": inputs,
        "candidates": candidates,
        "approved": False,
        "pairs": [],
    }
    if issued is not None:
        result.update(reason="", resolutions=[])
    return result


def split_repeated(bodies, groups, pairs):
    """Resolve repeated types by unchanged distinct labels or reviewed block triples."""
    changes = {}
    used = []
    counts = [
        Counter(shape(body[i]) for indexes in group.values() for i in indexes)
        for body, group in zip(bodies, groups, strict=True)
    ]
    for key in set().union(*groups):
        indexes = [group.get(key, []) for group in groups]
        seqs = [
            [body[i] for i in seq] for body, seq in zip(bodies, indexes, strict=True)
        ]
        # Repeated captions often leave ordinary paragraphs between floating objects.
        separators = []
        for body, idx in zip(bodies, indexes, strict=True):
            gaps = []
            for left, right in itertools.pairwise(idx):
                gap = body[left + 1 : right]
                require(
                    all(
                        p.tag == qn("w:p")
                        and not query(p, ".//w:fldChar|.//w:hyperlink|.//w:sectPr")
                        for p in gap
                    ),
                    "重复对象间隔结构待核",
                )
                gaps.append(["".join(query(p, ".//w:t/text()")) for p in gap])
            separators.append(gaps)
        spaced = any(any(v) for v in separators)
        if spaced:
            require(all(v == separators[0] for v in separators), "重复对象间隔不一致")
        shapes = [list(map(shape, seq)) for seq in seqs]
        if not spaced and all(len(set(row)) == len(row) for row in shapes):
            if shapes[0]:
                require(all(v == shapes[0] for v in shapes), "对象结构、顺序或数量变化")
            if len(shapes[0]) > 1:
                # Never split a compound interval by ordinal alone. A matching
                # type elsewhere could be a displaced copy from that interval.
                require(
                    all(count[kind] == 1 for count in counts for kind in shapes[0]),
                    "跨区间对象身份不唯一，保留原稿核对",
                )
                changes[key] = list(zip(*indexes, strict=True))
            continue
        require(len(set(map(len, indexes))) == 1, "重复对象数量不符，需核实增删")
        old = indexes[0]
        rows = [row for row in pairs if row[0] - 1 in old]
        if rows:
            require(
                all(
                    sorted(row[j] - 1 for row in rows) == sorted(idx)
                    for j, idx in enumerate(indexes)
                ),
                "人工选位必须覆盖整个区间且一一对应",
            )
            triples = [[v - 1 for v in row] for row in rows]
            used.extend(rows)
        else:
            identities = [
                [(shape(v), "".join(query(v, ".//w:t/text()")).strip()) for v in seq]
                for seq in seqs
            ]
            require(
                all(v == identities[0] for v in identities)
                and len(set(identities[0])) == len(old)
                and all(text for _, text in identities[0]),
                "同类对象定位歧义，请核对各稿并指定对应块",
            )
            triples = list(zip(*indexes, strict=True))
        for positions in triples:
            require(
                len({shape(body[i]) for body, i in zip(bodies, positions, strict=True)})
                == 1,
                "选位对象类型不一致",
            )
            changes.setdefault(key, []).append(tuple(positions))
    require(len(used) == len(pairs), "存在未使用的选位")
    return changes


def partition(group, changes, side, *, saved=False):
    for key, triples in changes.items():
        indices = group.pop(key, None)
        expected = sorted(row[side] for row in triples)
        require(indices and len(indices) == len(expected), "选位回读对象数量不一致")
        offset = indices[0] - expected[0] if saved else 0
        require(indices == [v + offset for v in expected], "选位回读位置不一致")
        for j, row in enumerate(triples):
            group[(*key, j)] = [row[side] + offset]


def reconcile(old, human, fresh, out, *, decision=None, issued=None):
    require(not Path(out).exists(), "目标存在")
    paths = [old, human, fresh]
    if issued is not None:
        paths.append(issued)
        require(isinstance(decision, dict), "四稿须核对交付历史并批准")
    inputs = [sha(Path(p)) for p in paths]
    pairs = []
    choices = {}
    if decision is not None:
        expected = proposal(old, human, fresh, issued=issued)
        require(decision.get("approved") is True, "核对记录未经批准")
        pairs = decision.get("pairs")
        require(
            isinstance(pairs, list)
            and all(
                isinstance(row, list)
                and len(row) == len(paths)
                and all(type(v) is int and v > 0 for v in row)
                for row in pairs
            ),
            "选位格式无效",
        )
        if issued is not None:
            reason = decision.get("reason")
            resolutions = decision.get("resolutions")
            require(
                isinstance(reason, str)
                and reason.strip()
                and isinstance(resolutions, list),
                "须说明选位依据及核对历史",
            )
            for item in resolutions:
                require(
                    isinstance(item, dict)
                    and set(item) == {"blocks", "keep", "reason"}
                    and isinstance(item["blocks"], list)
                    and len(item["blocks"]) == 4
                    and all(type(v) is int and v > 0 for v in item["blocks"])
                    and item["keep"] in ("human", "fresh")
                    and isinstance(item["reason"], str)
                    and item["reason"].strip(),
                    "冲突裁定须包含四稿块号、保留方及理由",
                )
                loc = tuple(item["blocks"])
                require(loc not in choices, "重复裁定")
                choices[loc] = item
            expected.update(reason=reason, resolutions=resolutions)
        require(
            decision == dict(expected, approved=True, pairs=pairs), "原稿或核对证据变化"
        )
    docs = [checked(p, reviewed=decision is not None) for p in paths]
    from drawings import primary

    for doc in docs:
        primary(doc._element.body)
    a, b, c = docs[:3]
    require(
        len(
            {
                (
                    d.core_properties.subject,
                    d.core_properties.title,
                    d.core_properties.category,
                )
                for d in docs
            }
        )
        == 1,
        "文档身份不一致",
    )
    bodies = [list(d._element.body) for d in docs]
    labels = [anchors(body) for body in bodies]
    unique = [{t for t, n in Counter(row.values()).items() if n == 1} for row in labels]
    shared = set.intersection(*unique)
    groups = [
        locate(body, row, shared) for body, row in zip(bodies, labels, strict=True)
    ]
    splits = split_repeated(bodies, groups, pairs)
    for side, group in enumerate(groups):
        partition(group, splits, side)
    original, edited, generated = groups[:3]
    if issued is not None:
        require(
            all(g.keys() == original.keys() for g in groups),
            "四稿对象区间增删或移位，保留原件",
        )
    require(original or edited or generated, "没有可核对的无标记对象")
    require(
        original.keys() <= edited.keys() and original.keys() <= generated.keys(),
        "对象移位、删除或上下文冲突，保留原件",
    )
    changes = []
    moved_keys = set()
    for key in dict.fromkeys([*original, *edited, *generated]):
        blocks = [
            [body[i] for i in group.get(key, ())]
            for body, group in zip(bodies, groups, strict=True)
        ]
        before, manual, new = blocks[:3]
        for seq in blocks:
            require(
                len(set(map(shape, seq))) == len(seq),
                "同一区间有同类对象，无法唯一匹配",
            )
        content = [wrapper(seq) for seq in blocks]
        x, y, _ = content[:3]
        first, left, right, *history = [
            fingerprint(d, n) for d, n in zip(docs, content, strict=True)
        ]
        if not manual:
            # A generated addition must not be a displaced copy of a user edit.
            require(
                not (edited.keys() - original.keys()),
                "双方新增位置不同，需排除移动",
            )
            continue
        if before:
            gaps = []
            for row, group in zip(labels, groups, strict=True):
                pos = {text: i for i, text in row.items() if text in shared}
                gaps.append((group[key][0] - pos[key[0]], pos[key[1]] - group[key][-1]))
            if len(key) == 2:
                require(len(set(gaps)) == 1, "对象在上下文内移位，需复核")
            elif not any(row[0] - 1 == original[key][0] for row in pairs):
                require(len(set(gaps)) == 1, "重复对象移位，需复核")
            require(
                [shape(v) for v in before] == [shape(v) for v in manual][: len(before)],
                "对象结构或顺序变化",
            )
            if (
                first == left
                and styles(a, x) == styles(b, y)
                and (
                    not history
                    or (
                        history[0] == left
                        and styles(docs[3], content[3]) == styles(b, y)
                    )
                )
            ):
                continue
            if first != right and left != right:
                loc = tuple(group[key][0] + 1 for group in groups)
                require(loc in choices, f"同一对象双方修改或人工回退 {loc}，保留原件")
                if choices.pop(loc)["keep"] == "fresh":
                    continue
        else:
            # Only insert into an empty gap in both old and new documents.
            for row, group in zip(labels, groups, strict=True):
                pos = {text: i for i, text in row.items() if text in shared}
                require(
                    pos[key[1]] - pos[key[0]] == len(group.get(key, ())) + 1,
                    "新增对象前后文不连续",
                )
            require(not new or left == right, "同一位置双方新增")
        require(styles(b, y) == styles(c, y), "人工样式与新稿冲突")
        if left == right:
            continue
        parent = c._element.body
        following = (
            new[0]
            if new
            else bodies[2][next(i for i, t in labels[2].items() if t == key[1])]
        )
        moved = transplant(b, c, y)
        for node in list(moved):
            following.addprevious(node)
        for node in new:
            parent.remove(node)
        moved_keys.add(key)
        changes.append(
            {"before": key[0], "after": key[1], "count": len(manual), "digest": left}
        )
    require(not choices, "存在与实际冲突不符的裁定")
    result = roundtrip(c)
    saved = list(result._element.body)
    matched = locate(saved, anchors(saved), shared)
    partition(matched, splits, 2, saved=True)
    require(matched.keys() == edited.keys() | generated.keys(), "回读对象区间变化")
    for key, indices in matched.items():
        source = (
            1 if key in edited and (key not in generated or key in moved_keys) else 2
        )
        expected = wrapper([bodies[source][i] for i in groups[source][key]])
        actual = wrapper([saved[i] for i in indices])
        require(
            fingerprint(result, actual) == fingerprint(docs[source], expected),
            "回读对象或媒体与输入不同",
        )
    objects = snapshot(result)
    require(inputs == [sha(Path(p)) for p in paths], "核对期间稿件变化")
    if decision is not None:
        require(decision["inputs"] == inputs, "取证期间稿件变化")
    save(result, out)
    report = {"changes": changes, "objects": objects}
    if issued is not None:
        report["resolutions"] = decision["resolutions"]
    return report
