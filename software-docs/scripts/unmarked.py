"""Recover native body objects without bookmarks, captions or content controls."""

from collections import Counter
from copy import deepcopy
from pathlib import Path

from baseline import require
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
    return [describe(doc, wrapper([node])) for node in doc._element.body if rich(node)]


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
        require(not group or group[-1] + 1 == i, "上下文重复或多对象位置不明确")
        group.append(i)
    return groups


def shape(node):
    if node.tag == qn("w:tbl"):
        return ("table", len(query(node, "./w:tblGrid/w:gridCol")))
    return (
        "paragraph",
        bool(query(node, ".//w:drawing")),
        bool(query(node, ".//m:oMath")),
    )


def reconcile(old, human, fresh, out):
    require(not Path(out).exists(), "目标存在")
    docs = [checked(p) for p in (old, human, fresh)]
    a, b, c = docs
    require(
        len({(d.core_properties.subject, d.core_properties.title) for d in docs}) == 1,
        "文档身份不一致",
    )
    bodies = [list(d._element.body) for d in docs]
    labels = [anchors(body) for body in bodies]
    unique = [{t for t, n in Counter(row.values()).items() if n == 1} for row in labels]
    shared = set.intersection(*unique)
    groups = [
        locate(body, row, shared) for body, row in zip(bodies, labels, strict=True)
    ]
    original, edited, generated = groups
    require(original or edited or generated, "没有可核对的无标记对象")
    require(
        original.keys() <= edited.keys() and original.keys() <= generated.keys(),
        "对象移位、删除或上下文冲突，保留原件",
    )
    changes = []
    for key in dict.fromkeys([*original, *edited, *generated]):
        blocks = [
            [body[i] for i in group.get(key, ())]
            for body, group in zip(bodies, groups, strict=True)
        ]
        before, manual, new = blocks
        for seq in blocks:
            require(
                len(set(map(shape, seq))) == len(seq),
                "同一区间有同类对象，无法唯一匹配",
            )
        content = [wrapper(seq) for seq in blocks]
        x, y, _ = content
        first, left, right = [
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
            require(len(set(gaps)) == 1, "对象在上下文内移位，需复核")
            require(
                [shape(v) for v in before] == [shape(v) for v in manual][: len(before)],
                "对象结构或顺序变化",
            )
            if first == left and styles(a, x) == styles(b, y):
                continue
            require(first == right or left == right, "同一对象双方修改，保留原件")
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
        changes.append(
            {"before": key[0], "after": key[1], "count": len(manual), "digest": left}
        )
    result = roundtrip(c)
    saved = list(result._element.body)
    matched = locate(saved, anchors(saved), shared)
    require(matched.keys() == edited.keys() | generated.keys(), "回读对象区间变化")
    for key, indices in matched.items():
        source = (
            1
            if key in edited
            and (
                key not in generated
                or any((change["before"], change["after"]) == key for change in changes)
            )
            else 2
        )
        expected = wrapper([bodies[source][i] for i in groups[source][key]])
        actual = wrapper([saved[i] for i in indices])
        require(
            fingerprint(result, actual) == fingerprint(docs[source], expected),
            "回读对象或媒体与输入不同",
        )
    save(result, out)
    return {"changes": changes, "objects": snapshot(result)}
