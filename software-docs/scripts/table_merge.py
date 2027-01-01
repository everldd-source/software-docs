"""Reviewed, four-snapshot updates for simple Word grids with business keys."""

import re
from hashlib import sha256


def check(ok, message):
    if not ok:
        raise ValueError(message)


def validate_keys(keys, chapters):
    check(
        isinstance(keys, dict) and keys and keys.keys() <= chapters.keys(),
        "核对指定表格的章节编号",
    )
    for names in keys.values():
        check(
            isinstance(names, list)
            and names
            and all(isinstance(v, str) and v.strip() == v and v for v in names)
            and len(names) == len(set(names)),
            "业务键列必须非空且不重复",
        )


def index(grid, names):
    check(len(grid) >= 2, "缺少表头或数据行")
    head = grid[0]
    check(
        len(head) >= 2
        and all(head)
        and len(set(head)) == len(head)
        and set(names) <= set(head),
        "表头重复、缺列或业务键变化",
    )
    rows = {}
    for i, row in enumerate(grid):
        check(
            len(row) == len(head)
            and all(
                v == v.strip()
                and not re.search(r"[|\r\n\t\v\f\x85\u2028\u2029]|<!--|\[\[|\{\{", v)
                for v in row
            )
            and not re.fullmatch(r"[| :\-]+", "|".join(row)),
            f"第{i + 1}行含缺格或不可回写字符",
        )
        if i:
            cells = dict(zip(head, row, strict=True))
            key = tuple(cells[n] for n in names)
            check(all(key) and key not in rows, f"业务键为空或重复 {key}")
            rows[key] = cells
    return rows


def parse(text, names):
    lines = text.splitlines()
    pos = [i for i, s in enumerate(lines) if s.startswith("|")]
    check(
        pos
        and pos == list(range(pos[0], pos[-1] + 1))
        and all(lines[i].endswith("|") for i in pos),
        "章节须有且仅有一张连续平表",
    )
    grid = [[v.strip() for v in lines[i][1:-1].split("|")] for i in pos]
    if len(grid) > 1 and re.fullmatch(r"[| :\-]+", lines[pos[1]]):
        grid.pop(1)
    rows = index(grid, names)
    return (lines[: pos[0]], lines[pos[-1] + 1 :]), grid, rows


def render(frame, grid):
    return "\n".join(
        [*frame[0], *("|" + "|".join(row) + "|" for row in grid), *frame[1]]
    )


def recover_grid(block, original, edited, names):
    frame, grid, _ = parse(block, names)
    outside = (
        [s for s in frame[0][1:] if s.strip()]
        + [grid]
        + [s for s in frame[1] if s.strip()]
    )
    i = outside.index(grid)
    check(
        original == outside
        and len(edited) == len(original)
        and edited[:i] == original[:i]
        and edited[i + 1 :] == original[i + 1 :]
        and isinstance(edited[i], list),
        "表格位置、表外内容或基线不符",
    )
    index(edited[i], names)
    return render(frame, edited[i])


def choose(old, issued, human, fresh, where):
    if human == fresh or fresh == old:
        return human
    if human == old == issued:
        return fresh
    raise ValueError(f"{where} 双方修改或人工回退，请对照四稿裁定")


def combine(texts, names):
    parsed = [parse(t, names) for t in texts]
    frames, grids, rows = zip(*parsed, strict=True)
    frame = choose(*frames, "表外文字")
    # Take an axis as a whole. Never invent an order for concurrent insertions.
    columns = choose(*(g[0] for g in grids), "列结构")
    keys = choose(*(list(r) for r in rows), "行结构")
    cells = [
        {(key, col): value for key, row in side.items() for col, value in row.items()}
        for side in rows
    ]
    result = {}
    for key, col in dict.fromkeys(k for side in cells for k in side):
        value = choose(*(side.get((key, col)) for side in cells), f"{key} / {col}")
        if value is not None:
            check(key in keys and col in columns, f"删除与新增交叉 {key} / {col}")
            result[key, col] = value
    grid = [columns]
    for key in keys:
        check(all((key, col) in result for col in columns), f"新增行列交叉缺值 {key}")
        grid.append([result[key, col] for col in columns])
    index(grid, names)
    return render(frame, grid)


def marker(keys):
    import json

    payload = json.dumps(keys, sort_keys=True).encode()
    return "<!-- table-review:" + sha256(payload).hexdigest() + " -->\n"


def recovered(text, keys):
    check(text.startswith(marker(keys)), "回收记录与业务键不符")
    return text[len(marker(keys)) :]


def review(texts, keys):
    from rules import blocks

    parts = [blocks(recovered(t, keys) if i == 2 else t) for i, t in enumerate(texts)]
    for part in parts:
        validate_keys(keys, part)
    comparisons = {}
    for chapter, names in keys.items():
        comparisons[chapter] = [parse(p[chapter], names)[1] for p in parts]
    return {
        "inputs": [sha256(t.encode()).hexdigest() for t in texts],
        "keys": keys,
        "tables": comparisons,
        "approved": False,
        "reason": "",
    }


def approved(texts, decision):
    reason = decision.get("reason")
    expected = review(texts, decision["keys"])
    check(
        decision.get("approved") is True
        and isinstance(reason, str)
        and reason.strip()
        and decision == dict(expected, approved=True, reason=reason),
        "须核对行列身份和四稿摘要，说明依据后批准",
    )
    return expected["keys"]
