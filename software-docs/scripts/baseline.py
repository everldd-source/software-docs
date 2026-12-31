"""Validate the separately approved allocation, implementation and execution records."""

import hashlib
import math
import operator
import re
from collections import defaultdict
from pathlib import Path

from forms import read

OPS = {
    "=": operator.eq,
    "<": operator.lt,
    "<=": operator.le,
    ">": operator.gt,
    ">=": operator.ge,
}
IDENTITY = ("project", "client", "version", "build", "suite")


def require(ok, message):
    if not ok:
        raise ValueError(message)


def local(root, name):
    require(
        isinstance(name, str)
        and bool(name.strip())
        and not Path(name).anchor
        and ":" not in name,
        "仅接受相对路径",
    )
    path = (root / name).resolve(strict=True)
    require(
        path.is_relative_to(root.resolve()) and path.is_file(),
        "资料不属于本工作区 " + name,
    )
    return path


def sha(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def nonempty(value):
    return isinstance(value, str) and bool(value.strip())


def registry(rows, kind):
    require(isinstance(rows, list), kind + " 应为列表")
    entries = {}
    for r in rows:
        uid = r["id"]
        require(
            nonempty(uid) and re.fullmatch(r"[\w.-]+", uid) and uid not in entries,
            f"{kind} 编号无效或重复 {uid}",
        )
        entries[uid] = r
    return entries


def links(r, key, targets, optional=False):
    refs = r.get(key, [])
    require(
        isinstance(refs, list)
        and (optional or refs)
        and len(set(refs)) == len(refs)
        and set(refs) <= targets.keys(),
        f"{r['id']} {key} 引用缺失、无效或重复",
    )
    return set(refs)


def graph(ledger, model, root):
    """Use the source list as the denominator, never the generated matrix."""
    require(ledger.get("confirmed") is True, "原始要求台账未确认")
    origins = registry(ledger["sources"], "来源")
    require(origins, "缺原始要求")
    allocated = set()
    for uid, row in origins.items():
        path = local(root, row["file"])
        require(sha(path) == row["sha256"], uid + " 来源已变化")
        require(
            nonempty(row.get("location")) and nonempty(row.get("text")),
            uid + " 缺原文定位",
        )
        if path.suffix.lower() in {".md", ".txt"}:
            lines = path.read_text("utf-8-sig").splitlines()
            line = row["line"]
            require(
                type(line) is int
                and 1 <= line <= len(lines)
                and row["text"] in lines[line - 1],
                uid + " 原文不符",
            )
        if row["status"] == "allocated":
            allocated.add(uid)
        else:
            require(
                row["status"] == "excluded" and nonempty(row.get("reason")),
                uid + " 处置待核",
            )
    req = registry(model["requirements"], "需求")
    require(req, "缺软件需求")
    design = registry(model["designs"], "设计")
    interfaces = registry(model.get("interfaces", []), "接口")
    cases = registry(model["cases"], "用例")
    require(
        len(set(origins) | set(req) | set(design) | set(interfaces) | set(cases))
        == sum(map(len, (origins, req, design, interfaces, cases))),
        "对象编号跨类型重复",
    )
    paths = {}
    inverse = defaultdict(list)
    for uid, r in req.items():
        src = links(r, "sources", origins, optional=nonempty(r.get("derivation")))
        require(src <= allocated, uid + " 引用已排除来源")
        require(
            all(nonempty(r.get(k)) for k in ("statement", "method", "criterion")),
            uid + " 缺陈述、方法或判据",
        )
        for s in src:
            inverse[s].append(uid)
        paths[uid] = {
            "sources": sorted(src),
            "interfaces": sorted(links(r, "interfaces", interfaces, True)),
            "designs": [],
            "cases": [],
        }
    missing = allocated - inverse.keys()
    require(not missing, "原始要求未覆盖 " + str(sorted(missing)))
    for uid in allocated:
        pinned = origins[uid].get("requirements")
        if pinned is not None:
            require(sorted(pinned) == sorted(inverse[uid]), uid + " 分配与独立台账不符")
    for uid, r in interfaces.items():
        require(
            nonempty(r.get("name"))
            and any(uid in x["interfaces"] for x in paths.values()),
            uid + " 接口未分配",
        )
    for uid, d in design.items():
        require(nonempty(d.get("name")), uid + " 设计无名称")
        for rid in links(d, "requirements", req):
            paths[rid]["designs"].append(uid)
            inverse[uid].append(rid)
    for cid, case in cases.items():
        units = links(case, "designs", design)
        targets = links(case, "requirements", req)
        require(
            all(targets.intersection(inverse[u]) for u in units), cid + " 指向无关设计"
        )
        for rid in targets:
            require(
                units.intersection(paths[rid]["designs"]),
                cid + " 未覆盖需求设计 " + rid,
            )
            paths[rid]["cases"].append(cid)
            inverse[cid].append(rid)
    for rid, p in paths.items():
        require(p["designs"] and p["cases"], rid + " 设计或验证用例缺失")
        for iface in p["interfaces"]:
            inverse[iface].append(rid)
    return {
        "forward": paths,
        "reverse": {k: sorted(v) for k, v in inverse.items()},
        "excluded": sorted(origins.keys() - allocated),
    }


def judge(rule, actual, unit):
    op = rule["op"]
    expected = rule["target"]
    require(
        op in OPS and nonempty(rule.get("unit")) and rule["unit"] == unit,
        "未知比较符或单位不一致",
    )
    if type(expected) in (int, float):
        require(
            type(actual) in (int, float)
            and all(map(math.isfinite, (expected, actual))),
            "实测值或阈值非有限数值",
        )
    else:
        require(
            op == "=" and isinstance(expected, str) and isinstance(actual, str),
            "文本仅支持精确比较",
        )
    return OPS[op](actual, expected)


def execution(model, log):
    require(
        all(nonempty(model.get(k)) and log.get(k) == model[k] for k in IDENTITY),
        "执行记录归属、构建或用例版本不符",
    )
    require(
        log.get("baseline") == model["baseline"] and model["baseline"], "执行基线不符"
    )
    require(
        nonempty(log.get("operator")) and nonempty(log.get("time")), "缺执行者或时间"
    )
    expected = {}
    for cid, case in registry(model["cases"], "用例").items():
        require(case["steps"], cid + " 缺少步骤")
        for step in case["steps"]:
            n = step["step"]
            require(
                type(n) is int
                and n > 0
                and (cid, n) not in expected
                and nonempty(step.get("input")),
                cid + " 步骤键无效、重复或输入为空",
            )
            expected[cid, n] = step
    require(expected, "没有可复核步骤")
    if "passed" in log:
        require(log["passed"] is True, "整轮结果未通过或状态不明")
    observed = {}
    for item in log["steps"]:
        key = (item["case"], item["step"])
        require(
            type(key[1]) is int and key in expected and key not in observed,
            f"错绑或重复步骤 {key}",
        )
        rule = expected[key]
        require(item["input"] == rule["input"], f"执行输入不符 {key}")
        ok = judge(rule, item["actual"], item["unit"])
        if "rc" in rule:
            ok = ok and type(item.get("rc")) is int and item["rc"] == rule["rc"]
        require(item["passed"] is ok and ok, f"实测未通过或判定矛盾 {key}")
        observed[key] = item
    require(
        expected.keys() == observed.keys(),
        f"缺实测步骤 {sorted(expected.keys() - observed.keys())}",
    )
    return {f"{c}/{n}": observed[c, n]["actual"] for c, n in expected}


def verify_inputs(root, manifest):
    """Recheck pinned input bytes both before and after reading the deliverables."""
    files = manifest["files"]
    require(files and all(k in files for k in ("ledger", "model", "log")), "缺基线文件")
    paths = {}
    for key, ref in files.items():
        path = local(root, ref["path"])
        require(sha(path) == ref["sha256"], "文件摘要不符 " + key)
        paths[key] = path
    ledger, model, log = (read(paths[k]) for k in ("ledger", "model", "log"))
    require(
        all(ledger.get(k) == model[k] == manifest[k] for k in IDENTITY[:3]),
        "来源与项目归属不符",
    )
    for name, value in model["baseline"].items():
        require(
            name in files and files[name]["sha256"] == value,
            "基线未绑定实际文件 " + name,
        )
    relations = graph(ledger, model, root)
    results = execution(model, log)
    return model, relations, results
