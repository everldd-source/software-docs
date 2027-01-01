"""Create an independent, reviewable evidence snapshot without running project code."""

import re
from hashlib import sha256

from baseline import local, require
from forms import digest, export_form, library, write
from sources import changed, inventory

GAPS = {
    "failed": "解析失败，请核对语法及编码",
    "unsupported": "未支持该格式，请提供文本依据或人工审查",
    "partial": "部分解析，请核对未识别项及重名符号",
}


def unresolved(db):
    return [
        key
        for key, row in db["facts"].items()
        if row.get("conflict")
        or row["status"] not in ("已确认", "不适用")
        or (
            row["status"] == "已确认"
            and not (row["value"].strip() and row["source"].strip())
        )
    ]


def analyze(root, selection):
    names = selection.get("files")
    require(isinstance(names, dict), "files 须显式提供文件与符号映射")
    docs = selection.get("extracts", {})
    require(isinstance(docs, dict), "extracts 须为摘录映射")
    if not names:
        require(
            docs and all(isinstance(v, dict) and "kind" in v for v in docs.values()),
            "仅按行取证须逐条指定摘录及其 kind，不能推断需求",
        )
    paths = list(dict.fromkeys([*names, *(s["file"] for s in docs.values())]))
    records = inventory(root, paths)
    rows = {}

    def add(key, kind, title, text, source, origin, problem=False):
        require(
            re.fullmatch(r"[a-zA-Z0-9_-]{1,36}", key) and key not in rows,
            "事实编号重复或无效 " + key,
        )
        rows[key] = {
            "group": {
                "implementation": "源码证据",
                "requirement": "资料摘录",
                "context": "需要补充",
            }[kind],
            "name": title,
            "kind": kind,
            "scope": selection["client"],
            "value": text,
            "source": source,
            "status": "需核实" if problem else "待确认",
            "core": True,
            "changed": True,
            "origin": origin,
        }
        if problem:
            rows[key]["conflict"] = True

    for name, wanted in names.items():
        info = records[name]
        symbols = info["symbols"]
        require(
            wanted is None
            or isinstance(wanted, list)
            and all(isinstance(x, str) for x in wanted),
            "符号列表无效 " + name,
        )

        def source(
            key, title, value, start=None, problem=False, *, name=name, info=info
        ):
            uid = "SRC-" + digest([name, key])[:24]
            add(
                uid,
                "implementation",
                title,
                value,
                name + (f" 第{start[0]}–{start[1]}行" if start else ""),
                {"file": name, "symbol": key, "sha256": info["sha256"]},
                problem,
            )

        if info["partial"]:
            source(None, "解析覆盖缺口", GAPS[info["analysis"]], problem=True)
        elif not symbols:
            source(None, "未检出定义", "已解析，未发现可定位的类或函数。")
        for symbol in symbols if wanted is None else wanted:
            if symbol not in symbols:
                source(
                    symbol,
                    symbol,
                    "指定定义未找到，请检查版本、改名或删除。",
                    problem=True,
                )
                continue
            location = symbols[symbol]["lines"]
            source(symbol, symbol, "源码中存在定义 " + symbol + "。", location)
    for key, item in docs.items():
        name = item["file"]
        data = local(root, name).read_bytes()
        require(sha256(data).hexdigest() == records[name]["sha256"], "提取中来源已变化")
        lines = data.decode("utf-8-sig").splitlines()
        a, b = item["lines"]
        require(
            type(a) is int and type(b) is int and 1 <= a <= b <= len(lines),
            "资料行号越界 " + key,
        )
        quote = "\n".join(lines[a - 1 : b]).strip()
        require(
            quote and len(quote) <= 2000, "请指定非空且不超过2000字的资料片段 " + key
        )
        kind = item.get("kind", "requirement")
        require(
            kind in ("requirement", "implementation", "context"),
            "资料摘录类别无效 " + key,
        )
        add(
            key,
            kind,
            item["name"],
            quote,
            f"{name} 第{a}–{b}行",
            {"file": name, "lines": [a, b], "sha256": records[name]["sha256"]},
        )
        rows[key]["group"] = {
            "requirement": "资料摘录",
            "implementation": "实现摘录",
            "context": "背景资料",
        }[kind]
    questions = dict(selection.get("questions", {}))
    if not docs:
        questions.setdefault("NEED-SCOPE", "请补充适用的需求和验收依据")
    for key, title in questions.items():
        add(key, "context", title, "", "本批 Word 补充确认", {"question": title})
    return records, rows


def prepare(root, selection, out, previous=None):
    require(
        not out.exists() and not out.resolve().is_relative_to(root.resolve()),
        "请在目标源码目录外选择新目录",
    )
    db = {k: selection[k] for k in ("project", "client", "version")}
    require(
        all(isinstance(v, str) and v.strip() for v in db.values()),
        "缺少项目、客户或版本",
    )
    old = library(previous) if previous else None
    if old:
        require(
            all(db[k] == old[k] for k in ("project", "client")) and "intake" in old,
            "上版归属不符或缺少取证记录",
        )
    records, rows = analyze(root, selection)
    delta = []
    if old:
        delta = changed(old["intake"]["files"], records, selection.get("code", []))
        for key, prior in old["facts"].items():
            current = rows.get(key)
            kept = dict(prior)
            if not current:
                if "origin" in prior:
                    kept.update(
                        conflict=True,
                        status="需核实",
                        changed=True,
                        proposed={"reason": "本版未选取或已移除，请核实后决定"},
                    )
            elif (
                (
                    selection["files"]
                    or "file" not in current["origin"]
                    or db["version"] == old["version"]
                )
                and prior.get("origin") == current["origin"]
                and prior["name"] == current["name"]
                and prior["scope"] == current["scope"]
                and prior.get("kind") == current["kind"]
                and not prior.get("conflict")
                and not current.get("conflict")
            ):
                kept["changed"] = prior["status"] not in ("已确认", "不适用")
            else:
                kept.update(
                    status="需核实", conflict=True, changed=True, proposed=current
                )
            rows[key] = kept
    db.update(
        facts=rows,
        intake={
            "files": records,
            "selection": digest(selection),
            "previous": digest(old) if old else None,
            "changes": delta,
        },
    )
    path = out / "facts.yaml"
    write(path, db)
    receipt = export_form(path, out / "项目信息确认表.docx", "增量" if old else "详细")
    return {
        **receipt,
        "snapshot": digest(db["intake"]),
        "pending": unresolved(db),
        "changes": delta,
    }
