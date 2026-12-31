"""Freeze the source slice, simulated acquisition brief and measured responses separately."""

import argparse
import json
import shutil
import sys
from datetime import datetime
from pathlib import Path

from cases import CASES, record

sys.path.insert(0, str(Path(__file__).resolve().parents[2] / "software-docs/scripts"))
from baseline import require, sha
from forms import import_form, library, write
from intake import prepare, unresolved


def persist(path, obj):
    with path.open("x", encoding="utf8") as stream:
        json.dump(obj, stream, ensure_ascii=False, indent=2)


def printable(value):
    if isinstance(value, list):
        return "，".join(f"{a}→{b}" for a, b in value) or "无节点无边"
    return value if value.strip() else "三个半角空格"


def freeze(code, version, deps, folder, prior=None):
    spec = CASES[code]
    require(version in spec["versions"], "未登记发布版")
    root = deps / (spec["distribution"] + "-" + version)
    source = folder / "inputs"
    source.mkdir(parents=True)
    module = spec["module"]
    path = source / module
    path.parent.mkdir(parents=True)
    shutil.copyfile(root / module, path)
    require(sha(root / module) == sha(path), "取证副本不一致")
    ids = {"project": code, "client": spec["client"], "version": version}
    reqs = [
        f"R{i}　输入{printable(x)}时，应观察到{y}。"
        for i, (x, y) in enumerate(spec["cases"], 1)
    ]
    lines = [
        *reqs,
        f"选用 {spec['distribution']} {version} 进行离线接口评价，范围限{spec['title']}，不代表整个项目。",
        "本模拟委托采用 A 至 T 的目录。实际不设数据库或固件，保留剪裁理由。未签署，不推定正式鉴定。",
        "不设中心安装站、网络服务和持久业务库。仅处理公开例题，按本轮输入、输出与异常类别判定。",
    ]
    (source / "brief.txt").write_text("\n".join(lines) + "\n", encoding="utf8")
    selection = {
        **ids,
        "files": {module: spec["symbols"]},
        "extracts": {
            k: {"name": k, "file": "brief.txt", "lines": [i, i]}
            for i, k in enumerate(["R1", "R2", "R3", "SCOPE", "CUT", "ENV"], 1)
        },
        "questions": {"OWNER": "复核责任岗位（演练）"},
    }
    write(folder / "selection.yaml", selection)
    persist(
        folder / "receipt.json", prepare(source, selection, folder / "review", prior)
    )
    start = datetime.now().astimezone()
    observed = record(code, version, deps)
    require(
        observed["source"] == sha(path) == sha(root / module), "执行源码与输入不一致"
    )
    persist(
        folder / "log.json",
        {
            **ids,
            **observed,
            "start": start.isoformat(),
            "end": datetime.now().astimezone().isoformat(),
            "expected": spec["cases"],
            "runner": sha(Path(__file__).with_name("cases.py")),
        },
    )
    return library(folder / "review/facts.yaml")


def confirm(folder, returned):
    import json

    from forms import digest

    path = folder / "review/facts.yaml"
    current = library(path)
    review = import_form(path, returned)
    require(not (review["pending"] or review["notes"]), str(review))
    before = digest(current)
    result = import_form(path, returned, True)
    db = library(path)
    require(
        result["changes"] == review["changes"] and not unresolved(db), "仍有未决事实"
    )
    require(import_form(path, returned, True)["written"] == 0, "回放发生重复修改")
    require(db["facts"]["OWNER"]["value"] == "集成复核岗", "岗位未同步")
    persist(
        folder / "sync.json",
        {
            "before": before,
            "after": digest(db),
            "returned": sha(returned),
            "preview": review,
            "applied": result,
        },
    )
    log = json.loads((folder / "log.json").read_text("utf8"))
    for i, actual in enumerate(log["actual"], 1):
        db["facts"][f"R{i}"].update(parent="SYS-01", method="测试")
        db["facts"][f"T{i}"] = {
            "kind": "result",
            "source": f"接口实测 TC{i}",
            "evidence": f"log.json /actual/{i - 1}",
            "status": "已确认",
            "scope": db["client"],
            "value": actual,
            "name": f"实测 TC{i}",
            "group": "实测",
            "depends": [f"R{i}"],
        }
    for k in ["SCOPE", "CUT", "ENV"]:
        db["facts"][k]["kind"] = "context"
    db["execution"] = sha(folder / "log.json")
    write(folder / "facts.yaml", db)


if __name__ == "__main__":
    p = argparse.ArgumentParser()
    p.add_argument("mode", choices=["freeze", "confirm"])
    p.add_argument("deps", type=Path)
    p.add_argument("dest", type=Path)
    p.add_argument("round", type=int, choices=range(4))
    args = p.parse_args()
    for code, s in CASES.items():
        if args.round >= len(s["versions"]):
            continue
        folder = args.dest / code / str(args.round)
        if args.mode == "freeze":
            previous = (
                folder.parent / str(args.round - 1) / "review/facts.yaml"
                if args.round
                else None
            )
            freeze(code, s["versions"][args.round], args.deps, folder, previous)
            inbox = args.dest / "forms" / str(args.round)
            inbox.mkdir(parents=True, exist_ok=True)
            shutil.copyfile(
                folder / "review/项目信息确认表.docx", inbox / (code + ".docx")
            )
        else:
            confirm(folder, args.dest / "returned" / str(args.round) / (code + ".docx"))
