"""Run the same document pipeline for independently acquired upstream releases."""

import argparse
import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[2] / "software-docs/scripts"))

from baseline import require, sha
from briefs import CASES, persist, printable
from chapters import chapters
from flow import bind_fields, validate_plan, view
from forms import library, read
from rules import PACK, blocks, draft, merge, outline
from templates import illustrate, make
from word import generate

NAMES = {
    "现场": "现场 W1　独立工作站",
    "测试现场": "现场 W1　组件测试机",
    "测试项": "ITEM-01　公开调用",
    "测试": "TEST-01　接口评价",
    "系统能力": "SYS-01　集成目标",
    "软件能力": "CAP-01　接口响应",
    "接口": "IF-01　调用边界",
    "软件单元": "U-01　核心单元",
    "软件使用方面": "USE-01　首次试用",
}
NOTES = [
    "经办人应在交接前核对例题编号。",
    "复查意见附在同一批次记录之后。",
    "换版后保留原始输入的只读副本。",
]


def plan_for(code, s, db, log, content):
    pack = read(PACK)
    spec = pack["documents"][code]
    annex, _, _, title = spec["ref"]
    plan = {k: db[k] for k in ("project", "client", "version")}
    body = content.get(code, {})
    cut = {}
    if code == "FSM":
        cut["3"] = (
            "评价对象为进程内 Python 组件，不涉及固件写入、擦除和设备修复。依据为模拟委托第 4 至 6 行。"
        )
    if code == "DBDD":
        cut = dict.fromkeys(
            ["3", "4", "5", "6"],
            "输入和工作状态只保存在调用进程内，未设置数据库或访问单元。依据为模拟委托第 4 至 6 行。",
        )
    if code == "SIP":
        cut["4"] = "本例不设软件中心，安装由工作站用户执行。依据为模拟委托第 6 行。"
    items = {}
    for k, v in spec.get("repeat", {}).items():
        if k in cut:
            continue
        key = k.replace(
            ".X", ".test" if code == "STR" else ".item" if code == "STP" else ".test"
        )
        if code == "STR" and ".X" in k:
            items[key] = {}
        elif v == "测试用例":
            items[key] = {
                f"tc{i}": f"TC{i}　{label}"
                for i, label in enumerate(["典型输入", "边界输入", "特殊输入"], 1)
            }
        else:
            uid = {
                "现场": "site",
                "测试现场": "site",
                "测试项": "item",
                "测试": "test",
                "系统能力": "cap",
                "软件能力": "cap",
                "接口": "port",
                "软件单元": "unit",
                "软件使用方面": "use",
            }[v]
            items[key] = {uid: NAMES[v]}
    plan.update(cut=cut, items=items, body=body, links={})
    if code in ("SSS", "IRS"):
        plan["level"] = "subsystem"
    order = outline(code, plan)
    tag = db["project"] + "-" + code
    body.update(
        {
            "1.1": f"{tag}　{s['title']}。{{{{fact:SCOPE}}}}",
            "1.2": f"{s['client']}以{s['actor']}为使用角色，目标为{s['purpose']}。{s['limit']}。",
            "1.3": f"本册为《{title}》，用于独立集成演练。复核岗位为{{{{fact:OWNER}}}}。未代签或认定上游产品合格。",
            "2": f"本地模拟委托 brief.txt（本批第 1 至 6 行）、{s['module']}（{db['version']} 版）、接口观察 log.json 及 GJB 438C—2021 第 5.{ord(annex) - 64} 条与附录 {annex}。",
        }
    )
    if any(k == "1.4" for _, k, _, _ in order):
        body["1.4"] = (
            "SDP 统筹集成活动，SIP 落实安装条件，STP 决定测试范围，STrP 据实测结果安排交接。四份计划共用本次委托版本。"
        )
    note = order[-1][1]
    body[note] = (
        "本册记录集成评价，不代表原作者的研制记录。R 为要求，TC 为用例，U 为实现单元。空串和空序列为记录用名称。"
    )
    if code in ("SRS", "IDD", "SUM", "SSDD"):
        k = {"SRS": "3.3.1", "IDD": "3.1", "SUM": "3.4", "SSDD": "4.3.1"}[code]
        body[k] += "\n接口路径见图。\n图题 调用与结果核对"
    if code == "STR":
        body["5"] += (
            "\n样例符合率计算式\n表题 接口观察记录\n|用例|输入|预期|实际|\n"
            + "\n".join(
                f"|TC{i}|{printable(x)}|{y}|{{{{fact:T{i}}}}}|"
                for i, (x, y) in enumerate(s["cases"], 1)
            )
        )
    if code not in ("DBDD", "FSM"):
        body[note] += "\n表题 接口评价索引\n|要求|调用|单元|用例|\n" + "\n".join(
            f"|R{i}|IF-01|U-01|TC{i}|" for i in range(1, 4)
        )
    impl = [k for k in db["facts"] if k.startswith("SRC-")]
    parents = {k.rpartition(".")[0] for _, k, _, _ in order}
    for _, k, heading, reason in order:
        require(k in parents or k in body or reason, f"缺正文 {code} {k} {heading}")
        ids = ["SCOPE", "ENV"]
        if reason:
            ids = ["CUT", "ENV"]
        elif k == "1.3":
            ids += ["OWNER"]
        elif k not in ("1", "1.1", "1.2"):
            ids += impl
            ids += [f"R{i}" for i in range(1, 4) if ".tc" not in k or f".tc{i}" in k]
            if code in ("STR", "SDSR"):
                ids += ["T1", "T2", "T3"]
        plan["links"][k] = ids
    require(not validate_plan(plan, db), "未核实事实")
    return plan


def incremental(prev, base, human, stem, fresh):
    old = (prev / "auto" / (stem + ".md")).read_text("utf8")
    last = (prev / "final" / (stem + ".md")).read_text("utf8")
    keys = blocks(last)
    a, _ = view(base, keys, captions=True)
    b, notes = view(human, keys, captions=True)
    note = list(keys)[-1]
    require(list(a) == list(b) == list(keys) and not notes, "定位或批注异常")
    require([k for k in a if a[k] != b[k]] == [note], "存在非预期编辑，保留原件")
    before, after = a[note][1], b[note][1]
    require(
        after[0].startswith(before[0]) and before[1:] == after[1:], "人工编辑位置不明"
    )
    require(last.count(before[0]) == 1, "定位不唯一")
    edited = last.replace(before[0], after[0])
    result, conflicts = merge(old, edited, fresh)
    require(not conflicts, str(conflicts))
    require(merge(old, edited, fresh) == (result, []), "重复合并不一致")
    require(blocks(result)[note] == blocks(edited)[note], "人工修改未保留")
    require(
        all(v == blocks(fresh)[k] for k, v in blocks(result).items() if k != note),
        "其他章节错误迁移",
    )
    return result


def generate_release(folder, index, code):
    s = CASES[code]
    db = library(folder / "facts.yaml")
    log = json.loads((folder / "log.json").read_text("utf8"))
    require(
        sha(folder / "log.json") == db["execution"] and log["version"] == db["version"],
        "实测记录不符",
    )
    prev = folder.parent / str(index - 1)
    revision = "首版评价。记录本版三个接口场景，未推断更早版本的行为。"
    if index:
        prior = read(prev / "log.json")
        diff = (
            "所选源文件摘要变化，按本版符号重新核对"
            if prior["source"] != log["source"]
            else "所选源文件摘要相同，仍复验调用"
        )
        revision = (
            f"从 {prior['version']} 更新到 {db['version']}。{diff}。三例输出与上版"
            + ("相同。" if prior["actual"] == log["actual"] else "不同。")
        )
    log["revision"] = revision
    content = chapters(s, log)
    root = folder / "suite"
    for d in ("plans", "auto", "final", "input"):
        (root / d).mkdir(parents=True)
    history = [
        [
            db["version"],
            log["start"][:10],
            "版本及依据",
            "接口复验" if index else "首版演练",
            "复核岗",
        ]
    ]
    make(root, code, s, history)
    register = {}
    for kind, spec in read(PACK)["documents"].items():
        stem = spec["ref"][0] + "-" + kind
        plan = plan_for(kind, s, db, log, content)
        fresh = draft(kind, bind_fields(plan, db))
        require("【待" not in fresh, stem)
        (root / "auto" / (stem + ".md")).write_text(fresh, encoding="utf8")
        final = fresh
        if index:
            base = prev / "suite/rendered" / (stem + ".docx")
            human = folder / "manual" / (stem + ".docx")
            final = incremental(prev / "suite", base, human, stem, fresh)
            for note in NOTES[:index]:
                require(final.count(note) == 1, "人工内容未保留")
            key = list(blocks(final))[-1]
            plan["body"][key] = blocks(final)[key].split("\n", 1)[1].strip()
            plan["links"][key].append("OWNER")
            plan["manual"] = {"sha256": sha(human), "block": key}
        persist(root / "plans" / (stem + ".json"), plan)
        md = root / "final" / (stem + ".md")
        md.write_text(final, encoding="utf8")
        meta = {
            "name": s["title"],
            "number": code + "-" + kind,
            "version": db["version"],
            "title": spec["ref"][-1],
            "date": log["start"][:10],
            "organization": s["client"] + "　模拟委托",
        }
        target = root / "input" / (stem + ".docx")
        generate(md, meta, target, root / "theme.yaml", root / "template.docx")
        illustrate(target, root / "route.png", meta["number"])
        register[kind] = {
            "file": stem,
            "plan": sha(root / "plans" / (stem + ".json")),
            "draft": sha(md),
            "input": sha(target),
        }
    persist(
        root / "register.json",
        {"facts": sha(folder / "facts.yaml"), "documents": register},
    )


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("base", type=Path)
    parser.add_argument("project", choices=CASES)
    parser.add_argument("index", type=int)
    args = parser.parse_args()
    generate_release(
        args.base / args.project / str(args.index), args.index, args.project
    )
