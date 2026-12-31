"""Translate the fixed QL source inventory and raw campaign into a portable batch."""

import json
import shutil
from pathlib import Path

from acceptance import batch
from baseline import require
from books import BASE, DUPLICATE, FUNCTIONS, MISSING, PACKET, RELEASE, SCOPE, load_log
from expected_fields import expected_locations
from qualify import CASES, ROOT, sha

# Reviewed independently of the generated plans. A changed task needs a new allocation.
ASSIGNMENTS = [
    ("SYS01", "SW01", "U01", "IF01", "TC01"),
    ("SYS02", "SW02", "U02", "IF01", "TC02"),
    ("SYS03", "SW03", "U03", "IF01、IF02", "TC03"),
    ("SYS04", "SW04", "U03", "IF02", "TC04"),
    ("SYS05", "SW05", "U03", "IF02", "TC05"),
]
MATRICES = {
    "SSS": "4",
    "IRS": "5",
    "SSDD": "5",
    "IDD": "4",
    "SRS": "5",
    "SDD": "6",
    "STP": "7",
    "STD": "5",
}
DIR = "证据/文稿与计划"


def dump(path, obj):
    path.write_text(json.dumps(obj, ensure_ascii=False, indent=2), encoding="utf8")


def records(log):
    identity = {
        **SCOPE,
        "build": f"{BASE}/{RELEASE}",
        "suite": "T01/" + log["baseline"]["qualify.py"],
        "baseline": {
            ("运行/" if k in {"ql.py", "scale.hex"} else "验证/") + k: log["baseline"][
                k
            ]
            for k in ("ql.py", "scale.hex", "qualify.py", "contract.md")
        },
    }
    evidence = {
        **identity,
        "time": log["start"],
        "operator": "qualify.py",
        "steps": [
            {
                "case": s["case"],
                "step": s["step"],
                "input": s["command"],
                "actual": s["stdout"].removesuffix("\n"),
                "unit": "stdout",
                "rc": s["rc"],
                "passed": s["passed"],
            }
            for s in log["steps"]
        ],
    }
    ledger = {**SCOPE, "confirmed": True, "sources": []}
    model = {
        **identity,
        "requirements": [],
        "cases": [],
        "designs": [],
        "interfaces": [],
        "documents": list(PACKET),
        "bindings": [],
        "code": [],
        "coverage": {
            "requirements": {code: ["id", "main", "interface"] for code in MATRICES},
            "cases": {
                "STD": ["*.input", "*.target", "*.rc"],
                "STR": ["*.actual", "*.rc"],
                "SDSR": ["id"],
            },
            "designs": {"SDD": ["name"], "SSDD": ["name"], "SPS": ["name"]},
            "interfaces": {"IRS": ["name"], "IDD": ["name"]},
        },
    }
    model["coverage"]["requirements"]["SSS"].append("statement")
    model["coverage"]["requirements"]["SRS"].append("criterion")

    def bind(code, key, uid, field, **opts):
        model["bindings"].append(
            {"document": code, "block": key, "object": uid, "field": field, **opts}
        )

    task = (ROOT / "contract.md").read_text("utf8").splitlines()
    require(
        [s for s in task if s.startswith("|SYS")] == task[12:17], "任务分配清单发生变化"
    )
    for i, (sysid, sw, unit, iface, case) in enumerate(ASSIGNMENTS, 1):
        _, source, requirement, statement, _ = task[11 + i].split("|")
        require((source, requirement) == (sysid, sw), "任务书分配不符 " + sysid)
        ledger["sources"].append(
            {
                "id": sysid,
                "requirements": [sw],
                "file": "验证/contract.md",
                "sha256": log["baseline"]["contract.md"],
                "location": "分配基线 " + sysid,
                "line": 12 + i,
                "text": task[11 + i],
                "status": "allocated",
            }
        )
        name, _, _, inputs, outcome, _ = FUNCTIONS[i - 1]
        model["requirements"].append(
            {
                "id": sw,
                "statement": statement,
                "criterion": outcome,
                "sources": [sysid],
                "method": "测试",
                "main": unit,
                "interface": iface,
                "interfaces": iface.split("、"),
            }
        )
        key = f"3.2.r{i}"
        bind(
            "SSS",
            key,
            sw,
            "statement",
            prefix=sysid + "　",
            suffix=f"分配至 {sw}。用 {case} 验证。",
        )
        bind(
            "SRS",
            key,
            sw,
            "criterion",
            prefix=f"{sw} 源自 {sysid}。"
            + (
                "经 IF02 输入采样参数，生成 IF01 帧。采样参数为"
                if sw == "SW01"
                else f"{iface} 的输入条件为"
            )
            + f"{inputs}。{unit} 应",
            suffix=f"。用 {case} 验证。",
        )
        bind("STD", f"4.t.c{i}.4", sw, "criterion", suffix="。以步骤表中逐行结果为准。")
        for code, block in MATRICES.items():
            for field, col in [
                ("id", "软件"),
                ("main", "主单元"),
                ("interface", "接口"),
            ]:
                bind(code, block, sw, field, row={"系统": sysid}, column=col)
            bind(code, block, case, "id", row={"系统": sysid}, column="用例")
        for code, block in [("STR", "4.t.1"), ("SDSR", "11")]:
            bind(code, block, case, "id", row={"任务": sysid}, column="用例")
            bind(
                code,
                block,
                case,
                "outputs",
                row={"任务": sysid},
                column="实测输出（按步）",
            )
        steps = []
        for j, (command, expected) in enumerate(CASES[i - 1], 1):
            rc = int(expected in {"RANGE", "ROM", "FRAME", "BOX", DUPLICATE, MISSING})
            steps.append(
                {
                    "step": j,
                    "input": command,
                    "target": expected,
                    "unit": "stdout",
                    "op": "=",
                    "rc": rc,
                }
            )
            for field, column in [
                ("input", "追加参数"),
                ("target", "输出"),
                ("rc", "退出码"),
            ]:
                bind(
                    "STD",
                    f"4.t.c{i}.6",
                    case,
                    f"{j}.{field}",
                    row={"步": j},
                    column=column,
                )
            for field, column in [("actual", "输出"), ("rc", "退出码")]:
                bind(
                    "STR",
                    "5",
                    case,
                    f"{j}.{field}",
                    row={"步": j, "用例": case},
                    column=column,
                )
        model["cases"].append(
            {
                "id": case,
                "requirements": [sw],
                "designs": [unit, "U04"],
                "steps": steps,
                "outputs": "、".join(step["target"] for step in steps),
                "name": name,
            }
        )
    for n, symbol in enumerate(["sample", "decode", "register", "main"], 1):
        unit = f"U{n:02}"
        targets = [sw for _, sw, u, _, _ in ASSIGNMENTS if n == 4 or u == unit]
        model["designs"].append({"id": unit, "requirements": targets, "name": symbol})
        points = [f"SDD/5.u{n}", "SPS/5.1"] + [
            f"STD/4.t.c{i}"
            for i, (_, sw, *_) in enumerate(ASSIGNMENTS, 1)
            if sw in targets
        ]
        model["code"].append(
            {"file": "运行/ql.py", "symbol": symbol, "sections": points}
        )
        for code, block in [("SSDD", "4.1"), ("SDD", "4.1"), ("SPS", "5.1")]:
            bind(code, block, unit, "name", row={"标识": unit}, column="入口")
    model["code"].append(
        {
            "file": "运行/scale.hex",
            "sections": ["CPM/4.2", "FSM/3.dev.2", "SDD/5.u1", "STD/4.t.c1"],
        }
    )
    for uid, key, name in (
        ("IF01", "3.frame", "称重帧"),
        ("IF02", "3.user", "登记终端"),
    ):
        model["interfaces"].append({"id": uid, "name": name})
        for code in ("IRS", "IDD"):
            bind(code, key, uid, "name", title=True, prefix=uid + " ")
    ledger["required_locations"] = expected_locations()
    units = {u["id"]: u for u in model["designs"]}
    for uid, file in (("U01", "scale.hex"), ("U04", "ql.py")):
        units[uid].update(
            filename=file,
            size=(ROOT / file).stat().st_size,
            digest=log["baseline"][file][:16],
        )
        for doc, block in [("FSM", "3.dev.2"), ("SVD", "3.2")]:
            for col, field in [("SHA-256 前16位", "digest"), ("字节数", "size")]:
                bind(doc, block, uid, field, row={"文件": file}, column=col)
    units["U01"]["rom"] = log["rom"]
    for _, sw, _, _, case in ASSIGNMENTS[2:]:
        bind("DBDD", "6", case, "id", row={"软件": sw}, column="证据")

    # Check each embedded value in the context of the whole controlled sentence.
    def sentence(doc, key, parts, *targets):
        chunks = parts.split("{}")
        require(len(chunks) == len(targets) + 1, "段落字段数量错误")
        values = [str(value) for _, _, value in targets]
        for i, (uid, field, _) in enumerate(targets):
            prefix = "".join(chunks[j] + values[j] for j in range(i)) + chunks[i]
            suffix = chunks[i + 1] + "".join(
                values[j] + chunks[j + 1] for j in range(i + 1, len(targets))
            )
            bind(doc, key, uid, field, prefix=prefix, suffix=suffix)

    def observed(case, step):
        record = next(
            s for s in evidence["steps"] if (s["case"], s["step"]) == (case, step)
        )
        return (case, f"{step}.actual", record["actual"])

    names = [(uid, "filename", units[uid]["filename"]) for uid in ("U04", "U01")]
    sentence(
        "SDP",
        "5.12",
        "发布岗提供 {} 和 {}，随附 QL-SVD、QL-SUM。按 QL-SIP 从空目录验证样帧与查询。",
        *names,
    )
    sentence(
        "STrP",
        "3.7",
        "终端承载解释器，解释器加载 {}。采样分支还需 {}，查询分支依赖工作目录中的库。缺镜像不应妨碍已有记录查询。",
        *names,
    )
    sentence(
        "SDP",
        "4.2.4",
        "{} 和 {} 直接影响档案完整性。以单次事务、主键及跨进程复测保护首条记录。仅准虚构输入，若发现真实盒号信息立即停止演练并隔离工作目录。",
        ("SW03", "id", "SW03"),
        ("SW04", "id", "SW04"),
    )
    sequence = [observed("TC01", 5), observed("TC03", 2), observed("TC05", 1)]
    for doc, key in [("SIP", "5.a.2"), ("SVD", "3.6")]:
        sentence(
            doc,
            key,
            "在可写空目录放置 ql.py 和 scale.hex。运行 python ql.py sample 1250，核对 {}。运行 python ql.py add B0007 5704E2，核对 {}，再用 python ql.py find B0007 核对 {}。",
            *sequence,
        )
    for activity, (uid, field, _) in zip(
        ["取帧", "录入", "查回"], sequence, strict=True
    ):
        bind("SUM", "5.8", uid, field, row={"任务": activity}, column="示例结果")
    bind("SUM", "5.7", "TC05", "2.actual", row={"含义": "未查到"}, column="返回")
    sentence(
        "OCD",
        "6",
        "正常时输入 1250 得 5704E2，登记 B0007 返回 OK。重复提交得到 {}，转入复查，原值仍为 1250。输入不存在的 B0008 返回 {}。镜像损坏则停止采样，改由保障员恢复，已登记数据可继续查询。",
        observed("TC04", 1),
        observed("TC05", 2),
    )
    rom = ("U01", "rom", log["rom"])
    sentence(
        "CPM",
        "4.5",
        "输入 1250，默认字节为 {}。轨迹依次为 READ 取1250、LIMIT 与5000比较为1、EMIT 得{}。把13 88换为03 E8，LIMIT 与1000比较为0，执行结束。",
        rom,
        sequence[0],
    )
    sentence(
        "FSM",
        "3.dev.2",
        "FW01 原始文本为 {}，解码后上限为5000 g。仅此镜像属于运行基线。",
        rom,
    )
    return ledger, model, evidence


def stage(
    root: Path,
    work,
    folder,
    logfile,
    reports,
    *,
    objects=None,
    semantics=None,
    template=None,
    unmarked=None,
):
    for d in ["运行", "验证", "Word", DIR, "证据/PDF"]:
        (root / d).mkdir(parents=True)
    files = {}
    docs = {}

    def pin(key, relpath):
        files[key] = {"path": relpath, "sha256": sha(root / relpath)}

    for f in ("ql.py", "scale.hex", "qualify.py", "contract.md"):
        rel = ("运行/" if f in ("ql.py", "scale.hex") else "验证/") + f
        shutil.copyfile(ROOT / f, root / rel)
        pin(rel, rel)
    shutil.copyfile(logfile, root / "证据/run.json")
    pin("raw", "证据/run.json")
    log = load_log(root / "证据/run.json")
    ledger, model, evidence = records(log)
    if template:
        require(unmarked or (objects and semantics), "模板演练缺少核查依据")
        shutil.copyfile(template, root / "证据/template.docx")
        pin("template", "证据/template.docx")
        if unmarked:
            ledger.update(unmarked=unmarked)
        else:
            ledger.update(objects=objects, semantics=semantics)
    for key, data in zip(
        ("ledger", "model", "log"), (ledger, model, evidence), strict=True
    ):
        rel = f"证据/{key}.json"
        dump(root / rel, data)
        pin(key, rel)
    for f in work.iterdir():
        if f.suffix in (".json", ".md"):
            shutil.copyfile(f, root / DIR / f.name)
            pin(f.stem if f.suffix == ".json" else f.name, DIR + "/" + f.name)
    for name, r in reports.items():
        code = name[2:]
        word = f"Word/{name}.docx"
        pdf = f"证据/PDF/{name}.pdf"
        shutil.copyfile(work / (name + ".docx"), root / word)
        shutil.copyfile(folder / (name + ".pdf"), root / pdf)
        docs[code] = {
            "plan": name,
            "docx": word,
            "pdf": pdf,
            "layout": "native",
            "sha256": r["sha256"],
        }
    manifest = root / "manifest.json"
    dump(
        manifest,
        {
            **SCOPE,
            "batch": "QL-"
            + sha(logfile)[:12]
            + "-"
            + sha(root / "证据/model.json")[:12],
            "documents": docs,
            "files": files,
        },
    )
    report = batch(manifest)
    require(not report["issues"], str(report["issues"][:8]))
    require(
        report["pending"] == ["STR check_exceptions ['4.t.2', '4.t.3']"],
        "需另核 " + str(report["pending"]),
    )
    dump(root / "证据/batch.json", report)
    dump(root / "证据/review.json", reports)
    return report
