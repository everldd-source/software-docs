"""Produce the twenty QL drafts from a real, successful qualification log."""

import hashlib
import json
import re
import sys
from pathlib import Path

import qualify
from content import TEXT
from qualify import CASES, ROOT, VARIANTS, sha

sys.path.insert(0, str(Path(__file__).resolve().parents[2] / "software-docs/scripts"))
from clauses import STAMP
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt
from flow import validate_plan
from forms import digest, read
from rules import PACK, draft, outline
from word import add_body, blank, font, front, save

PACKET = read(PACK)["documents"]
PROJECT = "青岚档案盒称重登记系统"
MISSING = CASES[-1][-1][1]
DUPLICATE = CASES[-2][0][1]
EDITION = {
    ("MISS", "DUP"): 0,
    ("NONE", "DUP"): 1,
    ("VOID", "DUP"): 2,
    ("VOID", "SAME"): 3,
    ("NULL", "SAME"): 4,
    ("NULL", "HELD"): 5,
    ("EMPTY", "HELD"): 6,
}[(MISSING, DUPLICATE)]
UPDATED = EDITION > 0
VERSION, RELEASE, BASE = f"V1.{EDITION}", f"R{EDITION + 1:02}", f"BL{EDITION + 1:02}"
SCOPE = {
    "project": "QL",
    "client": getattr(qualify, "CLIENT", "demo"),
    "version": VERSION,
}
INTERFACES = {"frame": "IF01 称重帧", "user": "IF02 登记终端"}
FUNCTIONS = [
    (
        "镜像采样",
        "U01",
        "IF01",
        "一至四位 ASCII 十进制数字，合法重量为1至5000克",
        "按镜像限值输出帧，越界报 RANGE，无效指令或非法镜像上限报 ROM",
        "核首尾边界和两种对照镜像",
    ),
    (
        "帧校验",
        "U02",
        "IF01",
        "六位大写十六进制帧，标识57",
        "只接收1至5000克，错格式、标识或量程报 FRAME，不新增记录",
        "核五种异常及空记录集",
    ),
    (
        "首次登记",
        "U03",
        "IF01、IF02",
        "大写 B 和四位 ASCII 数字配合合法帧",
        "错误盒号报 BOX，新号只插入一条并报 OK，保存原始克数",
        "核错号及首条记录",
    ),
    (
        "跨进程判重",
        "U03",
        "IF02",
        "在新进程中再次提交已存在的完整盒号",
        f"即使重量改变也报 {DUPLICATE}，保留首次登记值",
        "核新进程拒绝与旧值",
    ),
    (
        "按号复查",
        "U03",
        "IF02",
        "精确给出已登记或尚未登记的合法盒号",
        f"命中输出盒号、一个空格和十进制克数，未命中报 {MISSING}，记录集不变",
        "核命中值及未命中码",
    ),
]
AIMS = [
    "明确工作分工、估算依据和变更处理，供负责人核对进度及交付范围。",
    "供保障员和值班员在空工作区完成安装、试录与切换。",
    "确定接收资源、培训安排和交接条件，供资料保障组复现版本。",
    "确定测试对象、现场、策略、时间和终止判据。具体输入由测试说明规定。",
    "解释纸单改为单机登记后，采样、交班和异常处理如何变化。",
    "从档案室角度规定系统交付条件和验收方法，界定人工与软件责任。",
    "规定虚拟秤、登记程序和操作者之间的交接条件，供联调和验收使用。",
    "解释系统部件分配、运行关系和设计取舍，供集成与变更评审。",
    "给出帧格式、控制台约定和失败返回，供两端实现及故障定位。",
    "定义 QL01 的可测行为、适用环境和合格性方法。",
    "说明各单元的数据、控制与异常路径，供维护人员定位源码。",
    "说明盒号与重量的存储约束、读写流程和数据恢复方式。",
    "供验证员重放固定测试并独立判读，以下预期不代表测试结论。",
    "按实测证据报告完成情况、偏差及适用范围，不给出真实设备验收结论。",
    "确定解释运行产品的有效拷贝及维护重建方法。",
    "说明修订版交付边界、安装前提和已知限制，供接收人清点。"
    if UPDATED
    else "说明首版交付边界、安装前提和已知限制，供接收人清点。",
    "指导值班员生成称重帧、登记、复查和处置异常。",
    "供开发人员理解 Q8 虚拟指令、编程环境和调试轨迹。",
    "指导保障员在虚拟设备中验证、替换与恢复镜像。",
    "对照模拟任务书汇总实现、验证、配置状态和交付意见。",
]
RELATED = [
    "SIP STrP STP SSS SSDD SRS STD STR SVD",
    "SUM SVD STrP",
    "SIP SPS SVD STD STR SDD SSDD FSM",
    "SDP SRS IRS STD STR",
    "SSS SUM",
    "OCD IRS SRS DBDD SUM",
    "SSS SRS IDD SUM",
    "SSS IRS SRS SDD IDD DBDD",
    "IRS SRS SDD DBDD",
    "SSS IRS SDD SIP",
    "SRS IDD DBDD CPM",
    "SRS SDD IDD",
    "STP SRS IRS STR",
    "STP STD SRS",
    "SRS SDD IDD DBDD SVD",
    "SPS SUM SIP",
    "SIP SVD",
    "SDD FSM",
    "CPM SVD",
    "SDP SSS IRS SRS SSDD IDD SDD DBDD STP STD STR SPS SVD",
]
NOTES = [
    "人时按一人工作一小时计算。里程碑只用于模拟排程。",
    "产品目录放程序和镜像，工作目录保存运行数据。二者可以不同。",
    "移交是交付保障能力，不代表已完成接收方签署。",
    "T01 为测试集合，TC 为用例，步骤号只在所属用例内有效。",
    "复查是按盒号读取已存值，不重新称量。",
    "SYS 是系统指标，SW 是分配给软件的验收单元。",
    "逻辑接口描述数据如何交接，不表示有物理串口。",
    "U 表示软件单元。工作站由现场提供，不作为新研硬件交付。",
    "帧字节用十六进制显示。高字节在前表示按大端解释。",
    "文中范围包含两端。错误码按字面比较，不转换大小写。",
    "None 是 Python 空值，用于区分查询与登记调用。",
    "主键用于标识唯一行。库文件字节量包含内部页和索引。",
    "stdout 是标准输出，stderr 是诊断流。命令行不含提示符。",
    "耗时包括启动解释器的开销，不代表传感器响应时间。",
    "摘要仅用于比对文件内容，最终核对采用完整值。",
    "首版没有可比较的上一版。镜像副本不含工作库。",
    "帧是代表重量的六个字符。工作目录是启动命令时所在的文件夹。",
    "偏移从零计数。ROM 表示虚拟只读存储区。",
    "装载指读取文件到虚拟机内存。重新装载无需物理烧写。",
    "符合率按符合预期的步骤数除以执行步骤数计算，含预期拒绝。",
]


def table(caption, head, rows):
    return (
        "表题 "
        + caption
        + "\n"
        + "\n".join("|" + "|".join(map(str, row)) + "|" for row in [head, *rows])
    )


def matrix():
    return table(
        "需求、接口、单元与用例的双向对应",
        ["系统", "软件", "接口", "主单元", "用例", "检查对象"],
        [
            [f"SYS{i:02}", f"SW{i:02}", f[2], f[1], f"TC{i:02}", f[0]]
            for i, f in enumerate(FUNCTIONS, 1)
        ],
    )


def load_log(path):
    log = json.loads(path.read_text(encoding="utf-8-sig"))
    for name in ("ql.py", "scale.hex", "contract.md", "qualify.py"):
        if sha(ROOT / name) != log["baseline"][name]:
            raise ValueError("执行基线已变化 " + name)
    expected = [
        (f"TC{i:02}", j, cmd, out)
        for i, group in enumerate(CASES, 1)
        for j, (cmd, out) in enumerate(group, 1)
    ]
    actual = [
        (s["case"], s["step"], s["command"], s["stdout"].rstrip("\n"))
        for s in log["steps"]
    ]
    if (
        not log["unchanged"]
        or expected != actual
        or not all(s["passed"] for s in log["steps"])
        or log["steps"][-1]["after"] != [["B0007", 1250]]
    ):
        raise ValueError("日志未达到模拟交付条件")
    if (
        log["version"] != VERSION
        or log["variants"] != VARIANTS
        or log["db_bytes"] > 1048576
        or log["rom"] != (ROOT / "scale.hex").read_text().strip()
        or any(
            log["baseline"][k] != hashlib.sha256(v.encode()).hexdigest()
            for k, v in VARIANTS.items()
        )
    ):
        raise ValueError("镜像或版本不符，或单行库超出预算")
    rows = []
    for step, (_, _, cmd, out) in zip(log["steps"], expected):
        rc = int(out in {"ROM", "RANGE", "FRAME", "BOX", DUPLICATE, MISSING})
        new_rows = [["B0007", 1250]] if out == "OK" else rows
        trace = ""
        if cmd.startswith("sample") and out != "ROM":
            grams = cmd.split()[1]
            limit = 1000 if "low.hex" in cmd else 5000
            trace = (
                f"00 READ {grams} -> {grams}\n01 LIMIT {grams} {limit} -> {1 - rc}\n"
            )
            if not rc:
                trace += f"04 EMIT {grams} -> {out}\n"
        if (
            step["rc"],
            step["expect"],
            step["stdout"],
            step["stderr"],
            step["before"],
            step["after"],
        ) != (rc, out, out + "\n", trace, rows, new_rows):
            raise ValueError("原始结果或记录集不匹配 " + cmd)
        rows = new_rows
    return log


def snippets(log):
    steps = log["steps"]
    costs = [s["ms"] for s in steps]
    return {
        "bytes": str(log["db_bytes"]),
        "date": log["start"][:10],
        "lines": str(len((ROOT / "ql.py").read_text(encoding="utf8").splitlines())),
        "times": f"{min(costs)} 至 {max(costs)}",
        "window": log["start"][:10]
        + " "
        + log["start"][11:23]
        + " 至 "
        + log["end"][11:23]
        + "（UTC+8）",
        "env": f"演练基准为 Windows 11 x64、CPython {log['python']} 和随附的 SQLite {log['sqlite']}。不需要额外服务或第三方运行模块。",
        "install": "在可写空目录放置 ql.py 和 scale.hex。运行 python ql.py sample 1250，核对 5704E2。运行 python ql.py add B0007 5704E2，核对 OK，再用 python ql.py find B0007 核对 B0007 1250。",
        "matrix": matrix(),
        "qualification": "采用命令测试配合记录审查。每项依次比较标准输出、退出状态及操作前后记录。成功要求返回0，预期拒绝或未找到返回1。资源约束按空库写入一行并关闭后文件长度核对，其余运行条件、训练资料及包装采用现场演示和清单审查。",
        "dbmatrix": table(
            "库表与需求关系",
            ["软件", "动作", "约束", "证据"],
            [
                ["SW03", "单行插入", "合法号及整数克数", "TC03"],
                ["SW04", "重复插入", "保留首条记录", "TC04"],
                ["SW05", "等值查询", "无更新副作用", "TC05"],
            ],
        ),
        "diagram": "接口关系图　Q8 → IF01 称重帧 → 登记员 → IF02 终端 → QL01 → 本地库\n登记员也通过 IF02 读取结果。IF01 是经人工转交的逻辑数据，并非网络链路。两端均采用 BL01，登记端独立校验。",
        "frame": "IF01 为单向、非周期、每次一帧。Q8 提供，登记员转交，登记单元接收。标识和重量共三个逻辑字节，传递时使用六个 ASCII 字符，保留前导零，不含分隔符和终端换行。\n"
        + table(
            "IF01 字段与约束",
            ["字节偏移", "字段", "类型与单位", "内容及约束"],
            [
                ["0", "D01 标识", "无符号8位", "固定十六进制 57"],
                ["1、2", "D02 重量", "无符号16位，g", "大端，1 至 5000，步长 1"],
            ],
        )
        + "\n无队列、并行路由或连接协商。长度、大小写、标识或范围不合即返回 FRAME，修正后由操作员重新提交。无加密字段，禁止传真实档案信息。",
        "ui": "IF02 是本地同步命令接口。登记员逐次输入动词与参数，以空格分隔，程序按单行返回。盒号是 B 加四位 ASCII 数字。每次一个请求，禁止并发提交，失败后先核对原值。\n"
        + table(
            "IF02 参数与返回",
            ["动词", "请求参数", "正常输出", "其他业务结果"],
            [
                ["sample", "整数克数", "IF01 六字符帧", "RANGE、ROM"],
                ["add", "盒号和帧", "OK", "BOX、FRAME、DUP、DB"],
                ["find", "盒号", "盒号和克数", "BOX、MISS、DB"],
            ],
        )
        + "\n业务成功退出0，拒绝或未命中退出1。语法错误退出2。无远程地址或会话保活，权限由宿主目录控制。",
        "dbif": "IF03 为 U03 发起的本地同步 SQL 调用。输入是盒号及可选整数克数，返回零或一行。参数按盒号、克数顺序绑定，查询只绑定盒号。主键冲突保持首条，其他库错误返回 DB。无网络寻址或批量覆盖。",
        "fields": table(
            "数据字典",
            ["编号", "业务名称", "列名及类型", "域与来源"],
            [
                ["D03", "盒号", "box，TEXT", "登记员提供，B 加四位数字"],
                ["D02", "重量", "grams，INTEGER", "来自 IF01，1 至 5000 g"],
            ],
        ),
        "units": table(
            "实现单元与分配",
            ["标识", "入口", "职责", "分配需求"],
            [
                ["U01", "sample", "加载镜像并执行采样", "SW01"],
                ["U02", "decode", "帧解析与边界检查", "SW02"],
                ["U03", "register", "插入、判重和查询", "SW03 至 SW05"],
                ["U04", "main", "分派命令和返回状态", "全部五项"],
            ],
        ),
        "timeline": table(
            "演练排期与交付节点",
            ["日期", "活动", "交付物", "责任岗"],
            [
                ["12月28日", "范围确认", "任务与场景草案", "分析岗"],
                ["12月29日", "接口冻结", "需求及设计草案", "设计岗"],
                ["12月30日", "集成预演", "候选件和测试集", "开发与验证岗"],
                ["12月31日", "重放与点收", "BL01 和文档定稿", "保障岗"],
            ],
        ),
        "hash": table(
            "BL01 运行文件核对",
            ["文件", "字节数", "SHA-256 前16位"],
            [
                [name, (ROOT / name).stat().st_size, log["baseline"][name][:16]]
                for name in ("ql.py", "scale.hex")
            ],
        ),
        "results": table(
            "按任务指标核实的结果",
            ["任务", "检查对象", "用例", "实测输出（按步）", "判定"],
            [
                [
                    f"SYS{i:02}",
                    f[0],
                    f"TC{i:02}",
                    "、".join(
                        s["stdout"].strip() for s in steps if s["case"] == f"TC{i:02}"
                    ),
                    "符合",
                ]
                for i, f in enumerate(FUNCTIONS, 1)
            ],
        ),
        "log": "现场 A01，执行者为自动验证脚本 qualify.py。日期 "
        + log["start"][:10]
        + "，时间采用北京时间。无实体计量器。进程耗时含解释器启动。详细输入、标准错误和完整记录集见 run.json。\n"
        + table(
            "实际执行日志",
            ["用例", "步", "时间", "输出", "退出码", "耗时/ms"],
            [
                [
                    s["case"],
                    s["step"],
                    s["stamp"][11:23],
                    s["stdout"].strip(),
                    s["rc"],
                    s["ms"],
                ]
                for s in steps
            ],
        ),
        "quick": table(
            "常用命令速查",
            ["任务", "命令", "示例结果"],
            [
                ["取帧", "python ql.py sample 1250", "5704E2"],
                ["录入", "python ql.py add B0007 5704E2", "OK"],
                ["查回", "python ql.py find B0007", "B0007 1250"],
            ],
        ),
        "messages": table(
            "返回值与处置",
            ["返回", "含义", "下一步"],
            [
                ["OK", "已登记", "用 find 复查"],
                ["DUP", "盒号已存在", "先查旧值，不覆盖"],
                ["MISS", "未查到", "核号码和工作目录"],
                ["BOX", "盒号不合法", "改为 B 加四位数字"],
                ["FRAME", "帧无效", "重新复制六个字符"],
                ["ROM", "镜像异常", "联系保障岗恢复文件"],
                ["RANGE", "样值无效", "核整数克数及量程"],
                ["DB", "库访问异常", "停止写入，通知保障岗"],
            ],
        )
        + "\n出现 usage 时按帮助检查参数顺序。正常采样返回帧，查到记录时返回盒号和克数。",
        "opcodes": table(
            "Q8 指令速查",
            ["偏移", "操作码", "助记符", "行为与结果"],
            [
                [0, "10", "READ", "读入整数克数"],
                [1, "20", "LIMIT", "按后两字节给出的上限判断"],
                [4, "30", "EMIT", "编码为带标识的六字符帧"],
            ],
        ),
    }


def allocation():
    rows = re.findall(
        r"^\|(SYS\d+)\|(SW\d+)\|([^|]+)\|$",
        (ROOT / "contract.md").read_text("utf8"),
        re.MULTILINE,
    )
    if [(a, b) for a, b, _ in rows] != [
        (f"SYS{i:02}", f"SW{i:02}") for i in range(1, 6)
    ]:
        raise ValueError("模拟任务书分配表不匹配")
    return rows


def library_data(log):
    facts = {}

    def fact(key, name, value, source, **extra):
        facts[key] = dict(
            name=name,
            value=value,
            source=source,
            scope=SCOPE["client"],
            group="青岚",
            status="已确认",
            **extra,
        )

    fact("TASK", "任务书", PROJECT + f" QL01 {VERSION} {BASE}", "contract.md")
    fact("SOURCE", "实现", log["baseline"]["ql.py"], "ql.py / scale.hex")
    fact("TEST", "测试定义", log["baseline"]["qualify.py"], "qualify.py")
    fact(
        "LOG", "实测记录", log["start"], "run.json", kind="result", evidence="run.json"
    )
    for i, (a, b, v) in enumerate(allocation(), 1):
        case = f"TC{i:02}"
        fact(
            case,
            FUNCTIONS[i - 1][0],
            json.dumps(CASES[i - 1]),
            "qualify.py",
            depends=[b],
        )
        fact(
            f"RUN{i:02}",
            case + " 实测",
            log["start"],
            "run.json",
            kind="result",
            evidence=f"run.json / {case}",
            depends=[case, "LOG"],
        )
        fact(a, a, v, "contract.md")
        fact(
            b,
            b,
            v,
            "contract.md",
            kind="requirement",
            parent=a,
            method="测试",
            depends=[a],
        )
    return dict(**SCOPE, facts=facts)


def test_blocks(body, items):
    items.update({"3": {"t": "T01 登记流程"}, "4": {"t": "T01 登记流程"}, "4.t": {}})
    for n, (name, unit, interface, inputs, outputs, criterion) in enumerate(
        FUNCTIONS, 1
    ):
        key = f"c{n}"
        case = f"TC{n:02}"
        items["4.t"][key] = case + " " + name
        rows = []
        for j, (cmd, out) in enumerate(CASES[n - 1], 1):
            rc = int(out in {"ROM", "RANGE", "FRAME", "BOX", DUPLICATE, MISSING})
            rows.append(
                [j, cmd, out, rc, "B0007 1250" if n > 3 or out == "OK" else "空"]
            )
        texts = [
            f"通过 {interface} 核查{unit}。{criterion}。",
            f"{case} 对应 SYS{n:02}、SW{n:02}，验证{name}。",
            ("起始记录集为空。" if n <= 3 else "保留 TC03 登记的唯一记录 B0007 1250。")
            + "每步使用独立进程。",
            "输入取自固定向量。正常格式为" + inputs + "。反例不得先行纠正。",
            outputs + "。以步骤表中逐行结果为准。",
            "逐字符核对单行输出。退出码及全部记录须与表一致。拒绝前后不得改变记录，任一步不符即判失败。",
            table(
                case + " 操作顺序及预期",
                ["步", "追加参数", "输出", "退出码", "执行后记录"],
                rows,
            ),
            "限定 A01 单人串行环境。出现目录占用或前项失败时保留现场，从新目录重做整轮。",
        ]
        for i, t in enumerate(texts):
            body[f"4.t.{key}" + (f".{i}" if i else "")] = t


def plan_for(code, log):
    spec = PACKET[code]
    a, _, _, title = spec["ref"]
    i = ord(a) - 65
    body = {
        "1.1": f"{PROJECT}（QL），软件配置项 QL01，版本 V1.0，首版发布号 R01，基线 BL01。本文为 QL-{code}《{title}》。",
        "1.2": "青岚档案室为模拟需方。值班员在 A01 离线工作站使用 Q8 虚拟秤和 QL01，按盒号登记并复查重量。本版由青岚软件组研制，资料保障组接收，替代纸面抄录。首次登记后不允许直接修改，误录须封存并复核。",
        "1.3": AIMS[i]
        + "本文件仅供模拟演练。限用虚构盒号，禁止接入真实档案或计量设备。签署栏保留未签状态。",
        str(len(spec["chapters"]) + 2): NOTES[i]
        + " BL01 为演练基线。SYS、SW、TC 分别标识系统指标、软件需求与测试用例。",
    }
    if a in "GI":
        body["1.1"] += "适用接口为 IF01 称重帧和 IF02 登记终端，均随 R01 发布。"
    if a in "ABCD":
        body["1.4"] = (
            "QL-SDP 统筹开发，QL-STP 规定测试放行条件，QL-SIP 负责现场安装，QL-STrP 规定保障移交。版本或时序变化时四份计划联审。"
        )
    snippets_by_name = snippets(log)
    for part in re.split(r"\n(?=\d[\w.]* )", TEXT[a].strip()):
        k, value = part.split(" ", 1)
        body[k] = re.sub(r"@([a-z]+)", lambda m: snippets_by_name[m[1]], value)
    if a in "LPRS":
        body["1.1"] += (
            f" 所属系统 QL，配置项 QL01，发布号 R01，基线 BL01。本文为 QL-{code}。"
        )
    items, cut = {}, {}
    p = dict(**SCOPE, items=items, cut=cut, body=body)
    if a == "B":
        cut["4"] = "A01 直接在用户现场安装，无独立集中操作现场。"
        items["5"] = {"a": "A01 本地登记终端"}
    elif a == "D":
        items.update(
            {
                "3": {"a": "A01 离线演练台"},
                "4.2": {"app": "QL01 称重登记软件"},
                "4.2.app": {"t": "T01 登记流程"},
            }
        )
    elif a in "FJ":
        if a == "F":
            p["level"] = "system"
        else:
            cut["3.17"] = "模拟任务书未规定前述条款之外的其他需求。"
        items["3.2"] = {}
        items["3.3"] = {"user": INTERFACES["user"]} if a == "F" else INTERFACES
        for n, (sysid, sw, v) in enumerate(allocation(), 1):
            name, unit, interface, inputs, outputs, _ = FUNCTIONS[n - 1]
            items["3.2"][f"r{n}"] = (sysid if a == "F" else sw) + " " + name
            trigger = (
                "经 IF02 输入采样参数，生成 IF01 帧。采样参数为"
                if n == 1
                else f"{interface} 的输入条件为"
            )
            body[f"3.2.r{n}"] = (
                f"{sysid}　{v}分配至 {sw}。"
                if a == "F"
                else f"{sw} 源自 {sysid}。{trigger}{inputs}。{unit} 应{outputs}。"
            ) + f"用 TC{n:02} 验证。"
    elif a in "GI":
        items["3"] = INTERFACES
        if a == "G":
            p["level"] = "component"
    elif a in "HK":
        items["4.3"] = {**INTERFACES, "db": "IF03 本地库调用"}
        if a == "K":
            items["5"] = {
                "u1": "U01 虚拟秤执行",
                "u2": "U02 解帧",
                "u3": "U03 登记和复查",
                "u4": "U04 命令分派",
            }
    elif a == "L":
        items.update(
            {
                "4": {"logical": "逻辑设计", "physical": "物理设计"},
                "5": {"u3": "U03 登记和复查"},
            }
        )
    elif a == "M":
        test_blocks(body, items)
    elif a == "N":
        items.update({"4": {"t": "T01 登记流程"}, "4.t.2": {}, "4.t.3": {}})
    elif a == "P" and EDITION in (3, 5):
        body["3.3"] = (
            f"本次更改 SW04。重复登记时返回 {DUPLICATE}，退出码仍为 1，首次记录不变。调用方须更新判重条件。库模式与镜像不变，已按 TC04 复测。"
        )
    elif a == "P" and UPDATED:
        body["3.3"] = (
            f"与前版相比，SW05 查询未命中的返回码改为 {MISSING}，退出码仍为 1。调用方须同步修改判断条件。库模式与镜像不变。已按 TC05 复测命中与未命中。"
        )
    elif a == "P":
        cut["3.3"] = "本版为首版，没有上一版本可供比较。"
    elif a == "Q":
        items["5.3"] = {"sample": "取帧 sample", "add": "登记 add", "find": "复查 find"}
    elif a == "S":
        items["3"] = {"dev": "DEV01 Q8 虚拟秤"}
    refs = dict.fromkeys(
        RELATED[i].split() + re.findall(r"QL-([a-zA-Z]+)", "\n".join(body.values()))
    )
    body["2"] = (
        "依据 GJB 438C—2021《军用软件开发文档通用要求》及青岚档案室模拟任务书 QL-TASK（V1.0，2026-12-28）。下列文件均由青岚软件组编制，版本 V1.0，模拟发布日期 2026-12-31，同包查阅。\n"
        + table(
            "同基线引用文件",
            ["文件标识", "名称"],
            [["QL-" + k, PACKET[k]["ref"][3]] for k in refs if k not in (code, "TASK")],
        )
    )
    if UPDATED:
        # Migrate only controlled sample text, before the three-way merge.
        replacements = {
            "首次形成 BL01，未设置历史发布版。": f"本轮由 V1.{EDITION - 1} 升至 {VERSION}，归档基线为 {BASE}。",
            "本版没有前驱产品，未迁移旧库。": f"本版继承 V1.{EDITION - 1} 的库模式，演练从空目录开始，未迁移旧库。",
            "首版没有可比较的上一版。": "版本差异见 3.3。",
            "这是首个演练版本": "这是修订后的演练版本",
            "本次为首版": "本次沿用原库模式",
            "首版发布号": "发布号",
            "首版": "修订版",
            "V1.0": VERSION,
            "BL01": BASE,
            "R01": RELEASE,
            "MISS": MISSING,
            "DUP": DUPLICATE,
            "无更新副作用": f"未命中返回 {MISSING}",
        }
        for key, value in body.items():
            for old, new in replacements.items():
                value = value.replace(old, new)
            body[key] = value.replace("模式 " + VERSION, "模式 V1.0")
    links = {}
    for _, key, _, reason in outline(code, p):
        text = body.get(key, "")
        sources = ["TASK"]
        if not reason and text:
            sources += ["SOURCE"]
            if a in "DMNT" or "TC0" in text:
                sources += ["TEST"]
            if a in "NT" or any(
                s in text
                for s in (
                    "run.json",
                    "实测",
                    str(log["db_bytes"]) + " 字节",
                    "CPython " + log["python"],
                )
            ):
                sources += ["LOG"]
            # 各文种可从系统、软件、用例任一编号进入同一任务分配行。
            ids = set(map(int, re.findall(r"(?:SYS|SW|TC)0([1-5])", text)))
            for first, last in re.findall(
                r"(?:SYS|SW|TC)0([1-5])\s*至\s*(?:SYS|SW|TC)0([1-5])", text
            ):
                ids.update(range(int(first), int(last) + 1))
            if a == "M" and key.startswith("4.t.c"):
                ids.add(int(key.split(".")[2][1:]))
            for n in sorted(ids):
                sources.extend([f"SYS{n:02}", f"SW{n:02}", f"TC{n:02}"])
                if a in "NT" and "LOG" in sources:
                    sources.append(f"RUN{n:02}")
        links[key] = sources
    p["links"] = links
    if a in "DFGHIJKMNT":
        p["required_ids"] = [sw for _, sw, _ in allocation()]
    return p


def generate(folder, log, plans=None, template=None, *, plain=False):
    db = library_data(log)
    docs = {}
    for code in PACKET:
        p = plans[code] if plans is not None else plan_for(code, log)
        md = draft(code, p)
        if validate_plan(p, db) or "【待" in md:
            raise ValueError(
                (code, [line for line in md.splitlines() if "【待" in line])
            )
        docs[code] = md
    folder.mkdir()
    for code, md in docs.items():
        a, _, _, title = PACKET[code]["ref"]
        meta = {
            "name": PROJECT,
            "number": "QL-" + code,
            "version": f"{VERSION}    {BASE}    模拟演练",
            "title": title,
            "date": "2026 年 12 月 31 日",
            "organization": "青岚软件组（模拟）",
            "history": [
                ["V1.0", "2026-12-31", "全文", "首次编制，供离线演练", "软件组"]
            ]
            + (
                [["V1.1", "2026-12-31", "全文", "更新基线及查询返回码", "软件组"]]
                if UPDATED
                else []
            ),
            "sign": {
                "编写": "青岚软件组",
                "审核": "未签署",
                "会签": "未签署",
                "批准": "未签署",
            },
        }
        theme = {
            "ink": "17354C",
            "size": 11.5,
            "table_size": 10,
            "line": 1.25 if a in "DJQS" else 1.35,
            "levels": [[15, 12, 6], [13, 8, 4], [12, 6, 3], [11.5, 5, 2]],
            "shade": "DFEAF2",
        }
        if template:
            from customer import apply_template

            doc, theme = apply_template(template, meta, theme, SCOPE["client"], EDITION)
        else:
            doc = blank(theme)
        if a in "DEFJQT":
            doc.styles["Normal"].paragraph_format.line_spacing = 1.05
            doc.styles["SD Body"].paragraph_format.line_spacing = theme["line"]
        for depth in range(4):
            style = doc.styles.add_style(
                f"toc {depth + 1}", WD_STYLE_TYPE.PARAGRAPH, builtin=True
            )
            style.base_style = doc.styles["Normal"]
            font(style, "宋体", "Times New Roman", 10.5, depth == 0, "17354C")
            style.paragraph_format.left_indent = Pt(depth * 13)
            style.paragraph_format.line_spacing = Pt(15 if a in "DEFJQT" else 19)
        if not template:
            front(doc, meta)
        for para in doc.paragraphs:
            if para.text == title:
                para.runs[0].font.size = Pt(25)
            if para.text == "目　录":
                h = para.insert_paragraph_before("文件使用说明", "SD Front")
                h.paragraph_format.space_before = Pt(38)
                para.insert_paragraph_before(AIMS[ord(a) - 65], "SD Body")
                para.insert_paragraph_before(
                    "本件对应模拟任务 QL-TASK 和软件配置项 QL01。文件标识、版本、发布号与基线应同时核对。演练只使用虚构盒号，不得用于实物计量或真实档案验收。",
                    "SD Body",
                )
                para.insert_paragraph_before(
                    "文内排期与岗位为模拟设定。实际执行证据按软件测试报告中的用例号、步骤号在 run.json 中检索。",
                    "SD Body",
                )
        if template:
            from customer import insert_card

            insert_card(doc, SCOPE["client"], code, MISSING, DUPLICATE, plain=plain)
        add_body(doc, md, ROOT, theme)
        for t in doc.tables[1:]:
            header = t.cell(0, 0).text
            widths = {
                "步": [8, 42, 18, 12, 20],
                "任务": [15, 17, 12, 44, 12],
                "系统": [14, 14, 21, 14, 14, 23],
                "文件标识": [34, 66],
            }.get(header)
            if widths and len(widths) == len(t.columns):
                total = sum(col.width for col in t.columns)
                for col, width in zip(t.columns, widths):
                    col.width = int(total * width / 100)
                    for cell in col.cells:
                        cell.width = col.width
            for column in t.columns:
                values = column.cells[1:]
                alignment = (
                    WD_ALIGN_PARAGRAPH.CENTER
                    if max(len(c.text) for c in values) < 12
                    else WD_ALIGN_PARAGRAPH.LEFT
                )
                for cell in values:
                    cell.paragraphs[0].alignment = alignment
            for row in t.rows[:-1]:
                for cell in row.cells:
                    cell.paragraphs[0].paragraph_format.keep_with_next = True
        doc.core_properties.title = PROJECT + " · " + title
        doc.core_properties.identifier = digest([meta, md])
        doc.core_properties.version = STAMP.match(md)[1]
        save(doc, folder / f"{a}-{code}.docx")


if __name__ == "__main__":
    generate(Path(sys.argv[2]), load_log(Path(sys.argv[1])))
