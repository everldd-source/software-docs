"""Verify the rendered example against the task, Word structure and raw observations."""

import json
import re
import shutil
import sys
import tempfile
from collections import Counter
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile

import pymupdf
from baseline_data import stage
from books import (
    BASE,
    PACKET,
    PROJECT,
    RELEASE,
    ROOT,
    VERSION,
    allocation,
    draft,
    library_data,
    load_log,
    plan_for,
    sha,
)
from check import verify
from docx import Document
from lxml import etree
from rules import blocks, outline

FOCUS = [
    "24人时分解、里程碑、1 MiB 预留与变更责任",
    "A01 试录隔离、实际建库时机和切换条件",
    "接收材料、重放条件与保障岗位",
    "T01 顺序、17步、停测条件与现场安排",
    "原纸单、目标流程、误录及故障场景",
    "五项系统指标、系统内外接口与系统级剪裁",
    "两种交接面、主次关系与配置项级追踪",
    "工作站、Q8、人工转交与软件职责",
    "大端帧示例、终端参数与错误流",
    "五项可测要求、资源限制和分配来源",
    "四个实现入口、校验顺序与异常返回",
    "字段域、主键、参数绑定、提交与恢复",
    "五例输入、逐步预期、完整记录集和判据",
    "原始时间、输出、退出码、对照镜像及无偏差说明",
    "解释运行件、重建规程、源文件与资源分配",
    "发布标识、文件摘要、环境和限制",
    "三条命令、首录与重复、异常处置",
    "Q8 偏移、上限编码和诊断流",
    "虚拟装载、替代文件、校验与恢复",
    "实测窗口、任务指标、统计边界及第5章编号",
]


def compact(s):
    return re.sub(r"\s+", "", s)


def content_checks(doc, code, md, issues):
    actual = []
    number = []
    for para in doc.paragraphs:
        style = para.style.name.lower()
        if style.startswith("heading"):
            number.append(para.text)
        elif number and para.text:
            actual.append(para.text)
    expected = []
    rows = []
    counts = Counter()
    for part in blocks(md).values():
        first, *lines = part.splitlines()
        chapter = first.split()[1].split(".")[0]
        for line in lines:
            if line.startswith("|"):
                rows.append(line[1:-1].split("|"))
            elif line.startswith("表题 "):
                counts[chapter] += 1
                expected.append(f"表{chapter}-{counts[chapter]}　" + line[3:])
            elif line.strip():
                expected.append(line)
    if actual != expected:
        issues.append("正文或表题与受控文稿不同")
    # Front matter may contain independently verified customer tables.
    body_tables = []
    started = False
    for block in doc.iter_inner_content():
        if hasattr(block, "rows"):
            if started:
                body_tables.append(block)
        elif block.style.name.lower().startswith("heading"):
            started = True
    tables = [[[c.text for c in row.cells] for row in t.rows] for t in body_tables]
    if [r for t in tables for r in t] != rows or len(tables) != sum(counts.values()):
        issues.append("表格或单元格与受控文稿不同")
    refs = [["QL-" + k, v["ref"][3]] for k, v in PACKET.items() if k != code]
    if not tables or any(row not in refs for row in tables[0][1:]):
        issues.append("同基线引用不匹配")
    if (
        set(re.findall(r"QL-([a-zA-Z]+)", "\n".join(actual)))
        - {code, "TASK"}
        - {row[0][3:] for row in tables[0][1:]}
    ):
        issues.append("引用未登记")
    return tables, expected


def layout(doc, pdf, code, sections, paragraphs, tables, issues):
    toc = [p.text for p in doc.paragraphs if p.style.name.lower().startswith("toc ")]
    if len(sections) != len(toc):
        issues.append("目录条数不符")
    with pymupdf.open(pdf) as d:
        cover = compact(d[0].get_text())
        for value in (
            PROJECT,
            PACKET[code]["ref"][3],
            "QL-" + code,
            VERSION,
            BASE,
            "模拟演练",
            "批准未签署",
        ):
            if compact(value) not in cover:
                issues.append("封面缺 " + value)
        labels = []
        pages = []
        for i, page in enumerate(d):
            if abs(page.rect.width - 595) > 1 or abs(page.rect.height - 842) > 1:
                issues.append(f"纸型异常 {i + 1}")
            if i and "QL-" + code not in compact(page.get_text(clip=(0, 0, 600, 65))):
                issues.append(f"页眉标识异常 {i + 1}")
            labels.append(compact(page.get_text(clip=(0, 775, 600, 842))))
            pages.append(compact(page.get_text(clip=(0, 65, 600, 775))))
            if not pages[-1]:
                issues.append(f"空白页 {i + 1}")
    start = labels.index("1")
    if labels != ["i", "ii", "iii", "iv"][:start] + [
        str(i + 1) for i in range(len(pages) - start)
    ]:
        issues.append("页码序列异常")
    body = pages[start:]
    for entry, (num, _, title, _) in zip(toc, sections):
        key = compact(num + title)
        name, _, label = entry.rpartition("\t")
        if (
            compact(name) != key
            or not label.isdigit()
            or not 1 <= int(label) <= len(body)
            or key not in body[int(label) - 1]
        ):
            issues.append("目录与正文落页不符 " + entry)
    visible = "".join(body)
    for para in paragraphs:
        if compact(para) not in visible:
            issues.append("PDF 未完整检出段落 " + para[:28])
    for rows in tables:
        if not any(
            all(compact(cell) in page for row in rows for cell in row) for page in body
        ):
            issues.append("表格跨页或未完整显示 " + str(rows[0]))
    return start


def trace(code, tables, log, issues):
    a = PACKET[code]["ref"][0]
    rows = [r for t in tables for r in t[1:]]
    if a in "DFGHIJKM":
        mapping = [r[:5] for r in rows if r[0].startswith("SYS")]
        wanted = [
            [sysid, sw, iface, unit, f"TC{i:02}"]
            for i, ((sysid, sw, _), iface, unit) in enumerate(
                zip(
                    allocation(),
                    ["IF01", "IF01", "IF01、IF02", "IF02", "IF02"],
                    ["U01", "U02", "U03", "U03", "U03"],
                ),
                1,
            )
        ]
        if mapping != wanted:
            issues.append("系统、软件、接口、主单元与测试映射不符")
    if a in "LO" and [r[0::3] for r in rows if r[0].startswith("SW")] != [
        [f"SW0{i}", f"TC0{i}"] for i in (3, 4, 5)
    ]:
        issues.append("存储需求映射不符")
    if a == "M":
        for i, t in enumerate(tables[1:6], 1):
            expected = [
                [
                    str(s["step"]),
                    s["command"],
                    s["expect"],
                    str(s["rc"]),
                    "B0007 1250" if s["after"] else "空",
                ]
                for s in log["steps"]
                if s["case"] == f"TC{i:02}"
            ]
            if t[1:] != expected:
                issues.append(f"TC{i:02} 规程与执行记录不符")
    if a in "NT":
        results = [[r[0], *r[2:]] for r in rows if r[0].startswith("SYS")]
        if results != [
            [
                sysid,
                f"TC{i:02}",
                "、".join(
                    s["stdout"].strip()
                    for s in log["steps"]
                    if s["case"] == f"TC{i:02}"
                ),
                "符合",
            ]
            for i, (sysid, _, _) in enumerate(allocation(), 1)
        ]:
            issues.append("实测汇总与逐步原始记录不符")
    if a == "N" and [r for r in rows if r[0].startswith("TC")] != [
        [
            s["case"],
            str(s["step"]),
            s["stamp"][11:23],
            s["stdout"].strip(),
            str(s["rc"]),
            str(s["ms"]),
        ]
        for s in log["steps"]
    ]:
        issues.append("报告与实际日志不符")
    if a in "OPST":
        for k in ("ql.py", "scale.hex"):
            if [k, str((ROOT / k).stat().st_size), log["baseline"][k][:16]] not in rows:
                issues.append("运行文件标识异常 " + k)


def clean_copy(src, dst):
    with ZipFile(src) as source, ZipFile(dst, "x", ZIP_DEFLATED) as target:
        for name in source.namelist():
            data = source.read(name)
            if name == "docProps/core.xml":
                xml = etree.fromstring(data)
                for el in xml:
                    if etree.QName(el).localname in {
                        "creator",
                        "lastModifiedBy",
                        "description",
                    }:
                        el.text = ""
                data = etree.tostring(xml, encoding="utf-8", xml_declaration=True)
            target.writestr(name, data)


def dump(data):
    return json.dumps(data, ensure_ascii=False, indent=2)


def check_set(work, folder, log, plans=None, *, approved=None):
    db = work / "facts.json"
    db.write_text(dump(library_data(log)), encoding="utf8")
    reports = {}
    for code, spec in PACKET.items():
        letter = spec["ref"][0]
        name = f"{letter}-{code}"
        plan = plans[code] if plans is not None else plan_for(code, log)
        planpath = work / (name + ".json")
        planpath.write_text(dump(plan), encoding="utf8")
        md = draft(code, plan)
        (work / (name + ".md")).write_text(md, encoding="utf8")
        docx = work / (name + ".docx")
        pdf = folder / (name + ".pdf")
        clean_copy(folder / docx.name, docx)
        report = verify(code, db, planpath, docx, pdf)
        issues = report["issues"]
        doc = Document(docx)
        if approved:
            from attachments import confirm

            confirm(docx, doc, approved[code], issues)
        if VERSION != "V1.0" and any(
            stale in p.text
            for p in doc.paragraphs
            for stale in ("首版", "首个演练版本", "BL01", "R01", "MISS")
        ):
            issues.append("发布说明或正文仍有旧版标记")
        tables, paras = content_checks(doc, code, md, issues)
        trace(code, tables, log, issues)
        result_blocks = {"N": ("4.t.1", "5"), "T": ("11",)}
        for row in report["coverage"]:
            if row["block"] not in result_blocks.get(letter, ()):
                continue
            for i in range(1, 6):
                expected = {f"{prefix}{i:02}" for prefix in ("SYS", "SW", "TC", "RUN")}
                if not expected <= set(row["sources"]):
                    issues.append(f"实测记录索引不完整 {row['section']} TC{i:02}")
        report["front_pages"] = layout(
            doc, pdf, code, outline(code, plan), paras, tables, issues
        )
        report["sha256"] = {"docx": sha(docx), "pdf": sha(pdf)}
        report["topic"] = FOCUS[ord(letter) - 65]
        if report.get("check_sources") or report.get("hidden_check"):
            issues.append("需核查来源或隐藏内容")
        if issues:
            report["conclusion"] = "需处理"
        print(
            name, len(report["pages"]), len(report["coverage"]), issues[:5], flush=True
        )
        reports[name] = report
    return reports


def summary(reports, log):
    pages = sum(len(v["pages"]) for v in reports.values())
    sections = sum(len(v["coverage"]) for v in reports.values())
    lines = [
        "# 青岚档案盒称重登记系统 · 模拟交付核查",
        "",
        f"QL01　{VERSION}　{RELEASE}　{BASE}　｜　{len(reports)} 份 Word　｜　{pages} 页　｜　{sections} 个标题节点",
        "",
        "采用 GJB 438C—2021 附录 A 至 T 的项目规则包。计数含前置页、父级标题、动态实例和保留编号的剪裁项。模拟任务使用虚构数据，仅支持单机顺序操作，不涉及物理计量、真实设备鉴定或签批。",
        "",
        "20 份文件未检出字段或追踪错误。软件测试报告 4.1.2、4.1.3 的零项说明仍待复核。5 项任务指标可由系统需求经软件需求、接口、主单元和用例反查至执行步骤。实测记录在项目库中以 RUN01 至 RUN05 索引，分别对应 run.json 中 TC01 至 TC05 的全部步骤。",
        "",
        "## 分册核查",
        "",
        "逐册比对规则版本、章节顺序与层级、正文、表题、单元格、引用文件和证据来源。按 Word 实际导出页核对目录落页、纸型、页眉、前后页码及表格显示。下列为本次检查范围，自动检查不代替正式内容审定。",
        "",
        "|文件|名称|前置页|正文页|标题数|表格数¹|专项核对|",
        "|---|---|---:|---:|---:|---:|---|",
    ]
    for name, r in reports.items():
        code = name[2:]
        start = r["front_pages"]
        lines.append(
            f"|[{name}](Word/{name}.docx)|{PACKET[code]['ref'][3]}|{start}|{len(r['pages']) - start}|{len(r['coverage'])}|{r['tables']}|{r['topic']}|"
        )
    lines.extend(
        [
            "",
            "¹ 表格数计入修改记录。规则依据、章节定位、来源编号、页检结果和成品摘要见证据目录中的 review.json。",
            "",
            "## 适用性记录",
            "",
        ]
    )
    for name, r in reports.items():
        for section in r["coverage"]:
            if section["reason"]:
                lines.append(f"- {name} {section['section']}　{section['reason']}")
    lines += [
        "- N-STR 4.1.2 和 4.1.3 均保留说明。本轮没有非预期结果或执行偏差，两个明细组为零项。预期拒绝不计入缺陷。",
        "- T-SDSR 在第5章概述后直接列 5.2 至 5.10，保留原规范编号。",
        "",
        "## 需求至原始记录的双向定位",
        "",
        "同一行可逆向查询。接口列标明主要交接面，U04 参与全部命令分派。数据库相关需求另见 L-DBDD 和 O-SPS 第6章。M-STD 的每步命令、期望、状态码与记录集均同原始日志核对，N-STR 第5章列出逐步实测，T-SDSR 第11章给出汇总。",
        "",
        "|系统 / 软件|接口|设计|测试说明|实测索引|结果|",
        "|---|---|---|---|---|---|",
    ]
    for i, (sysid, sw, _) in enumerate(allocation(), 1):
        case = f"TC{i:02}"
        steps = [s for s in log["steps"] if s["case"] == case]
        unit = min(i, 3)
        iface = ["IF01", "IF01", "IF01、IF02", "IF02", "IF02"][i - 1]
        lines.append(
            f"|{sysid} / {sw}（F、J 3.2.{i}）|{iface}（G、I 第3章）|U0{unit}（K 5.{unit}）|M 4.1.{i}|{case} 第1至{len(steps)}步|符合|"
        )
    lines += [
        "",
        "## 复核依据",
        "",
        f"日志起点为 {log['start']}。共 5 例 17 步。默认镜像输入 1250 得到 5704E2，低上限副本得到 RANGE，非法指令得到 ROM。5 次错误帧均被拒绝。跨进程重复登记未覆盖原值，最终仅存 B0007 1250。单行库 {log['db_bytes']} 字节。",
        "",
        "核对范围限于任务书列出的五项功能。资源预算、环境、岗位、移交安排与训练条件分别按实测或模拟设定标识。未测试实物精度、并发、断电、长期运行和异机字体替换。",
        "",
        "## 文件使用",
        "",
        "运行目录只含 ql.py 和 scale.hex。用独立可写工作目录运行。复测时将这两个文件按字节复制到验证目录，与 contract.md 和 qualify.py 同级，执行 python -B qualify.py 并另存日志。原始日志位于证据目录。证据中的 PDF 用于比对本次 Word 分页。项目库和各册计划为 JSON，可按 YAML 读取。",
    ]
    return "\n".join(lines) + "\n"


def deliver(logfile, folder, out, plans=None):
    log = load_log(logfile)
    with tempfile.TemporaryDirectory(dir=folder.parent) as tmp:
        work = Path(tmp)
        reports = check_set(work, folder, log, plans)
        if any(r["issues"] for r in reports.values()):
            raise ValueError("核查未通过，未交付")
        package = work / "package"
        result = stage(package, work, folder, logfile, reports)
        report = summary(reports, log)
        count = sum(map(len, result["locations"].values()))
        report += (
            "\n## 全套独立核查\n\n"
            f"批次 {result['batch']}。共复查 {count} 个字段位置，逐步复判 {len(result['results'])} 条实测。"
            "输入清单为 manifest.json，结构化结果见证据目录 batch.json。"
            "自动检查保留 STR 两个零实例组待核提示。已对照本批原始输入、输出及执行顺序，未发现需列明的非预期结果或规程偏差。"
            "此处只说明本次演练的处置依据，未作正式签批。\n"
        )
        report += "\n|文种|核实字段位置|可反查的软件需求|\n|---|---:|---|\n"
        for code, entry in result["documents"].items():
            targets = sorted(
                {rid for group in entry["trace"].values() for rid in group}
            )
            report += f"|{code}|{entry['fields']}|{'、'.join(targets)}|\n"
        (package / "核查报告.md").write_text(report, encoding="utf8")
        out.mkdir(parents=True)
        shutil.copytree(package / "Word", out / "Word")
        shutil.copyfile(package / "核查报告.md", out / "核查报告.md")
        with ZipFile(out / "青岚模拟项目及20类文档.zip", "x", ZIP_DEFLATED) as z:
            for f in sorted(package.rglob("*")):
                if f.is_file():
                    z.write(f, f.relative_to(package))


if __name__ == "__main__":
    deliver(*map(Path, sys.argv[1:]))
