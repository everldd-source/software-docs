"""Read-only publication evidence. A clean result never approves a release."""

import argparse
import hashlib
import json
import re
from pathlib import Path
from zipfile import ZipFile

import pymupdf
from flow import pdf_check, validate_plan
from forms import library, read
from lxml import etree
from rules import PACK, audit, outline


def evidence_checks(code, plan, facts, report):
    issues = report["issues"]
    level = plan.get("level")
    if code in ("SSS", "IRS"):
        levels = (
            ("system", "subsystem")
            if code == "SSS"
            else ("system", "subsystem", "component")
        )
        if level not in levels:
            issues.append("需明确层级以核实第5章追溯适用性")
    active = set()
    for item in report["coverage"]:
        if not item["reason"]:
            active.update(item["sources"])
    for uid in sorted(active):
        fact = facts[uid]
        if fact.get("kind") != "requirement":
            continue
        if code in ("SSS", "IRS", "SRS"):
            if not str(fact.get("method") or "").strip():
                issues.append("缺合格性方法 " + uid)
            need_origin = code == "SRS" or level in ("subsystem", "component")
            if need_origin and not any(
                str(fact.get(k) or "").strip() for k in ("parent", "derived_from")
            ):
                issues.append("缺上级或派生依据 " + uid)
        report["trace"][uid] = {
            k: fact.get(k) for k in ("parent", "derived_from", "method")
        }
    for uid in plan.get("required_ids", []):
        if uid not in active:
            issues.append("分配项未覆盖 " + uid)
    if code == "STR":
        for item in report["coverage"]:
            key = item["block"]
            if item["reason"] or not re.fullmatch(r"4\.[^.]+", key):
                continue
            ids = [
                uid
                for section in report["coverage"]
                if not section["reason"]
                and (section["block"] == key or section["block"].startswith(key + "."))
                for uid in section["sources"]
            ]
            if not any(
                facts[i].get("kind") == "result" and facts[i].get("evidence")
                for i in ids
            ):
                issues.append("未找到实测依据 " + key)
        if not any(
            facts[i].get("kind") == "result" and facts[i].get("evidence")
            for i in active
        ):
            issues.append("未找到实测依据")


def check_snapshot(db, sources):
    """Reopen selected materials. Existing non-intake libraries retain manual review."""
    from baseline import local, sha

    records = db["intake"]["files"]
    if not sources or not records:
        return ["缺少原始取证目录或文件清单，请用 --sources 指定取证时的资料根目录"]
    issues = []
    for name, record in records.items():
        try:
            current = sha(local(Path(sources), name))
        except (ValueError, OSError) as exc:
            issues.append(f"无法复核来源 {name} ({type(exc).__name__})")
            continue
        if current != record["sha256"]:
            issues.append("原始资料已变化，请重新取证 " + name)
    for key, row in db["facts"].items():
        origin = row.get("origin", {})
        if "file" in origin and origin.get("sha256") != records.get(
            origin["file"], {}
        ).get("sha256"):
            issues.append("事实仍引用旧来源，请复核 " + key)
    return issues


def verify(code, dbfile, planfile, docx, pdf, pack=PACK, sources=None):
    db, plan = library(dbfile), read(planfile)
    unresolved = validate_plan(plan, db)
    report = audit(code, plan, docx, pack)
    if "intake" in db:
        from intake import unresolved as pending

        unresolved = sorted(set(unresolved) | set(pending(db)))
        report["issues"].extend(check_snapshot(db, sources))
    elif sources:
        report["issues"].append("旧库缺取证记录，请先取证或逐项人工核对")
    report["pending_facts"] = unresolved
    evidence = []
    source_ids = set()
    for num, key, title, why in outline(code, plan, pack):
        ids = plan["links"].get(key, [])
        source_ids.update(ids)
        evidence.append(
            {
                "section": num,
                "block": key,
                "title": title,
                "reason": why,
                "sources": ids,
            }
        )
    issues = report["issues"]
    report["coverage"] = evidence
    report["trace"] = {}
    report["reverse"] = {}
    for section in evidence:
        for key in section["sources"]:
            report["reverse"].setdefault(key, []).append(section["block"])
    for key in sorted(source_ids):
        row = db["facts"][key]
        if not row["source"].strip():
            issues.append("缺来源 " + key)
        for other in row.get("depends", []):
            if other not in db["facts"]:
                issues.append("关联编号未解析 " + key + " / " + other)
    evidence_checks(code, plan, db["facts"], report)
    if unresolved:
        issues.append("存在未核实的关联字段")
    forbidden = plan.get("exclude_markers", [])
    if not isinstance(forbidden, list):
        raise TypeError("exclude_markers 应为本地检查标记列表")
    with ZipFile(docx) as z:
        for n in z.namelist():
            data = z.read(n)
            if n.endswith((".xml", ".rels")):
                root = etree.fromstring(
                    data, parser=etree.XMLParser(resolve_entities=False)
                )
                flattened = "".join(root.itertext())
                if re.search(r"\{\{[^}]+\}\}|【待补】|【待核】", flattened):
                    issues.append("待替换内容 " + n)
                if any(s in flattened for s in forbidden):
                    issues.append("隔离标记命中 " + n)
            if any(
                s.encode() in data or s.encode("utf-16le") in data for s in forbidden
            ):
                issues.append("内部文件含隔离标记 " + n)
            if hashlib.sha256(data).hexdigest() in plan.get("exclude_media", []):
                issues.append("旧媒体残留 " + n)
    with pymupdf.open(pdf) as rendered:
        visible = "".join(page.get_text() for page in rendered)
        if any(re.sub(r"\s", "", s) in re.sub(r"\s", "", visible) for s in forbidden):
            issues.append("PDF 含隔离标记")
        for title in report["headings"]:
            if re.sub(r"\s", "", title) not in re.sub(r"\s", "", visible):
                issues.append("PDF 未检出标题 " + title)
    report["pages"] = pdf_check(pdf)
    for page in report["pages"]:
        if page["flags"] or page["overflow"] or not page["length"]:
            issues.append("核对 PDF 页 " + str(page["number"]))
    if (
        report.get("check_sources")
        or report.get("check_exceptions")
        or report.get("hidden_check")
    ):
        report["conclusion"] = "需处理" if issues else "来源、适用性或隐藏内容待核证"
    else:
        report["conclusion"] = (
            "需处理" if issues else "自动初检无明确异常，仍需逐条复核及目视排版审查"
        )
    return report


if __name__ == "__main__":
    p = argparse.ArgumentParser(description=__doc__)
    for name in ["code", "dbfile", "planfile", "docx", "pdf"]:
        p.add_argument(name)
    p.add_argument("--pack", default=PACK)
    p.add_argument("--sources", type=Path, help="intake 输入目录，逐件复核原始材料摘要")
    print(json.dumps(verify(**vars(p.parse_args())), ensure_ascii=False, indent=2))
