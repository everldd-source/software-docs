"""Read-only publication evidence. A clean result never approves a release."""

import argparse
import hashlib
import json
import re
from zipfile import ZipFile

import pymupdf
from flow import pdf_check, validate_plan
from forms import library, read
from lxml import etree
from rules import PACK, audit, outline


def verify(code, dbfile, planfile, docx, pdf, pack=PACK):
    db, plan = library(dbfile), read(planfile)
    unresolved = validate_plan(plan, db)
    report = audit(code, plan, docx, pack)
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
    for key in sorted(source_ids):
        row = db["facts"][key]
        if not row["source"].strip():
            issues.append("缺来源 " + key)
        for other in row.get("depends", []):
            if other not in db["facts"]:
                issues.append("关联编号未解析 " + key + " / " + other)
        if row.get("kind") != "requirement":
            continue
        if code in ("SRS", "IRS", "SSS"):
            if not row.get("method"):
                issues.append("缺合格性方法 " + key)
            if not (row.get("parent") or row.get("derived_from")):
                issues.append("缺上级或派生依据 " + key)
        report["trace"][key] = {
            k: row.get(k) for k in ("parent", "derived_from", "method")
        }
    for key in plan.get("required_ids", []):
        if key not in source_ids:
            issues.append("分配项未覆盖 " + key)
    if code == "STR" and not any(
        db["facts"][i].get("kind") == "result" and db["facts"][i].get("evidence")
        for i in source_ids
    ):
        issues.append("未找到实测依据")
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
    report["conclusion"] = (
        "需处理" if issues else "自动初检无明确异常，仍需逐条复核及目视排版审查"
    )
    return report


if __name__ == "__main__":
    p = argparse.ArgumentParser(description=__doc__)
    for name in ["code", "dbfile", "planfile", "docx", "pdf"]:
        p.add_argument(name)
    p.add_argument("--pack", default=PACK)
    print(json.dumps(verify(**vars(p.parse_args())), ensure_ascii=False, indent=2))
