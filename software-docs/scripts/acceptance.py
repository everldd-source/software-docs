"""Read an independent project baseline and inspect released Word/PDF pairs."""

import argparse
import json
import re
from collections import Counter
from pathlib import Path

import pymupdf
from baseline import local, nonempty, registry, require, sha, verify_inputs
from check import verify
from docx import Document
from docx.oxml.ns import qn
from flow import bind_fields, view
from forms import read
from objects import observed
from rules import PACK, blocks, draft, outline
from semantics import audit_prose, statements
from sources import inventory


def document_values(model, results):
    values = {}
    for kind in ("requirements", "designs", "interfaces", "cases"):
        for uid, row in registry(model.get(kind, []), kind).items():
            fields = {k: v for k, v in row.items() if isinstance(v, (int, float, str))}
            for step in row.get("steps", []):
                seq = str(step["step"])
                for key, v in step.items():
                    fields[f"{seq}.{key}"] = v
                fields[seq + ".actual"] = results[uid + "/" + seq]
            values[uid] = fields
    return values


def match_binding(sections, rule, values):
    """Key columns must select a single row across all tables in this block."""
    uid, field, block = (rule[key] for key in ("object", "field", "block"))
    label = f"{block} {uid}.{field}"
    require(block in sections, label + " 缺章节")
    title, items = sections[block]
    value = str(values[uid][field])
    if "row" in rule:
        key = rule["row"]
        column = rule["column"]
        require(
            isinstance(key, dict) and key and column not in key, label + " 定位键无效"
        )
        hits = []
        for table in items:
            if not isinstance(table, list) or not table:
                continue
            head = table[0]
            if not (key.keys() | {column}) <= set(head):
                continue
            require(len(head) == len(set(head)), label + " 重复列名")
            for cells in table[1:]:
                row = dict(zip(head, cells, strict=True))
                if all(row[k] == str(v) for k, v in key.items()):
                    hits.append(row[column])
        require(len(hits) == 1 and hits[0] == value, label + " 缺行、重行或值不一致")
    else:
        prefix = rule.get("prefix", "")
        suffix = rule.get("suffix", "")
        if rule.get("title"):
            items = [title]
        require(
            nonempty(value)
            and sum(isinstance(s, str) and s == prefix + value + suffix for s in items)
            == 1,
            label + " 陈述或判据不一致",
        )


def compare_body(code, plan, db, pack, sections, errors, pending):
    """Compare within bookmarks, preserving table boundaries and repeated cells."""
    counts = Counter()
    md = draft(code, bind_fields(plan, db), pack)
    for key, chunk in blocks(md).items():
        if key not in sections:
            errors.append("章节未定位 " + key)
            continue
        heading, *lines = chunk.splitlines()
        chapter = heading.split()[1].split(".")[0]
        expected = []
        rows = []
        for line in lines + [""]:
            if line.startswith("|") and line.endswith("|"):
                if not re.fullmatch(r"[| :\-]+", line):
                    rows.append([s.strip() for s in line[1:-1].split("|")])
                continue
            if rows:
                expected.append(rows)
                rows = []
            if not line.strip():
                continue
            if line.startswith(("图题 ", "表题 ")):
                counts[chapter, line[0]] += 1
                expected.append(
                    f"{line[0]}{chapter}-{counts[chapter, line[0]]}　{line[3:]}"
                )
            elif line.startswith("![") or "[[" in line or line in ("[横向]", "[纵向]"):
                pending.append(code + " " + key + " 含图、域或分节，核对原件")
                break
            else:
                expected.append(line)
        else:
            if expected != sections[key][1]:
                errors.append("正文或表格与基线不同 " + key)


def native_layout(path, pdf, order):
    """Specific to the built-in layout. Customer templates have separate policies."""
    doc = Document(path)
    errors = []
    toc = [p.text for p in doc.paragraphs if p.style.name.lower().startswith("toc ")]
    if len(toc) != len(order) or not doc._element.xpath(
        ".//w:instrText[contains(.,'TOC ')]"
    ):
        errors.append("目录域或条目不完整")
    for i, sec in enumerate(doc.sections):
        node = sec._sectPr.find(qn("w:pgNumType"))
        fmt = "lowerRoman" if i == 0 else "decimal"
        if (
            node is None
            or node.get(qn("w:fmt"), "decimal") != fmt
            or (i == 1 and node.get(qn("w:start")) != "1")
        ):
            errors.append(f"第{i + 1}节页码格式或起始值异常")
        footers = [sec.footer]
        if sec.different_first_page_header_footer:
            footers.append(sec.first_page_footer)
        for footer in footers:
            if not any(
                re.match(r"\s*PAGE\b", s)
                for s in footer._element.xpath(".//w:instrText/text()")
            ):
                errors.append(f"第{i + 1}节缺原生页码域")
    if len(doc.sections) < 2:
        errors.append("缺正文分节")
    for n, table in enumerate(doc.tables, 1):
        flags = table.rows[0]._tr.xpath("./w:trPr/w:tblHeader")
        if not flags or flags[0].get(qn("w:val")) in ("0", "false", "off"):
            errors.append(f"第{n}表未设重复表头")
    with pymupdf.open(pdf) as d:
        pages = {}
        for page in d:
            w, h = page.rect.width, page.rect.height
            num = page.get_text(clip=(0, h - 67, w, h)).strip()
            text = page.get_text(clip=(0, 65, w, h - 67))
            if re.fullmatch("[ivxlcdm]+", num) and not text.strip():
                errors.append(f"前置页仅有页眉页脚 {num}")
            if num.isdecimal():
                if int(num) != len(pages) + 1 or not text.strip():
                    errors.append(f"正文页异常 {num}")
                pages[num] = re.sub(r"\s+", "", text)
        for entry, (number, key, title, _) in zip(toc, order):
            text, _, num = entry.rpartition("\t")
            expected = re.sub(r"\s+", "", number + title)
            if re.sub(r"\s+", "", text) != expected or expected not in pages.get(
                num, ""
            ):
                errors.append("目录落页不匹配 " + key)
    return errors


def binding_key(rule):
    return (
        rule["document"],
        rule["block"],
        rule["object"],
        rule["field"],
        tuple(sorted((k, str(v)) for k, v in rule.get("row", {}).items())),
        "@title" if rule.get("title") else rule.get("column", ""),
    )


def validate_locations(model, ledger):
    """Check the allocation independently of the Word authoring plan."""
    wanted = set(model["documents"])
    actual = Counter(map(binding_key, model["bindings"]))
    require(all(n == 1 for n in actual.values()), "字段位置重复")
    required = ledger.get("required_locations")
    if required is None:
        require(len(wanted) < 20, "全套核查缺独立字段位置清单")
        return
    expected = Counter(
        (
            doc,
            block,
            uid,
            field,
            tuple(sorted((k, str(v)) for k, v in row.items())),
            column,
        )
        for doc, block, uid, field, row, column in required
    )
    require(all(n == 1 for n in expected.values()), "预期位置重复")
    if actual != expected:
        raise ValueError(
            f"字段位置与台账不符，缺少 {list(expected - actual)[:3]}，多出 {list(actual - expected)[:3]}"
        )
    shared = {}
    for doc, _, uid, *_ in actual:
        shared.setdefault(uid, set()).add(doc)
    linked = {doc for docs in shared.values() if len(docs) > 1 for doc in docs}
    if len(wanted) > 1:
        require(linked == wanted, "缺跨册对象 " + str(sorted(wanted - linked)))


def batch(manifest_path, pack=PACK):
    path = Path(manifest_path)
    root = path.resolve().parent
    stamp = sha(path)
    manifest = read(path)
    model, relations, results = verify_inputs(root, manifest)
    files = manifest["files"]
    db = local(root, files["facts"]["path"])
    facts = read(db)
    require(
        all(facts[k] == manifest[k] for k in ("client", "project", "version")),
        "事实库归属错误",
    )
    wanted = model["documents"]
    docs = manifest["documents"]
    require(
        wanted and len(wanted) == len(set(wanted)) and set(wanted) == docs.keys(),
        "交付文种不完整或重复",
    )
    require(nonempty(manifest.get("batch")), "缺批次编号")
    ledger = read(local(root, files["ledger"]["path"]))
    validate_locations(model, ledger)
    values = document_values(model, results)
    bound = set()
    verified = set()
    prose = {}
    policies = ledger.get("semantics", [])
    objects = ledger.get("objects", {})
    native = ledger.get("unmarked", {})
    if native:
        require(
            set(native) == set(wanted) and all(native.values()), "无标记对象清单缺失"
        )
    if objects:
        require(set(objects) == set(wanted), "人工对象预期文种缺失")
    issues = []
    pending = []
    reports = {}
    locations = {}
    active = {}
    for code in wanted:
        ref = docs[code]
        planfile = local(root, files[ref["plan"]]["path"])
        plan = read(planfile)
        active[code] = set(plan["links"]) - set(plan.get("cut", {}))
        docx, pdf = (local(root, ref[k]) for k in ("docx", "pdf"))
        before = [sha(docx), sha(pdf)]
        if "sha256" in ref:
            require(
                ref["sha256"] == dict(zip(("docx", "pdf"), before)),
                code + " 交付物与已登记版本不同",
            )
        report = verify(code, db, planfile, docx, pdf, pack)
        errors = report["issues"]
        order = outline(code, plan, pack)
        sections, _ = view(docx, [key for _, key, _, _ in order], captions=True)
        compare_body(code, plan, facts, pack, sections, errors, pending)
        if policies:
            prose[code] = list(statements(docx, plan["links"]))
        if objects:
            scope = "/".join((manifest["project"], manifest["client"], code))
            if observed(Document(docx), scope) != objects[code]:
                errors.append("人工对象或媒体与已确认稿不一致")
        if native:
            from attachments import confirm

            confirm(docx, Document(docx), native[code], errors)
        if ref["layout"] == "native":
            errors.extend(native_layout(docx, pdf, order))
        elif ref["layout"] == "customer":
            pending.append(code + " 客户模板格式待核")
        else:
            errors.append("未知排版策略")
        for rule in model["bindings"]:
            if rule["document"] != code:
                continue
            try:
                require(
                    rule["block"] in active[code], rule["block"] + " 绑定被剪裁或无来源"
                )
                match_binding(sections, rule, values)
                verified.add(binding_key(rule))
                bound.add((code, rule["object"], rule["field"]))
                locations.setdefault(rule["object"], []).append(
                    [code, rule["block"], rule["field"]]
                )
            except ValueError as exc:
                errors.append(str(exc))
        for key in ("check_sources", "hidden_check", "check_exceptions"):
            if report.get(key):
                pending.append(f"{code} {key} {report[key]}")
        issues.extend(code + " " + e for e in errors)
        reports[code] = {
            "sha256": dict(zip(("docx", "pdf"), before)),
            "stamp": report["stamp"],
            "pages": len(report["pages"]),
            "sections": len(order),
            "issues": errors,
        }
    require(
        all(r["document"] in docs for r in model["bindings"]), "存在未交付文种的绑定"
    )
    for kind in ("requirements", "designs", "interfaces", "cases"):
        targets = model["coverage"].get(kind, {})
        for row in model.get(kind, []):
            uid = row["id"]
            require(targets, kind + " 缺必核字段配置")
            for code, fields in targets.items():
                require(code in docs and fields, kind + " 绑定目标不完整")
                for field in fields:
                    expanded = [field]
                    if field.startswith("*."):
                        require(kind == "cases", "通配字段仅适用于步骤")
                        expanded = [str(s["step"]) + field[1:] for s in row["steps"]]
                    for f in expanded:
                        if (code, uid, f) not in bound:
                            issues.append(f"{code} 缺有效绑定 {uid}.{f}")
    if ledger.get("required_locations") is not None:
        for code in wanted:
            hits = [
                r
                for r in model["bindings"]
                if r["document"] == code and binding_key(r) in verified
            ]
            reports[code]["fields"] = len(hits)
            reports[code]["trace"] = {
                uid: (
                    [uid] if uid in relations["forward"] else relations["reverse"][uid]
                )
                for uid in sorted({r["object"] for r in hits})
            }
    code_map = model.get("code", [])
    sources = inventory(root, sorted({row["file"] for row in code_map}))
    for item in code_map:
        name = item["file"]
        require(
            name in model["baseline"]
            and sources[name]["sha256"] == model["baseline"][name],
            "源码未纳入基线 " + name,
        )
        if sources[name]["partial"]:
            pending.append(name + " 源码识别不完整")
        if item.get("symbol") and item["symbol"] not in sources[name]["symbols"]:
            issues.append("源码定位未解析 " + name + " " + item["symbol"])
        for point in item["sections"]:
            code, _, key = point.partition("/")
            if key not in active.get(code, set()):
                issues.append("源码关联章节不存在 " + point)
    findings, conflicts, review = audit_prose(policies, prose, results)
    issues.extend(conflicts)
    pending.extend(review)
    reading = {}
    if "open_review" in files or "reading_source" in manifest:
        from reading import collect, evaluate

        source_key = manifest["reading_source"]
        require(source_key in files and "open_review" in files, "缺少开放语义核对材料")
        packet = collect(
            root,
            local(root, files[source_key]["path"]),
            documents=[row["docx"] for row in docs.values()],
        )
        reading = evaluate(packet, read(local(root, files["open_review"]["path"])))
        for conflict in reading["conflicts"]:
            issues.append("语义冲突 " + conflict["topic"] + " " + conflict["scope"])
        if (
            reading["pending"]
            or reading["unread"]
            or reading["unchecked_sources"]
            or reading["unlinked_documents"]
            or not reading["linked_sources"]
        ):
            pending.append("开放语义存在待核或未覆盖内容")
    verify_inputs(root, manifest)
    require(stamp == sha(path), "批次清单发生变化")
    for code, report in reports.items():
        for ext, value in report["sha256"].items():
            require(
                value == sha(local(root, docs[code][ext])), code + " 成品检查期间变化"
            )
    return {
        "batch": manifest["batch"],
        "manifest_sha256": stamp,
        **({"semantics": findings} if policies else {}),
        **({"reading": reading} if reading else {}),
        "documents": reports,
        "relations": relations,
        "locations": locations,
        "results": results,
        "sources": sources,
        "issues": issues,
        "pending": pending,
        "status": "不通过" if issues else "待核" if pending else "自动核查无异常",
    }


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("manifest")
    parser.add_argument("--pack", default=PACK)
    args = parser.parse_args()
    try:
        report = batch(args.manifest, args.pack)
    except (ValueError, KeyError, TypeError, OSError) as exc:
        parser.exit(1, "批次无法核实 " + str(exc) + "\n")
    print(json.dumps(report, ensure_ascii=False, indent=2))
    raise SystemExit(1 if report["issues"] else 2 if report["pending"] else 0)
