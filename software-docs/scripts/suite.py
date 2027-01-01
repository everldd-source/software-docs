"""Prepare, update and inspect a set of plain-body documents without project scripts."""

import argparse
import csv
import json
from pathlib import Path
from zipfile import ZipFile

from acceptance import compare_body, native_layout
from baseline import local, require, sha
from check import check_snapshot, verify
from docx import Document
from flow import bind_fields, recover, text, validate_plan, view
from forms import digest, library, read, write
from intake import prepare, unresolved
from rules import PACK, blocks, draft, merge, outline
from word import generate


def save(path, value):
    with path.open("x", encoding="utf8") as f:
        json.dump(value, f, ensure_ascii=False, indent=2)


def locate(root, selection):
    """Turn unambiguous literal anchors into the existing intake format."""
    for uid, row in selection["extracts"].items():
        if "anchor" not in row:
            continue
        anchor = row.pop("anchor")
        lines = text(local(root, row["file"])).splitlines()
        hits = [n for n, line in enumerate(lines, 1) if anchor in line]
        require(
            anchor.strip() and len(hits) == 1, f"{uid} 定位命中 {len(hits)} 行，请核实"
        )
        lo, hi = row.pop("offset", [0, 0])
        row["lines"] = [hits[0] + lo, hits[0] + hi]
    return selection


def checked_folder(root, dest):
    require(not dest.exists(), "保留原目录，请选择新输出位置")
    require(not dest.resolve().is_relative_to(root.resolve()), "不能写入源项目")


def case_db(case, src, folder):
    db = library(folder / "facts.yaml")
    pending = unresolved(db) + check_snapshot(db, src)
    require(not pending, "先处理来源及确认项 " + str(pending))
    require(case["version"] == db["version"], "方案与取证版本不符")
    for uid, row in case.get("additional", {}).items():
        require(uid not in db["facts"], "不得覆盖原有事实 " + uid)
        require(row["kind"] in ("requirement", "result", "context"), "补充类型不符")
        require(row["status"] == "已确认" and row["value"].strip(), "未复核 " + uid)
        if row["kind"] == "result":
            require(
                sha(local(folder, row["source"])) == row["evidence"],
                "实测文件变化 " + uid,
            )
        require(row["source"].strip() and row["depends"], "缺依据 " + uid)
        for key in row["depends"]:
            require(db["facts"][key]["status"] == "已确认", "依赖未确认 " + key)
        db["facts"][uid] = dict(row, scope=db["client"])
    return db


def check_return(path):
    doc = Document(path)
    with ZipFile(path) as z:
        extra = any(
            n.startswith(("word/embeddings/", "word/media/", "word/charts/"))
            for n in z.namelist()
        )
    require(
        not extra
        and not doc._element.body.xpath(
            ".//w:drawing|.//w:object|.//w:pict|.//m:oMath|.//w:altChunk|.//w:sdt[not(.//w:docPartGallery)]"
        ),
        "复杂对象须保留原件，按专项流程处理",
    )


def reconcile(old, issued, returned, fresh, decisions):
    """Record both the signed copy and the cumulative delta from generated text."""
    a, b, c, d = map(blocks, (old, issued, returned, fresh))
    require(list(a) == list(b) == list(c) == list(d), "章节集合或顺序变化，请核对原稿")
    raw, flags = merge(old, returned, fresh)
    result = blocks(raw)
    changes = {}
    for key in a:
        if a[key] == b[key] == c[key] == d[key]:
            continue
        edited = c[key] != b[key]
        changed = d[key] != a[key]
        both = changed and (edited or c[key] != a[key]) and c[key] != d[key]
        revert = edited and c[key] == a[key]
        risk = both or revert or key in flags
        decision = decisions.get(key)
        if decision is not None:
            require(
                decision["reason"].strip() and decision["body"].strip(),
                "缺少裁定正文或理由 " + key,
            )
            result[key] = d[key].splitlines()[0] + "\n\n" + decision["body"]
        changes[key] = {
            "old": a[key],
            "issued": b[key],
            "returned": c[key],
            "fresh": d[key],
            "edited": edited,
            "changed": changed,
            "conflict": risk,
            "decision": decision,
            "pending": risk and decision is None,
            "candidate": result[key],
        }
    require(set(decisions) <= changes.keys(), "裁定项不对应本轮变动")
    return result, changes


def previous_run(prev, returns, codes, db):
    receipt = read(prev / "review.json")
    require(
        receipt["status"] == "已复核" and receipt["notes"].strip(), "上轮未完成复核"
    )
    manifest = prev / "audit.json"
    require(sha(manifest) == receipt["audit"], "上轮审查记录变化")
    record = read(manifest)
    require(not record["issues"], "上版有未决项")
    for name, checksum in record["hashes"].items():
        require(sha(local(prev, name)) == checksum, "上轮文件变化 " + name)
    before = read(prev / "facts.yaml")
    require(db["intake"]["previous"] == digest(before), "旧版与确认批次不符")
    require(set(codes) == set(record["books"]), "文种变更须单独核对")
    require(
        {p.name for p in returns.iterdir() if p.suffix.lower() == ".docx"}
        == {k + ".docx" for k in codes},
        "请按上轮册名提供完整回传副本",
    )


def build(src, folder, dest, prev=None, returns=None):
    checked_folder(src, dest)
    case = read(folder / "case.yaml")
    db = case_db(case, src, folder)
    codes = case["books"]
    catalog = read(PACK)["documents"]
    require(codes and set(codes) <= catalog.keys(), "未知或缺少文种")
    require(set(case.get("decisions", {})) <= set(codes), "裁定的文种不符")
    require(
        bool(prev) == bool(returns) == bool(db["intake"]["previous"]),
        "换版需上版和回传目录",
    )
    if prev:
        previous_run(prev, returns, codes, db)
    dest.mkdir(parents=True)
    write(dest / "facts.yaml", read(folder / "facts.yaml"))
    write(dest / "db.yaml", db)
    write(dest / "case.yaml", case)
    records, plans, pending = {}, {}, []
    for code in codes:
        pl = read(folder / (code + ".yaml"))
        for field in ("project", "client", "version"):
            require(pl.get(field, db[field]) == db[field], "方案归属不符 " + code)
            pl[field] = db[field]
        require(not validate_plan(pl, db), "存在未确认引用 " + code)
        md = draft(code, bind_fields(pl, db))
        auto = blocks(md)
        require(
            set(pl["body"]) <= auto.keys() and set(pl["links"]) <= auto.keys(),
            "章节键失配 " + code,
        )
        require("【待补】" not in md, "正文未齐 " + code)
        (dest / (code + ".auto.md")).write_text(md, encoding="utf8")
        record = {}
        if prev:
            doc = code + ".docx"
            returned = local(returns, doc)
            check_return(returned)
            path = dest / (code + ".returned.md")
            previous = prev / (code + ".md")
            notes = recover(previous, prev / "word" / doc, returned, path)
            require(
                not any(v for k, v in notes.items() if k != "scope"),
                "退稿含待核对象或批注 " + code,
            )
            selected, changes = reconcile(
                text(prev / (code + ".auto.md")),
                text(previous),
                text(path),
                md,
                case.get("decisions", {}).get(code, {}),
            )
            record = {
                "returned": sha(returned),
                "previous": sha(prev / "audit.json"),
                "changes": changes,
            }
            for key, item in changes.items():
                if item["pending"]:
                    pending.append(code + "/" + key)
                if selected[key] != auto[key]:
                    pl["body"][key] = selected[key].partition("\n\n")[2]
            md = draft(code, bind_fields(pl, db))
            require(blocks(md) == selected, "合并正文不可无损表示，核对 " + code)
        records[code] = record
        plans[code] = (pl, md)
    save(dest / "changes.json", records)
    require(not pending, "请查 changes.json 并裁定 " + ", ".join(pending))
    docs = dest / "drafts"
    docs.mkdir()
    for code, (pl, md) in plans.items():
        write(dest / (code + ".plan.yaml"), pl)
        body = dest / (code + ".md")
        body.write_text(md, encoding="utf8")
        meta = dict(
            case["meta"],
            title=catalog[code]["ref"][3],
            version=db["version"],
            number=case["meta"]["number"] + "-" + code,
            organization=db["client"],
        )
        generate(body, meta, docs / (code + ".docx"))
    save(dest / "prepared.json", {"books": codes, "hashes": fingerprints(dest)})
    return {
        "books": list(codes),
        "next": "用 render.ps1 -Batch 从 drafts 输出到新建的 word 子目录",
    }


def fingerprints(folder):
    return {
        p.relative_to(folder).as_posix(): sha(p)
        for p in folder.rglob("*")
        if p.is_file()
    }


def review_entries(source, mapped):
    """Reconcile an independent source inventory with a later manuscript review."""
    def valid(value):
        return isinstance(value, str) and bool(value.strip())

    def locations(values):
        if not isinstance(values, list) or not values:
            return False
        for ref in values:
            if not valid(ref):
                return False
            path, _, line = ref.rpartition(":")
            if not valid(path) or not line.isdecimal() or int(line) < 1:
                return False
        return True

    require(isinstance(source, list) and source and isinstance(mapped, list), "核对独立入口清单")
    entries = {}
    for row in source:
        require(isinstance(row, dict) and valid(row.get("id")) and valid(row.get("name"))
                and locations(row.get("sources")), "入口标识、名称或来源无效")
        uid = row["id"]
        require(uid not in entries, "入口重复 " + uid)
        entries[uid] = row
    gaps = []
    for row in mapped:
        require(isinstance(row, dict) and valid(row.get("id")), "核对映射编号")
        uid = row["id"]
        original = entries.pop(uid, None)
        require(original is not None and all(row.get(k) == v for k, v in original.items()),
                "入口未知、重复或来源变化 " + uid)
        status = row.get("status")
        require(status in ("已述", "部分", "缺失", "待核", "排除") and valid(row.get("note")),
                "缺处置状态或依据 " + uid)
        require(locations(row.get("old")) or (status == "排除" and row.get("old") == []),
                "缺旧稿位置 " + uid)
        if status in ("部分", "缺失", "待核"):
            gaps.append(row)
    return {"missing": sorted(entries), "gaps": gaps}


def review_branches(rows, documents, reverse, facts):
    """Check reviewed paragraph bindings, not equivalence or completeness of prose."""
    require(isinstance(rows, list) and rows, "branches 应为非空清单")
    fields = {"id", "fact", "book", "block", "paragraph"}
    seen, results = set(), []
    for i, row in enumerate(rows, 1):
        require(
            isinstance(row, dict) and set(row) == fields
            and all(isinstance(s, str) and s.strip() for s in row.values()),
            f"业务分支第 {i} 项字段不完整",
        )
        uid, code, key = row["fact"], row["book"], row["block"]
        identity = (row["id"], code, key)
        require(identity not in seen, "重复业务分支 " + "/".join(identity))
        seen.add(identity)
        issues = []
        if facts.get(uid, {}).get("value") != row["paragraph"]:
            issues.append("分支事实与约定段落不符")
        if key not in reverse.get(uid, {}).get(code, []):
            issues.append("本章未引用分支事实")
        section = documents.get(code, {}).get(key)
        if section is None:
            issues.append("未找到目标册或章节")
        elif row["paragraph"] not in section:
            issues.append("缺少对应正文段落")
        results.append({**row, "issues": issues})
    return results


def audit(src, folder):
    from discovery import discover
    from reading import collect

    bundle = read(folder / "prepared.json")
    for filename, signature in bundle["hashes"].items():
        require(sha(local(folder, filename)) == signature, "生成后发生变化 " + filename)
    db = library(folder / "db.yaml")
    case = read(folder / "case.yaml")
    codes = bundle["books"]
    issues, index, reverse, documents = [], [], {}, {}
    word = folder / "word"
    expected = {k + ext for k in codes for ext in (".docx", ".pdf")}
    require(
        {p.name for p in word.iterdir() if p.is_file()} == expected,
        "Word 与 PDF 须按册齐套，不混入其他文件",
    )
    for code in codes:
        planfile = folder / (code + ".plan.yaml")
        plan = read(planfile)
        doc = word / (code + ".docx")
        pdf = doc.with_suffix(".pdf")
        require(
            Document(doc).core_properties.identifier
            == Document(folder / "drafts" / doc.name).core_properties.identifier,
            "渲染文档身份不符 " + code,
        )
        report = verify(code, folder / "db.yaml", planfile, doc, pdf, sources=src)
        order = outline(code, plan)
        sections, comments = view(
            doc, [k for _, k, _, _ in order], captions=True,
            body_paragraphs=documents.setdefault(code, {}) if "branches" in case else None,
        )
        errors = report["issues"]
        compare_body(code, plan, db, PACK, sections, errors, errors)
        errors.extend(native_layout(doc, pdf, order))
        if comments or report["pending_facts"] or report.get("hidden_check"):
            errors.append("含批注、未决资料或隐藏内容，请复核")
        for row in report["coverage"]:
            for uid in row["sources"]:
                fact = db["facts"][uid]
                require(row["block"] in report["reverse"][uid], "反查失败 " + uid)
                reverse.setdefault(uid, {}).setdefault(code, []).append(row["block"])
                index.append(
                    [
                        db["version"],
                        code,
                        row["section"],
                        row["block"],
                        uid,
                        fact["source"],
                        fact.get("origin", {}).get("sha256", fact.get("evidence", "")),
                    ]
                )
        issues.extend(code + " " + s for s in errors)
        save(folder / (code + ".audit.json"), report)
    branch_report = None
    if "branches" in case:
        branch_report = review_branches(case["branches"], documents, reverse, db["facts"])
        for row in branch_report:
            for reason in row["issues"]:
                issues.append("{id} {book}/{block} {fact} ".format(**row) + reason)
    for uid, required in case.get("coverage", {}).items():
        missing = set(required) - reverse.get(uid, {}).keys()
        if missing:
            issues.append(uid + " 缺引用 " + ",".join(sorted(missing)))
    with (folder / "index.csv").open("x", encoding="utf-8-sig", newline="") as stream:
        writer = csv.writer(stream)
        writer.writerow(["版本", "册", "章", "稳定键", "事实", "来源", "摘要"])
        for row in index:
            writer.writerow(
                [
                    "'" + s if s.lstrip().startswith(("=", "+", "-", "@")) else s
                    for s in row
                ]
            )
    if len(codes) > 1:
        packet = collect(word, folder / "facts.yaml")
        save(folder / "reading.json", packet)
        save(folder / "groups.json", discover(packet))
    record = {
        "books": codes,
        "issues": issues,
        "reverse": reverse,
        "hashes": fingerprints(folder),
    }
    if branch_report is not None:
        record["branches"] = branch_report
    save(folder / "audit.json", record)
    require(not issues, "请按 audit.json 整改后另建批次 " + str(issues[:5]))
    return {
        "bindings": len(index),
        "audit": sha(folder / "audit.json"),
        "next": "核对语义、适用性、人工意见、打印版式，记录 review.json",
    }


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    commands = parser.add_subparsers(dest="action", required=True)
    entries = commands.add_parser("entries", help="独立入口清单与旧稿映射反查")
    entries.add_argument("source", type=Path)
    entries.add_argument("mapped", type=Path)
    entries.add_argument("output", type=Path)
    entries.add_argument("--expected", required=True, help="独立保存的来源清单 SHA-256")
    for name, fields in [
        ("intake", "src selection dest"),
        ("build", "src folder dest"),
        ("audit", "src folder"),
    ]:
        cmd = commands.add_parser(name)
        for field in fields.split():
            cmd.add_argument(field, type=Path)
        if name != "audit":
            cmd.add_argument("--previous", type=Path)
        if name == "build":
            cmd.add_argument("--returns", type=Path)
    args = parser.parse_args()
    if args.action == "entries":
        require(sha(args.source) == args.expected, "入口清单摘要不符")
        mapped_hash = sha(args.mapped)
        report = review_entries(read(args.source), read(args.mapped))
        require(sha(args.source) == args.expected and sha(args.mapped) == mapped_hash,
                "核查中输入发生变化")
        save(args.output, dict(report, source=args.expected, mapped=mapped_hash))
        counts = {k: len(v) for k, v in report.items()}
        require(not any(counts.values()), "入口核查尚有缺口 " + str(counts))
        return counts
    if args.action == "intake":
        picked = locate(args.src, read(args.selection))
        response = prepare(args.src, picked, args.dest, args.previous)
        write(args.dest / "selection.yaml", picked)
        return response
    if args.action == "build":
        return build(args.src, args.folder, args.dest, args.previous, args.returns)
    return audit(args.src, args.folder)


if __name__ == "__main__":
    try:
        print(json.dumps(main(), ensure_ascii=False, indent=2))
    except (ValueError, OSError, KeyError, TypeError) as exc:
        raise SystemExit("处理未完成，请保留原件并检查输入：" + str(exc)) from exc
