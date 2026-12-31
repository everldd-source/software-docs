"""Command line companion to software-docs. All outputs go to explicit local paths."""

import argparse
import json
from pathlib import Path

from clauses import header
from docx import Document
from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph
from forms import (
    NS,
    PENDING,
    digest,
    export_form,
    import_form,
    library,
    read,
    write,
    xml_parts,
)
from rules import PACK, audit, blocks, draft, guide, impact, inspect_doc, merge, outline
from word import generate, sample_styles


def text(path):
    return Path(path).read_text(encoding="utf-8-sig")


def create(path, data):
    with Path(path).open("x", encoding="utf-8") as stream:
        stream.write(data)


def view(path, keys):
    """Extract plain paragraphs by bookmark. Unknown regions are never overwritten."""
    doc = Document(path)
    names = {"SD" + digest(k)[:28]: k for k in keys}
    sections, notes = {}, []
    current = None
    for name, root in xml_parts(path):
        if root.xpath(PENDING, namespaces=NS):
            raise ValueError("先核对修订副本")
        if name == "word/comments.xml":
            notes.extend("".join(e.itertext()) for e in root)
    for node in doc._element.body:
        if node.tag == qn("w:p"):
            p = Paragraph(node, doc)
            marks = [
                names[x.get(qn("w:name"))]
                for x in node.xpath(".//w:bookmarkStart")
                if x.get(qn("w:name")) in names
            ]
            if marks:
                if len(marks) != 1 or marks[0] in sections:
                    raise ValueError("正文定位不唯一")
                current = marks[0]
                sections[current] = [p.text, []]
            elif current:
                if node.xpath(
                    ".//w:drawing|.//w:fldChar|.//w:object|.//w:sdt|.//w:hyperlink"
                ):
                    sections[current][1].append(None)
                elif p.text:
                    sections[current][1].append(p.text)
        elif current and node.tag == qn("w:tbl"):
            t = Table(node, doc)
            sections[current][1].append([[c.text for c in row.cells] for row in t.rows])
    return sections, notes


def recover(md, original, edited, out):
    source = blocks(text(md))
    a, _ = view(original, source)
    b, notes = view(edited, source)
    if list(a) != list(source) or list(b) != list(a):
        raise ValueError("标题定位变化，保留原稿，按对应关系人工复核")
    pending = []
    for key, (title, values) in a.items():
        head, *body = source[key].splitlines()
        if any(not isinstance(v, str) for v in values + b[key][1]):
            pending.append(key)
            continue
        if [x for x in body if x.strip()] != values or not head.endswith(" " + title):
            raise ValueError("原 Word 与 Markdown 基线不匹配 " + key)
        if title != b[key][0] or any("<!-- block:" in s for s in b[key][1]):
            pending.append(key)
        elif values != b[key][1]:
            source[key] = head + "\n\n" + "\n\n".join(b[key][1])
    create(
        out,
        header(text(md))
        + "\n\n".join(f"<!-- block:{k} -->\n{v}" for k, v in source.items())
        + "\n",
    )
    return {
        "review_original_objects": pending,
        "comments": notes,
        "scope": "仅正文纯文本，样式、页眉页脚和复杂对象另核",
    }


def validate_plan(p, db):
    if any(p[k] != db[k] for k in ("client", "project", "version")):
        raise ValueError("计划与资料归属或版本不符")
    missing = set()
    pending = []
    for k, refs in p["links"].items():
        if not isinstance(refs, list):
            raise TypeError("来源编号应为列表 " + k)
        for ref in refs:
            row = db["facts"].get(ref)
            if not row:
                missing.add(ref)
            elif (
                row["status"] != "已确认"
                or row.get("conflict")
                or (row.get("kind") == "result" and not row.get("evidence"))
            ):
                pending.append(ref)
    if missing:
        raise ValueError("来源未授权或不存在 " + str(missing))
    return sorted(set(pending))


def pdf_check(path):
    import pymupdf as pdf

    pages = []
    with pdf.open(path) as doc:
        for page in doc:
            content = page.get_text()
            pages.append(
                {
                    "number": page.number + 1,
                    "length": len(content.strip()),
                    "wide": page.rect.width > page.rect.height,
                    "flags": [
                        s
                        for s in ("错误!", "错误！", "Error!", "【待", "�")
                        if s in content
                    ],
                    "overflow": sum(
                        not page.rect.contains(pdf.Rect(b[:4]))
                        for b in page.get_text("blocks")
                    ),
                }
            )
    return pages


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--pack", default=PACK)
    subs = parser.add_subparsers(dest="command", required=True)
    for cmd, fields in {
        "catalog": "",
        "guide": "code",
        "form": "db out",
        "sync": "db form",
        "draft": "code db plan out",
        "impact": "before after plans+",
        "merge": "old human fresh out",
        "recover": "md original edited out",
        "styles": "source out",
        "word": "md meta out",
        "audit": "code plan source",
        "inspect": "source",
        "pdf": "source",
        "compare": "original edited",
    }.items():
        sp = subs.add_parser(cmd)
        for field in fields.split():
            sp.add_argument(
                field.rstrip("+"), **({"nargs": "+"} if field.endswith("+") else {})
            )
        if cmd == "guide":
            sp.add_argument("plan", nargs="?")
        if cmd == "sync":
            sp.add_argument("--apply", action="store_true")
        if cmd == "form":
            sp.add_argument("--mode", choices=["简洁", "详细", "增量"], default="详细")
        if cmd == "word":
            sp.add_argument("--layout")
            sp.add_argument("--template")
    a = parser.parse_args()
    cmd = a.command
    if cmd == "guide":
        return guide(a.code, read(a.plan) if a.plan else {}, a.pack)
    if cmd == "catalog":
        pack = read(a.pack)
        return {
            code: [*spec["ref"], len(outline(code, {}, a.pack)), spec["check"]]
            for code, spec in pack["documents"].items()
        }
    if cmd == "form":
        return export_form(a.db, a.out, a.mode)
    if cmd == "sync":
        return import_form(a.db, a.form, a.apply)
    if cmd == "impact":
        return impact(a.before, a.after, a.plans)
    if cmd == "draft":
        plan = read(a.plan)
        pending = validate_plan(plan, library(a.db))
        md = draft(a.code, plan, a.pack)
        create(a.out, md)
        return {"pending_sources": pending, "placeholders": md.count("【待补】")}
    if cmd == "merge":
        data, conflicts = merge(*map(text, [a.old, a.human, a.fresh]))
        create(a.out, data)
        return {
            "conflicts": conflicts,
            "status": "待核实" if conflicts else "已合并候选稿",
        }
    if cmd == "recover":
        return recover(a.md, a.original, a.edited, a.out)
    if cmd == "styles":
        write(a.out, sample_styles(a.source))
    if cmd == "word":
        generate(a.md, read(a.meta), a.out, a.layout, a.template)
    if cmd == "inspect":
        return inspect_doc(a.source)
    if cmd == "compare":
        x, y = map(inspect_doc, (a.original, a.edited))
        return {
            "body_tables_media_equal": x["body_digest"] == y["body_digest"],
            "heading_equal": x["headings"] == y["headings"],
            "check": y["issues"],
        }
    if cmd == "pdf":
        return pdf_check(a.source)
    if cmd == "audit":
        return audit(a.code, read(a.plan), a.source, a.pack)
    return {"output": a.out}


if __name__ == "__main__":
    print(json.dumps(main(), ensure_ascii=False, indent=2))
