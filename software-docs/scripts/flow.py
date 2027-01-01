"""Command line companion to software-docs. All outputs go to explicit local paths."""

import argparse
import json
import re
from copy import deepcopy
from pathlib import Path

import table_merge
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
from lxml import etree
from objects import fingerprint, styles
from rules import (
    ID_COLUMNS,
    PACK,
    audit,
    blocks,
    draft,
    guide,
    impact,
    inspect_doc,
    keyed_table,
    merge,
    outline,
)
from sources import changed, inventory
from word import generate, sample_styles


def text(path):
    return Path(path).read_text(encoding="utf-8-sig")


def create(path, data):
    with Path(path).open("x", encoding="utf-8") as stream:
        stream.write(data)


def plain_layout(doc, table, names=None):
    """Compare the grid and formatting independently of Word's text run splits."""
    node = deepcopy(table)
    # Word caches the last automatic page boundary inside a run.
    for marker in node.xpath(".//w:r/w:lastRenderedPageBreak"):
        marker.getparent().remove(marker)
    width = len(node.xpath("./w:tblGrid/w:gridCol"))
    if not width or any(
        len(row.xpath("./w:tc")) != width for row in node.xpath("./w:tr")
    ):
        return None
    if node.xpath(
        ".//w:gridBefore|.//w:gridAfter|.//w:hMerge|.//w:fldSimple|.//w:tc[not(w:p)]"
    ):
        return None
    for run in node.xpath(".//w:r"):
        if run.xpath("./*[not(self::w:t or self::w:rPr)]"):
            return None
        for prop in run.xpath("./w:rPr/*"):
            # Word adds a script hint on Chinese input. It is not a font override.
            if prop.tag == qn("w:rFonts") and set(prop.attrib) == {qn("w:hint")}:
                continue
            if prop.tag == qn("w:b") and prop.get(qn("w:val")) == "0":
                continue
            if not (
                prop.tag == qn("w:b") and run.xpath("ancestor::w:tr/w:trPr/w:tblHeader")
            ):
                return None
        if run.xpath("ancestor::w:tr/w:trPr/w:tblHeader"):
            if names:
                if not run.xpath(
                    "./w:rPr/w:b[not(@w:val) or @w:val='1' or @w:val='true']"
                ):
                    return None
                run.getparent().remove(run)
            continue
        run.getparent().remove(run)
    try:
        if names:
            # Compare formatting by business identity, not by physical row number.
            if node.xpath(
                "./*[not(self::w:tblPr or self::w:tblGrid or self::w:tr)]"
                "|./w:tr/*[not(self::w:trPr or self::w:tc)]"
                "|.//w:tc/*[not(self::w:tcPr or self::w:p)]"
                "|.//w:p/*[not(self::w:pPr)]"
            ):
                return None
            grid = [[c.text for c in r.cells] for r in Table(table, doc).rows]
            rows = table_merge.index(grid, names)
            layout = {}
            deps = styles(doc, node)
            for key, tr in zip([None, *rows], node.xpath("./w:tr"), strict=True):
                for col, tc in zip(grid[0], tr.xpath("./w:tc"), strict=True):
                    for size in tc.xpath("./w:tcPr/w:tcW"):
                        size.getparent().remove(size)
                    layout[key, col] = fingerprint(doc, tc)
                    tr.remove(tc)
                layout[key, None] = fingerprint(doc, tr)
                node.remove(tr)
            node.remove(node.xpath("./w:tblGrid")[0])
            return fingerprint(doc, node), deps, layout
        return fingerprint(doc, node), styles(doc, node)
    except ValueError:
        # Unsupported dependencies require the original, never a text fallback.
        return None


def matching_layout(before, after):
    if not before or not after or before[:2] != after[:2]:
        return False
    cells = before[2]
    patterns = {(k is None, col is None, v) for (k, col), v in cells.items()}
    for (k, col), v in after[2].items():
        if (k, col) in cells:
            if cells[k, col] != v:
                return False
        elif (k is None, col is None, v) not in patterns:
            return False
    return True


def view(
    path, keys, *, simple_tables=False, captions=False, layouts=None, table_keys=None,
    body_paragraphs=None,
):
    """Extract plain paragraphs by bookmark. Unknown regions are never overwritten."""
    doc = Document(path)
    names = {"SD" + digest(k)[:28]: k for k in keys}
    sections, notes = {}, []
    current = None
    for name, root in xml_parts(path):
        if root.xpath(
            PENDING + "|.//*[contains(local-name(),'PrChange')]", namespaces=NS
        ):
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
                if body_paragraphs is not None:
                    body_paragraphs[current] = []
            elif current:
                if simple_tables and node.xpath(".//m:oMath|.//w:pict"):
                    sections[current][1].append(None)
                elif captions and p.style.name == "Caption":
                    # Word may serialize STYLEREF as a simple field on the second save.
                    # Paragraph.text skips its cached chapter number.
                    caption = (
                        "".join(node.xpath(".//w:t/text()"))
                        if node.xpath("./w:fldSimple")
                        else p.text
                    )
                    if simple_tables and "SEQ 表" in "".join(
                        node.xpath(".//w:instrText/text()")
                    ):
                        caption = re.sub(r"^表[0-9]*-[0-9]*　", "表题 ", caption)
                    sections[current][1].append(caption)
                elif node.xpath(
                    ".//w:drawing|.//w:fldChar|.//w:object|.//w:sdt|.//w:hyperlink"
                ):
                    sections[current][1].append(None)
                elif p.text:
                    sections[current][1].append(p.text)
                    if body_paragraphs is not None and p.style.name == "SD Body":
                        body_paragraphs[current].append(p.text)
        elif current and node.tag == qn("w:tbl"):
            if simple_tables and node.xpath(
                ".//w:vMerge|.//w:gridSpan|.//w:tbl|.//w:drawing|.//w:object|.//w:fldChar|.//w:sdt|.//w:hyperlink|.//w:tc[w:p[2]]|.//m:oMath|.//w:pict"
            ):
                sections[current][1].append(None)
                continue
            first = "".join(node.xpath("./w:tr[1]/w:tc[1]//w:t/text()"))
            columns = (table_keys or {}).get(current)
            if layouts is not None and (columns or first not in ID_COLUMNS):
                layouts[current] = plain_layout(doc, node, columns)
                if layouts[current] is None:
                    sections[current][1].append(None)
                    continue
            t = Table(node, doc)
            sections[current][1].append([[c.text for c in row.cells] for row in t.rows])
    return sections, notes


def unchanged_category_table(block, values):
    """Recognize a single unchanged grid. Repeated labels are never row keys."""
    lines = block.splitlines()[1:]
    places = [i for i, s in enumerate(lines) if s.startswith("|") and s.endswith("|")]
    if len(places) < 3 or places != list(range(places[0], places[-1] + 1)):
        return False
    start, end = places[0], places[-1] + 1
    grid = []
    for i, line in enumerate(lines[start:end]):
        row = [v.strip() for v in line[1:-1].split("|")]
        if re.fullmatch(r"[| :\-]+", line):
            if (
                i != 1
                or len(row) != len(grid[0])
                or not all(re.fullmatch(r":?-{3,}:?", cell) for cell in row)
            ):
                return False
            continue
        grid.append(row)
    if len(grid) < 3:
        return False
    header = grid[0]
    labels = [row[0] for row in grid[1:]]
    return (
        len(header) > 1
        and all(header)
        and len(set(header)) == len(header)
        and header[0] not in ID_COLUMNS
        and all(len(row) == len(header) for row in grid)
        and all(labels)
        and len(set(labels)) < len(labels)
        and values
        == [s for s in lines[:start] if s.strip()]
        + [grid]
        + [s for s in lines[end:] if s.strip()]
    )


def surrounding_format(doc, keys, key):
    """Compare visible runs and formatting even when Word rewrites caption fields."""
    marks = {"SD" + digest(k)[:28]: k for k in keys}
    current = None
    result = []
    for node in doc._element.body:
        if node.tag != qn("w:p"):
            if current == key:
                if node.tag not in (qn("w:tbl"), qn("w:sectPr")):
                    return None
                result.append(node.tag)
            continue
        for mark in node.xpath("./w:bookmarkStart/@w:name"):
            if mark in marks:
                current = marks[mark]
        if current != key:
            continue
        props = [
            etree.tostring(n, method="c14n", exclusive=True)
            for n in node.xpath("./w:pPr")
        ]
        runs = []
        for run in node.xpath(".//w:r"):
            fmt = [
                etree.tostring(n, method="c14n", exclusive=True)
                for n in run.xpath("./w:rPr")
            ]
            for part in run.xpath("./w:t|./w:br|./w:cr|./w:tab|./w:sym"):
                if part.tag == qn("w:t"):
                    value = part.text or ""
                    if runs and runs[-1][0] == fmt and isinstance(runs[-1][1], str):
                        runs[-1][1] += value
                        continue
                else:
                    value = etree.tostring(part, method="c14n", exclusive=True)
                runs.append([fmt, value])
        result.append((props, runs, styles(doc, node)))
    return result


def recover_table(block, original, edited):
    parsed = keyed_table(block)
    if not parsed or len(original) != len(edited):
        return None
    lines, header, by_id = parsed
    before = [v for v in original if isinstance(v, list)]
    after = [v for v in edited if isinstance(v, list)]
    if len(before) != 1 or len(after) != 1 or any(v is None for v in original + edited):
        return None
    outside = [s for s in lines[1:] if s.strip() and not s.startswith("|")]
    # Match the caption text in its own block. Word assigns the displayed number.
    original_text = [v for v in original if isinstance(v, str)]
    if original_text != [v for v in edited if isinstance(v, str)]:
        return None
    if outside != original_text:
        return None
    if original.index(before[0]) != edited.index(after[0]):
        return None
    if (
        not after[0]
        or before[0] != [header] + [r for _, r in by_id.values()]
        or after[0][0] != header
    ):
        return None
    if [row[0] for row in after[0][1:]] != list(by_id):
        return None
    for row in after[0][1:]:
        if len(row) != len(header) or any(
            re.search(r"[|\n\r]|<!--|\[\[|\{\{", c) or c != c.strip() for c in row
        ):
            return None
        i, prev = by_id[row[0]]
        if row != prev:
            lines[i] = "|" + "|".join(row) + "|"
    return "\n".join(lines)


def recover(md, original, edited, out, *, table_keys=None):
    # Here the comparison is within one issued version, unlike a three-way
    # upgrade. A customer may edit the copy but must not replace its identity.
    def identity(path):
        meta = Document(path).core_properties
        return meta.identifier, meta.subject, meta.title, meta.category, meta.version

    if identity(original) != identity(edited):
        raise ValueError("回传稿与导出稿身份不一致，请核对客户、版本和原件")
    source = blocks(text(md))
    if table_keys is not None:
        table_merge.validate_keys(table_keys, source)
    old_layout, new_layout = {}, {}
    a, _ = view(
        original,
        source,
        simple_tables=True,
        captions=True,
        layouts=old_layout,
        table_keys=table_keys,
    )
    b, notes = view(
        edited,
        source,
        simple_tables=True,
        captions=True,
        layouts=new_layout,
        table_keys=table_keys,
    )
    if list(a) != list(source) or list(b) != list(a):
        raise ValueError("标题定位变化，保留原稿，按对应关系人工复核")
    pending = []
    unresolved = []
    originals = None
    for key, (title, values) in a.items():
        head, *body = source[key].splitlines()
        if table_keys and key in table_keys:
            if (
                title != b[key][0]
                or not head.endswith(" " + title)
                or not matching_layout(old_layout.get(key), new_layout.get(key))
            ):
                raise ValueError(f"{key} 请复核标题、业务键及平表格式，保留原稿")
            source[key] = table_merge.recover_grid(
                source[key], values, b[key][1], table_keys[key]
            )
            continue
        if any(not isinstance(v, str) for v in values + b[key][1]):
            if (
                a[key] == b[key]
                and head.endswith(" " + title)
                and old_layout.get(key) is not None
                and old_layout[key] == new_layout.get(key)
                and unchanged_category_table(source[key], values)
            ):
                if originals is None:
                    originals = Document(original), Document(edited)
                before, after = (
                    surrounding_format(doc, source, key) for doc in originals
                )
                if before and before == after:
                    continue
            update = (
                recover_table(source[key], values, b[key][1])
                if title == b[key][0]
                and head.endswith(" " + title)
                and old_layout.get(key) == new_layout.get(key)
                else None
            )
            if update is None:
                pending.append(key)
                if any(s.startswith("|") for s in body):
                    unresolved.append(key)
            else:
                source[key] = update
            continue
        if [x for x in body if x.strip()] != values or not head.endswith(" " + title):
            raise ValueError("原 Word 与 Markdown 基线不匹配 " + key)
        if title != b[key][0] or (
            values != b[key][1]
            and any(
                re.search(
                    r"<!--|\[\[|\{\{|^([|#]|!\[|表题 |图题 |\[横向\]|\[纵向\])|[\r\n]",
                    s,
                )
                or s != s.strip()
                for s in b[key][1]
            )
        ):
            pending.append(key)
        elif values != b[key][1]:
            source[key] = head + "\n\n" + "\n\n".join(b[key][1])
    create(
        out,
        (table_merge.marker(table_keys) if table_keys else "")
        + header(text(md))
        + (
            "<!-- review-original:" + ",".join(unresolved) + " -->\n"
            if unresolved
            else ""
        )
        + "\n\n".join(f"<!-- block:{k} -->\n{v}" for k, v in source.items())
        + "\n",
    )
    return {
        "review_original_objects": pending,
        "managed_objects": sorted(
            {
                tag
                for path in (original, edited)
                for tag in Document(path)._element.xpath(
                    ".//w:sdtPr/w:tag[starts-with(@w:val,'SDOBJ/')]/@w:val"
                )
            }
        ),
        "unmanaged_controls": any(
            Document(path)._element.body.xpath(
                "./w:sdt[not(w:sdtPr/w:tag[starts-with(@w:val,'SDOBJ/')])]"
            )
            for path in (original, edited)
        ),
        "comments": notes,
        "scope": "指定业务键的平表须核对四稿，列宽随模板重排"
        if table_keys
        else "正文纯文本和首列唯一且稳定的单张平表，样式、页眉页脚及复杂对象另核",
    }


def bind_fields(plan, db):
    """Only confirmed scalar text explicitly linked to the block may be substituted."""
    body = {}
    for key, text_value in plan.get("body", {}).items():

        def field(match, block=key):
            uid = match[1]
            if uid not in plan["links"].get(block, []):
                raise ValueError("字段未挂接至本章 " + uid)
            fact = db["facts"][uid]
            value = fact["value"]
            if (
                fact["status"] != "已确认"
                or fact.get("conflict")
                or not value.strip()
                or (fact.get("kind") == "result" and not fact.get("evidence"))
            ):
                raise ValueError("绑定字段未核实 " + uid)
            if re.search(r"[|\n\r]|<!--|\[\[|\{\{|!\[", value):
                raise ValueError("绑定值须为单行纯文本 " + uid)
            return value

        result = re.sub(r"\{\{fact:([a-zA-Z0-9_-]+)\}\}", field, text_value)
        if "{{fact:" in result:
            raise ValueError("字段表达式无效 " + key)
        body[key] = result
    return {**plan, "body": body}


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
        "inventory": "root files+",
        "intake": "root selection out",
        "changed": "before after mapping",
        "guide": "code",
        "form": "db out",
        "sync": "db form",
        "draft": "code db plan out",
        "impact": "before after plans+",
        "merge": "old human fresh out",
        "table-review": "old issued human fresh keys",
        "recover": "md original edited out",
        "objects": "old human fresh scope out",
        "object-list": "source",
        "positions": "old human fresh",
        "unmarked": "old human fresh out",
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
        if cmd == "intake":
            sp.add_argument("--previous")
        if cmd == "unmarked":
            sp.add_argument("--decision")
        if cmd in ("positions", "unmarked", "merge"):
            sp.add_argument("--issued")
        if cmd == "merge":
            sp.add_argument("--table-decision")
        if cmd == "recover":
            sp.add_argument("--table-keys")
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
    if cmd == "intake":
        from intake import prepare

        return prepare(Path(a.root), read(a.selection), Path(a.out), a.previous)
    if cmd == "inventory":
        return inventory(Path(a.root), a.files)
    if cmd == "changed":
        return changed(read(a.before), read(a.after), read(a.mapping)["code"])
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
        db = library(a.db)
        pending = validate_plan(plan, db)
        if "intake" in db:
            from intake import unresolved

            pending = sorted(set(pending) | set(unresolved(db)))
        md = draft(a.code, bind_fields(plan, db), a.pack)
        create(a.out, md)
        return {"pending_sources": pending, "placeholders": md.count("【待补】")}
    if cmd == "table-review":
        return table_merge.review(
            list(map(text, [a.old, a.issued, a.human, a.fresh])), read(a.keys)
        )
    if cmd == "merge":
        details = {}
        data, conflicts = merge(
            *map(text, [a.old, a.human, a.fresh]),
            issued=text(a.issued) if a.issued else None,
            decision=read(a.table_decision) if a.table_decision else None,
            details=details,
        )
        create(a.out, data)
        return {
            "conflicts": conflicts,
            "details": details,
            "status": "待核实" if conflicts else "已合并候选稿",
        }
    if cmd == "object-list":
        from attachments import inventory as object_list

        return object_list(Path(a.source))
    if cmd == "positions":
        from unmarked import proposal

        return proposal(a.old, a.human, a.fresh, issued=a.issued)
    if cmd == "unmarked":
        from unmarked import reconcile

        if not a.decision:
            return reconcile(a.old, a.human, a.fresh, a.out, issued=a.issued)
        decision = read(a.decision)
        receipt = Path(a.decision + ".used")
        if receipt.exists():
            raise ValueError("已使用选位记录，请重新取证")
        result = reconcile(
            a.old, a.human, a.fresh, a.out, decision=decision, issued=a.issued
        )
        with receipt.open("x", encoding="utf8") as stream:
            json.dump(
                {"inputs": decision["inputs"], "output": a.out},
                stream,
                ensure_ascii=False,
            )
        return result
    if cmd == "objects":
        from objects import transfer

        return transfer(a.old, a.human, a.fresh, a.scope, a.out)
    if cmd == "recover":
        keys = read(a.table_keys) if a.table_keys else None
        if a.table_keys and not keys:
            raise ValueError("业务键文件为空")
        return recover(
            a.md,
            a.original,
            a.edited,
            a.out,
            table_keys=keys,
        )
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
