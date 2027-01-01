"""Pack-driven outline, selective revision, evidence and static review."""

import re
from difflib import SequenceMatcher
from pathlib import Path

from clauses import STAMP, guidance, header
from docx import Document
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph
from forms import NS, PENDING, digest, library, read, xml_parts

REF = Path(__file__).resolve().parents[1] / "references"
PACK = REF / "438c.yaml"
BLOCK = re.compile(r"^<!-- block:([A-Za-z0-9_.-]+) -->\n", re.MULTILINE)


def outline(code, plan, pack=PACK):
    rules = read(pack)
    doc = rules["documents"][code]
    children = {
        "": rules["common"] + doc["chapters"],
        "1": rules["scope"],
        **doc.get("children", {}),
    }
    result, used, repeatable = [], set(), set()
    groups = plan.get("groups")
    if groups is not None and (not groups or code not in ("SIP", "SUM")):
        raise ValueError("分章须给出安装用户类型或使用指南分组")

    def join(prefix, n):
        return (prefix + "." if prefix else "") + str(n)

    def objects(items):
        for uid, title in items.items():
            if (
                not isinstance(uid, str)
                or not re.fullmatch(r"[A-Za-z][A-Za-z0-9_-]*", uid)
                or uid == "pending"
            ):
                raise ValueError("无效或保留标识 " + str(uid))
            if (
                not isinstance(title, str)
                or not title.strip()
                or len(title.splitlines()) != 1
            ):
                raise ValueError("缺少实际标题 " + uid)
            yield uid, title

    def add(path, key, pattern, title):
        if key in used:
            raise ValueError("重复条目标识 " + key)
        used.add(key)
        cuts = plan.get("cut", {})
        why = cuts.get(key)
        if key in cuts and (
            not isinstance(why, str) or not why.strip() or "【待" in why
        ):
            raise ValueError("缺少剪裁理由 " + key)
        if (
            key == "5"
            and code in ("SSS", "IRS")
            and plan.get("level") == "system"
            and rules.get("clauses")
            and not why
            and not plan.get("body", {}).get(key)
        ):
            why = "本规格适用于系统级，第5章追溯要求不适用。"
        if why and plan.get("body", {}).get(key):
            raise ValueError("剪裁与正文冲突 " + key)
        result.append((path, key, title, why))
        if not why:
            visit(path, key, pattern)

    def visit(path, key, pattern):
        fixed = children.get(pattern, [])
        start = doc.get("first", {}).get(pattern, 1)
        for i, title in enumerate(fixed, start):
            if not pattern and groups and i == 5:
                for n, (uid, group) in enumerate(objects(groups), 5):
                    add(str(n), "5." + uid, "5", group)
                continue
            n = i + len(groups) - 1 if not pattern and groups and i > 5 else i
            add(join(path, n), join(key, i), join(pattern, i), title)
        label = doc.get("repeat", {}).get(pattern)
        if label:
            repeatable.add(key)
            items = plan.get("items", {}).get(key)
            if items is None and key not in plan.get("items", {}):
                entries = [("pending", "【待补】" + label)]
            elif (
                items == {}
                and isinstance(plan.get("body", {}).get(key), str)
                and plan["body"][key].strip()
            ):
                # Explicit zero cases or a documented reference to another specification.
                entries = []
            elif not items:
                raise ValueError("空动态组请补充对象、正文依据或明确剪裁 " + key)
            else:
                entries = list(objects(items))
            offset = start + len(fixed)
            for i, (uid, title) in enumerate(entries, offset):
                add(join(path, i), join(key, uid), join(pattern, "X"), title)
            suffix = doc.get("after", {}).get(pattern)
            if suffix:
                add(
                    join(path, offset + len(entries)),
                    join(key, "_priority"),
                    join(pattern, "Y"),
                    suffix,
                )

    visit("", "", "")
    for field in ("cut", "items", "body", "links"):
        unknown = set(plan.get(field, {})) - (repeatable if field == "items" else used)
        if unknown:
            raise ValueError(f"{field} 中存在未匹配的条目 {unknown}")
    return result


def guide(code, plan, pack=PACK):
    return guidance(code, plan, pack, outline(code, plan, pack))


def draft(code, plan, pack=PACK):
    expected = outline(code, plan, pack)
    stamp = guidance(code, plan, pack, expected).get("stamp")
    parents = {key.rpartition(".")[0] for _, key, _, _ in expected}
    chunks = []
    for num, key, title, why in expected:
        depth = num.count(".") + 1
        body = plan.get("body", {}).get(key, "")
        if why:
            body = ("本章无内容。" if depth == 1 else "本条无内容。") + why
        if not body and (key not in parents or (code == "SDSR" and key == "5")):
            body = "【待补】" + title
        heading = f"<!-- block:{key} -->\n{'#' * depth} {num} {title}"
        chunks.append(heading + ("\n\n" + body if body else ""))
    prefix = f"<!-- rules:{stamp} -->\n" if stamp else ""
    return prefix + "\n\n".join(chunks) + "\n"


def blocks(md):
    parts = BLOCK.split(STAMP.sub("", md).replace("\r\n", "\n"))
    if parts[0].strip() or len(parts) == 1 or len(set(parts[1::2])) != len(parts[1::2]):
        raise ValueError("正文块标识缺失、重复或存在未归属内容")
    return dict(zip(parts[1::2], (part.strip() for part in parts[2::2])))


def changes(a, b):
    return [
        (i, j, b[k:l])
        for tag, i, j, k, l in SequenceMatcher(None, a, b, autojunk=False).get_opcodes()
        if tag != "equal"
    ]


ID_COLUMNS = {
    "ID",
    "编号",
    "标识",
    "需求编号",
    "用例编号",
    "文件标识",
    "软件",
    "文件",
    "任务",
    "返回",
}


def keyed_table(text):
    """A single flat table with unique IDs or stable natural row labels."""
    lines = text.splitlines()
    indexes = [
        i for i, line in enumerate(lines) if line.startswith("|") and line.endswith("|")
    ]
    if len(indexes) < 2 or indexes != list(range(indexes[0], indexes[-1] + 1)):
        return None
    rows = [[cell.strip() for cell in lines[i][1:-1].split("|")] for i in indexes]
    header = rows[0]
    if len(header) < 2 or not all(header) or len(set(header)) != len(header):
        return None
    by_id = {}
    for i, row in zip(indexes[1:], rows[1:]):
        if re.fullmatch(r"[| :\-]+", lines[i]):
            if i != indexes[1]:
                return None
            continue
        if len(row) != len(header) or not row[0] or row[0] in by_id:
            return None
        by_id[row[0]] = (i, row)
    if not by_id:
        return None
    return lines, header, by_id


def natural_table_conflict(old, human, fresh):
    """Check before the equal/one-sided shortcuts, including whole-block deletion."""
    if not old:
        return False
    first = next((s for s in old.splitlines() if s.startswith("|")), None)
    if first is None or first.split("|")[1].strip() in ID_COLUMNS:
        return False
    tables = [keyed_table(v) if v else None for v in (old, human, fresh)]
    if not all(tables):
        return True
    _, head, rows = tables[0]
    return any(h != head or list(r) != list(rows) for _, h, r in tables[1:])


def merge_table(old, human, fresh):
    if natural_table_conflict(old, human, fresh):
        return None
    tables = [keyed_table(t) for t in (old, human, fresh)]
    if not all(tables):
        return None
    (base, head, rows), (manual, h, changes_by_id), (generated, g, updated) = tables
    if (
        head != h
        or head != g
        or rows.keys() != changes_by_id.keys()
        or rows.keys() != updated.keys()
    ):
        return None
    # User edits outside the table are not discarded to resolve a cell change.
    if [s for s in base if not s.startswith("|")] != [
        s for s in manual if not s.startswith("|")
    ]:
        return None
    if list(rows) != list(changes_by_id):
        return None
    for uid, (_, before) in rows.items():
        i, now = updated[uid]
        _, edited = changes_by_id[uid]
        for j, original in enumerate(before):
            if edited[j] != original:
                if now[j] not in (original, edited[j]):
                    return None
                now[j] = edited[j]
        generated[i] = "|" + "|".join(now) + "|"
    return "\n".join(generated)


def merge(old, human, fresh, *, issued=None, decision=None, details=None):
    """Human is cumulative. Preserve deletions across successive generations."""
    if "<!-- review-original:" in human:
        raise ValueError("回收稿仍含待核对象，核对原件并完成裁定后再合并")
    import table_merge

    keys = {}
    if issued is not None or decision is not None:
        if issued is None or not isinstance(decision, dict) or "keys" not in decision:
            raise ValueError("结构合并须提供交付稿和核对记录")
        keys = table_merge.approved((old, issued, human, fresh), decision)
        human = table_merge.recovered(human, keys)
        previous = blocks(issued)
    a, b, c = map(blocks, (old, human, fresh))
    result, conflicts = {}, []
    order = list(c)
    for i, key in enumerate(b):
        if key not in c and (
            key not in a
            or b[key] != a[key]
            or (keys and previous.get(key) != b[key])
            or natural_table_conflict(a[key], b[key], None)
        ):
            following = next((x for x in list(b)[i + 1 :] if x in order), None)
            order.insert(order.index(following) if following else len(order), key)
    for key in order:
        x, y, z = a.get(key), b.get(key), c.get(key)
        if key in keys:
            try:
                value = table_merge.combine((x, previous[key], y, z), keys[key])
            except ValueError as exc:
                conflicts.append(key)
                if details is not None:
                    details[key] = str(exc)
                value = y
        elif keys and previous.get(key) not in (x, y) and z not in (x, y):
            # With previous edits, even a full return to x can be deliberate.
            conflicts.append(key)
            if details is not None:
                details[key] = "交付后再次改稿且新版也更新了该章，请逐项核对"
            value = y
        elif natural_table_conflict(x, y, z):
            conflicts.append(key)
            value = y
        elif y == x or y == z:
            value = z
        elif x == z:
            value = y
        elif None in (x, y, z):
            conflicts.append(key)
            value = y
        else:
            if any(
                "|" in v and any(s.startswith("|") for s in v.splitlines())
                for v in (x, y, z)
            ):
                value = merge_table(x, y, z)
                if value is None:
                    conflicts.append(key)
                    value = y
                result[key] = value
                continue
            base = x.splitlines()
            left, right = changes(base, y.splitlines()), changes(base, z.splitlines())
            if any(
                l != r and max(l[0], r[0]) <= min(l[1], r[1])
                for l in left
                for r in right
            ):
                value = y
                conflicts.append(key)
            else:
                for i, j, lines in sorted(
                    left + [r for r in right if r not in left], reverse=True
                ):
                    base[i:j] = lines
                value = "\n".join(base)
        if value is not None:
            result[key] = value
    marker = (
        "<!-- review-original:" + ",".join(conflicts) + " -->\n"
        if keys and conflicts
        else ""
    )
    return header(fresh) + marker + "\n\n".join(
        f"<!-- block:{k} -->\n{v}" for k, v in result.items()
    ) + "\n", conflicts


def impact(before, after, plans):
    a, b = library(before), library(after)
    if any(a[k] != b[k] for k in ("project", "client")):
        raise ValueError("不能跨项目或客户比较")
    x, y = a["facts"], b["facts"]

    # Intake toggles "changed" to select rows for the incremental Word form.
    # Evidence, review status and dependencies still require comparison.
    def comparable(row):
        return {k: v for k, v in row.items() if k != "changed"}

    changed = x.keys() ^ y.keys()
    changed.update(
        i for i in x.keys() & y.keys() if comparable(x[i]) != comparable(y[i])
    )
    affected = set(changed)
    while True:
        more = {
            k
            for k, v in [*x.items(), *y.items()]
            if set(v.get("depends", [])) & affected
        }
        if more <= affected:
            break
        affected |= more
    return {
        "changes": sorted(changed),
        "affected": sorted(affected),
        "review": {
            str(p): [k for k, refs in read(p)["links"].items() if set(refs) & affected]
            for p in plans
        },
    }


def inspect_doc(path, sections=None):
    doc = Document(path)

    def texts(xml):
        return "".join(xml.xpath(".//w:t/text()", namespaces=NS))

    parts, issues, hidden, media = [], [], [], []
    for name, root in xml_parts(path):
        parts.append(texts(root))
        if root.xpath(PENDING, namespaces=NS) or name == "word/comments.xml":
            issues.append("修订或批注 " + name)
        if root.xpath(".//w:vanish", namespaces=NS):
            hidden.append(name)
    from zipfile import ZipFile

    with ZipFile(path) as z:
        for n in z.namelist():
            if n.startswith("word/media/"):
                import hashlib

                media.append(hashlib.sha256(z.read(n)).hexdigest())
            if n.endswith(".rels") and b'TargetMode="External"' in z.read(n):
                issues.append("外链需核实 " + n)
            if n.startswith("word/embeddings/") or n.endswith("vbaProject.bin"):
                issues.append("嵌入对象需核实 " + n)
    headings, body, levels = [], [], []
    for node in doc._element.body:
        if (
            node.tag == qn("w:tbl")
            and sections
            and (
                node.xpath(".//w:drawing")
                or any(t.strip() for t in node.xpath(".//w:t/text()"))
            )
        ):
            sections[-1]["body"].append("[表]")
        if node.tag != qn("w:p"):
            continue
        p = Paragraph(node, doc)
        if p.style.name.startswith("Heading ") and p.text:
            headings.append(p.text)
            levels.append(int(p.style.name.split()[-1]))
            if sections is not None:
                sections.append(
                    {"marks": node.xpath(".//w:bookmarkStart/@w:name"), "body": []}
                )
        elif sections and not p.style.name.startswith(("TOC", "toc", "Caption")):
            if p.text.strip():
                sections[-1]["body"].append(p.text.strip())
            elif node.xpath(".//w:drawing|.//w:instrText[contains(.,'REF ')]"):
                sections[-1]["body"].append("[对象]")
        if not p.style.name.startswith(("TOC", "toc")):
            body.append(p.text)
    tables = [[[cell.text for cell in row.cells] for row in t.rows] for t in doc.tables]
    if any(
        seg in "".join(parts)
        for seg in ("错误!", "错误！", "Error!", "【待补】", "【待核】")
    ):
        issues.append("有占位或引用错误")
    for sec in doc.sections:
        if sec.page_width is None:
            issues.append("未明确纸张尺寸")
    return {
        "headings": headings,
        "stamp": doc.core_properties.version,
        "levels": levels,
        "issues": issues,
        "hidden_check": hidden,
        "body_digest": digest([body, tables, sorted(media)]),
        "tables": len(tables),
        "sections": len(doc.sections),
    }


def audit(code, plan, path, pack=PACK):
    expected = outline(code, plan, pack)
    guidebook = guidance(code, plan, pack, expected)
    sections = []
    report = inspect_doc(path, sections)
    titles, issues = report["headings"], report["issues"]
    report["guide"] = guidebook
    report["review"] = guidebook["review"]
    if guidebook.get("stamp") and report["stamp"] != guidebook["stamp"]:
        issues.append(
            "规则版本或摘要不匹配" if report["stamp"] else "无规则摘要，来源待核"
        )
    parents = {key.rpartition(".")[0] for _, key, _, _ in expected}
    marked = any(
        re.fullmatch(r"SD[0-9a-f]{28}", m) for s in sections for m in s["marks"]
    )
    if not marked and guidebook.get("stamp") and report["stamp"]:
        issues.append("正文定位书签缺失，需核实重复实例")
    idx = 0
    for j, (num, key, title, why) in enumerate(expected):
        row = guidebook["sections"][j] if guidebook["sections"] else {}
        errors = []
        if "pending" in key.split("."):
            errors.append("未展开实例")
        if not plan.get("links", {}).get(key) and (
            why or key not in parents or plan.get("body", {}).get(key)
        ):
            report.setdefault("check_sources", []).append(key)
        if row.get("zero_instances"):
            report.setdefault("check_exceptions", []).append(key)
        mark = "SD" + digest(key)[:28]
        pos = next(
            (
                i
                for i in range(idx, len(titles))
                if (
                    mark in sections[i]["marks"]
                    if marked
                    else titles[i] in (title, num + " " + title)
                )
            ),
            None,
        )
        if pos is None:
            errors.append("缺失、位置或顺序异常")
        else:
            if titles[pos] not in (title, num + " " + title):
                errors.append("标题或显式编号不匹配")
            if report["levels"][pos] != num.count(".") + 1:
                errors.append("标题层级不匹配")
            content = "".join(sections[pos]["body"])
            if why:
                marker = "本章无内容。" if "." not in num else "本条无内容。"
                if (
                    not content.startswith(marker)
                    or content[len(marker) :].strip() != why.strip()
                ):
                    errors.append("剪裁声明或理由不符")
            elif not content and (
                key not in parents
                or (code == "SDSR" and key == "5")
                or row.get("zero_instances")
            ):
                errors.append("正文为空")
            elif content.startswith(("本章无内容", "本条无内容")):
                errors.append("计划未登记剪裁")
            if re.search(r"【待[补核]】|\{\{[^}]+\}\}", content + titles[pos]):
                errors.append("占位")
            idx = pos + 1
        row["findings"] = errors
        for err in errors:
            if err in ("占位", "未展开实例") and "有占位或引用错误" in issues:
                continue
            issues.append(f"{num} [{key}] {title} {err}")
    if len(titles) != len(expected):
        issues.append("标题数量不同，核对附录、增补及剪裁")
    report["conclusion"] = (
        "需处理" if issues else "结构初检无异常，语义、授权及渲染待核实"
    )
    return report
