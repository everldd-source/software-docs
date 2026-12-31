"""Pack-driven outline, selective revision, evidence and static review."""

import re
from difflib import SequenceMatcher
from pathlib import Path

from docx import Document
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

    def add(path, key, pattern, title):
        if key in used:
            raise ValueError("重复条目标识 " + key)
        used.add(key)
        why = plan.get("cut", {}).get(key)
        if why is not None and not str(why).strip():
            raise ValueError("缺少剪裁理由 " + key)
        result.append((path, key, title, why))
        if not why:
            visit(path, key, pattern)

    def visit(path, key, pattern):
        join = lambda prefix, n: (prefix + "." if prefix else "") + str(n)
        fixed = children.get(pattern, [])
        for i, title in enumerate(fixed, 1):
            add(join(path, i), join(key, i), join(pattern, i), title)
        label = doc.get("repeat", {}).get(pattern)
        if label:
            repeatable.add(key)
            items = plan.get("items", {}).get(key, {"pending": "【待补】" + label})
            if not items:
                raise ValueError("空动态组请补充对象或明确剪裁依据 " + key)
            for i, (uid, title) in enumerate(items.items(), len(fixed) + 1):
                if not re.fullmatch(r"[A-Za-z][A-Za-z0-9_-]*", uid):
                    raise ValueError(uid)
                add(join(path, i), join(key, uid), join(pattern, "X"), title)

    visit("", "", "")
    for field in ("cut", "items", "body", "links"):
        unknown = set(plan.get(field, {})) - (repeatable if field == "items" else used)
        if unknown:
            raise ValueError(f"{field} 中存在未匹配的条目 {unknown}")
    return result


def draft(code, plan, pack=PACK):
    chunks = []
    for num, key, title, why in outline(code, plan, pack):
        depth = num.count(".") + 1
        body = plan.get("body", {}).get(key, "")
        if why:
            if body:
                raise ValueError("剪裁与正文冲突 " + key)
            body = ("本章无内容。" if depth == 1 else "本条无内容。") + str(why)
        if not body and not any(
            x.startswith(key + ".")
            for x in list(plan.get("body", {})) + list(plan.get("items", {}))
        ):
            body = "【待补】" + title
        chunks.append(f"<!-- block:{key} -->\n{'#' * depth} {num} {title}\n\n{body}")
    return "\n\n".join(chunks) + "\n"


def blocks(md):
    parts = BLOCK.split(md.replace("\r\n", "\n"))
    if parts[0].strip() or len(parts) == 1 or len(set(parts[1::2])) != len(parts[1::2]):
        raise ValueError("正文块标识缺失、重复或存在未归属内容")
    return dict(zip(parts[1::2], (part.strip() for part in parts[2::2])))


def changes(a, b):
    return [
        (i, j, b[k:l])
        for tag, i, j, k, l in SequenceMatcher(None, a, b, autojunk=False).get_opcodes()
        if tag != "equal"
    ]


def merge(old, human, fresh):
    """Human is cumulative. Preserve deletions across successive generations."""
    a, b, c = map(blocks, (old, human, fresh))
    result, conflicts = {}, []
    order = list(c)
    for i, key in enumerate(b):
        if key not in c and (key not in a or b[key] != a[key]):
            following = next((x for x in list(b)[i + 1 :] if x in order), None)
            order.insert(order.index(following) if following else len(order), key)
    for key in order:
        x, y, z = a.get(key), b.get(key), c.get(key)
        if y == x or y == z:
            value = z
        elif x == z:
            value = y
        elif None in (x, y, z):
            conflicts.append(key)
            value = y
        else:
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
    return "\n\n".join(
        f"<!-- block:{k} -->\n{v}" for k, v in result.items()
    ) + "\n", conflicts


def impact(before, after, plans):
    a, b = library(before), library(after)
    if any(a[k] != b[k] for k in ("project", "client")):
        raise ValueError("不能跨项目或客户比较")
    x, y = a["facts"], b["facts"]
    changed = {i for i in x.keys() | y.keys() if x.get(i) != y.get(i)}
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


def inspect_doc(path):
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
    for p in doc.paragraphs:
        if p.style.name.startswith("Heading ") and p.text:
            headings.append(p.text)
            levels.append(int(p.style.name.split()[-1]))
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
        "levels": levels,
        "issues": issues,
        "hidden_check": hidden,
        "body_digest": digest([body, tables, sorted(media)]),
        "tables": len(tables),
        "sections": len(doc.sections),
    }


def audit(code, plan, path, pack=PACK):
    expected = outline(code, plan, pack)
    report = inspect_doc(path)
    titles = report["headings"]
    issues = report["issues"]
    idx = 0
    for num, key, title, why in expected:
        pos = next(
            (
                i
                for i in range(idx, len(titles))
                if titles[i] in (title, num + " " + title)
            ),
            None,
        )
        if pos is None:
            issues.append(num + " 缺失、标题或顺序待核 " + title)
        else:
            if report["levels"][pos] != num.count(".") + 1:
                issues.append(num + " 标题层级不匹配")
            idx = pos + 1
        if not why and not plan.get("links", {}).get(key):
            report.setdefault("check_sources", []).append(key)
    if len(titles) != len(expected):
        issues.append("标题数量不同，核对附录、增补及剪裁")
    spec = read(pack)["documents"][code]
    report["review"] = spec["check"]
    report["conclusion"] = (
        "需处理" if issues else "结构初检无异常，语义、授权及渲染待核实"
    )
    return report
