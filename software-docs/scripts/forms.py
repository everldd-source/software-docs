"""Word field review and scoped, replay-safe imports."""

import hashlib
import json
import os
import re
from pathlib import Path
from uuid import uuid4
from zipfile import ZipFile

import yaml
from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from lxml import etree

STATES = ["待确认", "已确认", "需核实", "不适用", "建议删除"]
ALL = ["逐项处理", "确认其余未变项"]
RECONFIRM = "修改并确认"
ACCEPT_SOURCE = "采用新版依据"
NS = {"w": qn("w:p").split("}")[0][1:]}
PENDING = ".//w:ins|.//w:del|.//w:moveFrom|.//w:moveTo|.//w:cellDel|.//w:cellIns"


class UniqueLoader(yaml.SafeLoader):
    def construct_mapping(self, node, deep=False):
        result = super().construct_mapping(node, deep)
        if len(result) != len(node.value):
            raise ValueError(
                f"重复 YAML 键，检查第 {node.start_mark.line + 1} 行起的映射"
            )
        return result


def read(path):
    data = yaml.load(Path(path).read_text(encoding="utf-8-sig"), Loader=UniqueLoader)
    # Fail on recursive aliases while allowing shared, non-recursive sequences.
    json.dumps(data, default=str)
    return data


def write(path, data, *, replace=False):
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    if path.exists() and not replace:
        raise FileExistsError(path)
    payload = yaml.safe_dump(data, allow_unicode=True, sort_keys=False, width=110)
    temp = path.with_name(uuid4().hex + ".tmp")
    try:
        temp.write_text(payload, encoding="utf-8")
        os.replace(temp, path)
    finally:
        temp.unlink(missing_ok=True)


def digest(obj):
    return hashlib.sha256(
        json.dumps(obj, sort_keys=True, ensure_ascii=False, default=str).encode()
    ).hexdigest()


def library(path):
    db = read(path)
    if len(set(map(id, db["facts"].values()))) != len(db["facts"]):
        raise ValueError("条目必须独立，不能用 YAML 别名共享同一对象")
    for k in ("project", "client", "version"):
        if not isinstance(db.get(k), str) or not db[k].strip():
            raise ValueError(k)
    for key, row in db["facts"].items():
        if not re.fullmatch(r"[a-zA-Z0-9_-]{1,36}", key):
            raise ValueError(key)
        if row["scope"] not in ("public", db["client"]):
            raise ValueError(f"越界来源 {key}")
        if row["status"] not in STATES or not all(
            isinstance(row[x], str) for x in ("name", "value", "source", "group")
        ):
            raise ValueError(key)
    return db


def control(p, key, text, choices=None, locked=False):
    s = OxmlElement("w:sdt")
    pr = OxmlElement("w:sdtPr")
    s.append(pr)
    for kind, val in [
        ("tag", key),
        ("id", str(int(uuid4().hex[:7], 16))),
        ("lock", "sdtContentLocked" if locked else "sdtLocked"),
    ]:
        el = OxmlElement("w:" + kind)
        el.set(qn("w:val"), val)
        pr.append(el)
    if choices:
        dd = OxmlElement("w:dropDownList")
        for v in choices:
            opt = OxmlElement("w:listItem")
            for attr in ("displayText", "value"):
                opt.set(qn("w:" + attr), v)
            dd.append(opt)
        pr.append(dd)
    else:
        plain = OxmlElement("w:text")
        plain.set(qn("w:multiLine"), "1")
        pr.append(plain)
    body = OxmlElement("w:sdtContent")
    body.append(p.add_run(text or "　")._r)
    s.append(body)
    p._p.append(s)


def proposal_label(row):
    proposed = row.get("proposed")
    if not proposed:
        return ""
    if "reason" in proposed:
        return "\n" + proposed["reason"]
    change = ""
    if row.get("kind") != proposed.get("kind"):
        labels = {"requirement": "需求", "context": "背景", "implementation": "实现"}
        old = labels.get(row.get("kind"), "其他")
        new = labels.get(proposed.get("kind"), "其他")
        change = f"\n原分类为{old}，新分类为{new}。请另建批次重新取证并核对引用。"
    return change + "\n新版依据 " + proposed["source"] + "\n" + proposed["value"]


def can_accept(row):
    new = row.get("proposed", {})
    return bool(
        new.get("value")
        and not new.get("conflict")
        and new["scope"] == row["scope"]
        and new["kind"] == row["kind"]
    )


def export_form(dbfile, out, mode):
    import word

    db = library(dbfile)
    batch = uuid4().hex
    doc = word.blank()
    doc.core_properties.identifier = batch
    doc.add_heading("项目信息确认表", 0)
    doc.add_paragraph("　".join([db["project"], db["client"], db["version"], mode]))
    doc.add_paragraph(
        "直接编辑内容并选择确认结果。修改意见仅供核对。批量确认只覆盖未变化、已有依据的待确认项。"
    )
    control(doc.add_paragraph("全文　"), "all", ALL[0], ALL)
    selected, groups = {}, {}
    for key, row in db["facts"].items():
        if mode == "增量" and not row.get("changed") and row["status"] != "需核实":
            continue
        if mode == "简洁" and row["status"] == "已确认" and not row.get("core"):
            continue
        group = row["group"]
        if group not in groups:
            groups[group] = str(len(groups))
        selected[key] = row
    for group, num in groups.items():
        doc.add_heading(group, 1)
        control(doc.add_paragraph("本节　"), "g:" + num, ALL[0], ALL)
        rows = [(k, r) for k, r in selected.items() if r["group"] == group]
        t = word.table(
            doc,
            [["信息项与依据", "内容", "确认结果", "修改意见"]]
            + [
                [
                    r["name"] + "\n" + k + "\n" + r["source"] + proposal_label(r),
                    "",
                    "",
                    "",
                ]
                for k, r in rows
            ],
            [28, 34, 17, 21],
        )
        for cells, (key, row) in zip(t.rows[1:], rows):
            # Controls are filled after table layout and can grow again in Word.
            # Unsplittable rows taller than a page lose text in print.
            for flag in cells._tr.xpath("./w:trPr/w:cantSplit"):
                flag.getparent().remove(flag)
            for cell in cells.cells:
                cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP
            cells.cells[1].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.LEFT
            for j, (kind, text, opts) in enumerate(
                [
                    ("v:", row["value"], None),
                    (
                        "s:",
                        row["status"],
                        STATES
                        + [RECONFIRM]
                        + ([ACCEPT_SOURCE] if can_accept(row) else []),
                    ),
                    ("n:", "", None),
                ],
                1,
            ):
                control(cells.cells[j].paragraphs[0], kind + key, text, opts)
    doc.add_heading("补充事项", 1)
    doc.add_paragraph("每行写一项，包含名称、内容和依据。新事项先进入建议清单。")
    control(doc.add_paragraph(), "new", "")
    manifest = {k: db[k] for k in ("project", "client", "version")}
    manifest.update(batch=batch, fields=selected, groups=groups, mode=mode)
    word.save(doc, out)
    write(Path(dbfile).parent / "forms" / (batch + ".yaml"), manifest)
    return {"batch": batch, "count": len(selected)}


def xml_parts(path):
    with ZipFile(path) as z:
        for n in z.namelist():
            if n.startswith("word/") and n.endswith(".xml"):
                yield (
                    n,
                    etree.fromstring(
                        z.read(n), parser=etree.XMLParser(resolve_entities=False)
                    ),
                )


def import_form(dbfile, form, apply=False):
    db = library(dbfile)
    from attachments import bounds, xml

    with ZipFile(form) as z:
        bounds(z, 2048, 128 * 1024 * 1024)
        for name in z.namelist():
            lower = name.lower()
            if lower.endswith((".xml", ".rels")):
                part = xml(z.read(name))
                if lower.endswith(".rels") and any(
                    r.get("TargetMode", "Internal") != "Internal" for r in part
                ):
                    raise ValueError("确认表包含外链，请保留原件并提供无外链副本")
                if lower == "[content_types].xml" and any(
                    "macroenabled" in r.get("ContentType", "").lower() for r in part
                ):
                    raise ValueError("确认表包含宏，请保留原件并提供普通副本")
            elif lower.endswith(".bin") or lower.startswith(
                ("word/embeddings/", "word/activex/")
            ):
                raise ValueError("确认表含附件或活动部件，请另行核对")
    batch = Document(form).core_properties.identifier
    if not re.fullmatch("[0-9a-f]{32}", batch):
        raise ValueError("没有可信批次")
    base = read(Path(dbfile).parent / "forms" / (batch + ".yaml"))
    if any(base[k] != db[k] for k in ("project", "client")) or base["batch"] != batch:
        raise ValueError("项目、客户或批次不符")
    fields, notes, actions, problems = {}, [], [], []
    labels = {}
    for name, root in xml_parts(form):
        if root.xpath(PENDING, namespaces=NS):
            raise ValueError("存在未决修订，请保留原件并另存处理后的副本")
        if name == "word/comments.xml":
            notes.extend("".join(c.itertext()) for c in root)
        if name != "word/document.xml":
            continue
        for s in root.xpath(".//w:sdt", namespaces=NS):
            tag = s.find("w:sdtPr/w:tag", NS)
            if tag is None:
                raise ValueError("有未标记控件")
            key = tag.get(qn("w:val"))
            if key in fields:
                raise ValueError("标识重复 " + key)
            if key.startswith("s:"):
                labels[key[2:]] = "".join(
                    s.xpath("ancestor::w:tr[1]/w:tc[1]//w:t/text()", namespaces=NS)
                )
            data = s.find("w:sdtContent", NS)
            separators = {qn("w:br"): "\n", qn("w:tab"): "\t"}
            fields[key] = "".join(
                separators.get(e.tag, e.text or "")
                for e in data.xpath(".//w:t|.//w:br|.//w:tab", namespaces=NS)
            ).strip()
    allowed = {"all", "new"} | {"g:" + n for n in base["groups"].values()}
    allowed.update(t + k for k in base["fields"] for t in ("v:", "n:", "s:"))
    if set(fields) - allowed:
        raise ValueError("存在不属于本次导出的控件")
    if fields.get("new"):
        notes.append(fields["new"])
    journal = db.setdefault("imports", {}).setdefault(batch, {})
    for k, old in base["fields"].items():
        row = db["facts"].get(k)
        if not row or any(t + k not in fields for t in ("v:", "s:", "n:")):
            problems.append([k, "条目或控件缺失，保留库值"])
            continue
        value, status = fields["v:" + k], fields["s:" + k]
        if fields["n:" + k]:
            notes.append(k + " " + fields["n:" + k])
        group = "g:" + base["groups"][old["group"]]
        bulk = ALL[1] in (fields.get("all"), fields.get(group))
        sig = digest([value, status, bulk])
        prev = journal.get(k, {})
        if sig in prev.get("seen", []):
            continue
        edited = value != old["value"].strip()
        if prev and not edited and row["value"].strip() != value:
            problems.append([k, "该批次已经修改过内容，请以当前库重新导出"])
            continue
        if not edited and status == old["status"]:
            if not (
                bulk
                and status == "待确认"
                and value
                and old["source"]
                and not old.get("conflict")
                and not old.get("inferred")
            ):
                continue
            status = "已确认"
        if (
            digest(row) != prev.get("after", digest(old))
            or db["version"] != base["version"]
        ):
            problems.append([k, "基线或版本已变化"])
            continue
        if status == ACCEPT_SOURCE:
            expected = old["name"] + k + old["source"] + proposal_label(old)
            if (
                edited
                or not can_accept(old)
                or row != old
                or row["scope"] != db["client"]
                or labels.get(k) != expected.replace("\n", "").replace("\r", "")
            ):
                problems.append([k, "新版依据不可直接采用，请核对原件并重新取证"])
                continue
            value = old["proposed"]["value"]
            row = dict(old["proposed"])
            db["facts"][k] = row
            status = "已确认"
        renewed = status == RECONFIRM
        if renewed:
            status = "已确认"
        if (
            status not in STATES
            or not value
            or status == "建议删除"
            or row.get("conflict")
        ):
            problems.append([k, "清空、删除或异常需单独决定"])
            continue
        if edited and (
            status != "已确认"
            or (old["status"] == "已确认" and not renewed)
            or old.get("kind") in ("implementation", "result")
            or (old["scope"] == "public" and db["client"] != "public")
        ):
            problems.append([k, "修改建议需复核", value])
            continue
        if row["scope"] == "public" and db["client"] != "public":
            problems.append([k, "公共信息请在公共表核对"])
            continue
        if row.get("kind") == "result" and not row.get("evidence"):
            problems.append([k, "实测结果缺证据"])
            continue
        actions.append(
            [
                k,
                old["value"] if fields["s:" + k] == ACCEPT_SOURCE else row["value"],
                value,
                status,
            ]
        )
        row.update(value=value, status=status, confirmed_by_form=batch)
        journal[k] = {"seen": prev.get("seen", []) + [sig], "after": digest(row)}
    if apply and actions:
        write(dbfile, db, replace=True)
    from intake import unresolved

    return {
        "written": len(actions) if apply else 0,
        "unresolved_after_changes": unresolved(db),
        "changes": actions,
        "pending": problems,
        "notes": notes,
    }
