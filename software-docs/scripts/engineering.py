"""Capture schema-only evidence and carry a reviewed document project to a new machine."""

import argparse
import csv
import json
import re
import shutil
import sqlite3
import stat
import sys
from contextlib import closing
from importlib.metadata import PackageNotFoundError, version
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import BadZipFile

from baseline import local, require, sha
from forms import digest, import_form, read
from suite import bind_fields, draft, save, text


def dictionary(data, output):
    """List declared attributes, preserving order within composite keys."""
    with output.open("x", newline="", encoding="utf-8-sig") as stream:
        writer = csv.writer(stream)
        writer.writerow(
            [
                "表",
                "列号",
                "列",
                "声明类型",
                "非空标志",
                "主键序号",
                "隐藏或生成标志",
                "索引名与键序",
                "外键目标",
            ]
        )
        for name, table in data["tables"].items():
            for col in table["columns"]:
                indexes = [
                    ix["name"] + "#" + str(key["seqno"] + 1)
                    for ix in table["indexes"]
                    for key in ix["keys"]
                    if key["cid"] == col["cid"]
                ]
                targets = [
                    fk["table"] + "." + (fk["to"] or "(主键)")
                    for fk in table["foreign_keys"]
                    if fk["from"] == col["name"]
                ]
                row = [
                    name,
                    col["cid"],
                    col["name"],
                    col["type"],
                    col["notnull"],
                    col["pk"],
                    col["hidden"],
                    " / ".join(indexes),
                    " / ".join(targets),
                ]
                writer.writerow(
                    [
                        "'" + v
                        if isinstance(v, str)
                        and v.lstrip().startswith(("+", "-", "=", "@", "'"))
                        else v
                        for v in row
                    ]
                )


def records(db, query, name):
    return [dict(row) for row in db.execute(query, (name,))]


def schema(path, tables):
    """Metadata from an isolated, trusted SQLite snapshot. Never select table rows."""
    require(tables and len(set(tables)) == len(tables), "需提供不重复的表名")
    result = {}
    uri = path.resolve(strict=True).as_uri() + "?mode=ro"
    with closing(sqlite3.connect(uri, uri=True)) as db:
        db.row_factory = sqlite3.Row
        db.execute("PRAGMA query_only=ON")
        db.execute("PRAGMA trusted_schema=OFF")
        db.execute("BEGIN")
        for name in tables:
            require(
                db.execute(
                    "SELECT 1 FROM pragma_table_list WHERE schema='main' AND type='table' AND name=?",
                    (name,),
                ).fetchone()
                and not name.startswith("sqlite_"),
                f"不存在的普通表 {name}",
            )
            columns = records(
                db,
                'SELECT cid,name,type,"notnull",pk,hidden FROM pragma_table_xinfo(?) ORDER BY cid',
                name,
            )
            foreign = records(
                db,
                'SELECT id,seq,"table","from","to",on_update,on_delete FROM pragma_foreign_key_list(?) ORDER BY id,seq',
                name,
            )
            indexes = records(
                db,
                'SELECT name,"unique",origin,partial FROM pragma_index_list(?) ORDER BY name',
                name,
            )
            for ix in indexes:
                ix["keys"] = records(
                    db,
                    'SELECT seqno,cid,name,"desc",coll FROM pragma_index_xinfo(?) WHERE "key"=1 ORDER BY seqno',
                    ix["name"],
                )
            result[name] = {
                "columns": columns,
                "foreign_keys": foreign,
                "indexes": indexes,
            }
    return {"sqlite": sqlite3.sqlite_version, "tables": result}


def files(folder):
    """Walk an exact directory tree without traversing links or junctions."""
    result = {}

    def visit(path):
        info = path.lstat()
        require(
            not (
                getattr(info, "st_file_attributes", 0)
                & stat.FILE_ATTRIBUTE_REPARSE_POINT
            )
            and not stat.S_ISLNK(info.st_mode),
            "档案不接收链接 " + path.name,
        )
        if stat.S_ISDIR(info.st_mode):
            for item in sorted(path.iterdir()):
                visit(item)
        else:
            require(
                stat.S_ISREG(info.st_mode) and info.st_nlink == 1, "仅接收普通独立文件"
            )
            result[path.relative_to(folder).as_posix()] = sha(path)

    visit(folder)
    return result


def installation():
    home = Path(__file__).resolve().parents[1]
    tracked = [
        home / "SKILL.md",
        *home.glob("scripts/*.py"),
        *home.glob("scripts/*.ps1"),
        home / "scripts/requirements.txt",
        *home.glob("references/*"),
        *home.glob("templates/*"),
    ]
    dependencies = {}
    for name in ("python-docx", "PyYAML", "PyMuPDF", "Pillow", "xlwt", "lxml"):
        try:
            dependencies[name] = version(name)
        except PackageNotFoundError as exc:
            raise ValueError(f"缺少依赖 {name} 或其版本信息，请检查安装环境") from exc
    return {
        "python": sys.version.split()[0],
        "dependencies": dependencies,
        "skill": {
            p.relative_to(home).as_posix(): sha(p)
            for p in sorted(tracked)
            if p.is_file()
        },
    }


def check_form(folder, facts):
    """Replay this intake's returned form without touching archived records."""
    inputs = folder / "input"
    require(
        digest(read(inputs / "selection.yaml")) == facts["intake"]["selection"],
        "选材与原取证不符",
    )
    imports = facts.get("imports", {})
    if not imports:
        require(
            facts["intake"].get("previous")
            and not any(row.get("changed") for row in facts["facts"].values()),
            "缺少本批确认记录",
        )
        return
    require(len(imports) == 1, "多批确认需另行核对各次原件")
    batch = next(iter(imports))
    base = local(inputs, f"forms/{batch}.yaml")
    original = read(base)
    returned = folder / "confirmed/form.docx"
    with TemporaryDirectory() as tmp:
        work = Path(tmp)
        (work / "forms").mkdir()
        shutil.copyfile(base, work / "forms" / base.name)
        path = work / "facts.yaml"
        start = dict(facts, imports={}, facts=facts["facts"] | original["fields"])
        save(path, start)
        result = import_form(path, returned, apply=True)
        require(
            not result["pending"] and read(path) == facts,
            "无法从原始确认表重放回填，请核对批次和裁定",
        )


def verify_issue(folder):
    issue = folder / "issue"
    receipt = read(issue / "review.json")
    audit = issue / "audit.json"
    require(
        receipt["status"] == "已复核"
        and receipt["notes"].strip()
        and sha(audit) == receipt["audit"],
        "需要已复核批次",
    )
    report = read(audit)
    require(not report["issues"] and report["books"], "批次有未决项或缺册")
    require(
        files(issue)
        == dict(
            report["hashes"],
            **{"review.json": sha(issue / "review.json"), "audit.json": sha(audit)},
        ),
        "发稿文件变化",
    )
    inputs = folder / "input"
    for name in ("facts.yaml", "case.yaml"):
        require(read(inputs / name) == read(issue / name), "归档输入不符 " + name)
    db = read(issue / "db.yaml")
    for fact in db["facts"].values():
        if fact.get("kind") == "result":
            require(
                sha(local(inputs, fact["source"])) == fact["evidence"], "实测依据不符"
            )
    facts = read(inputs / "facts.yaml")
    check_form(folder, facts)
    require(read(inputs / "selection.yaml")["version"] == db["version"], "选材版本不符")
    changes = read(issue / "changes.json")
    codes = read(inputs / "case.yaml")["books"]
    prepared = read(issue / "prepared.json")
    require(
        codes == report["books"] == prepared["books"]
        and len(set(codes)) == len(codes)
        and set(changes) == set(codes),
        "编制计划与已审册次不一致",
    )
    upgrade = bool(facts["intake"]["previous"])
    required = {"index.csv"}
    if len(codes) > 1:
        required.update(["reading.json", "groups.json"])
    for code in codes:
        required.update(
            code + suffix for suffix in (".auto.md", ".md", ".plan.yaml", ".audit.json")
        )
        required.update(
            [f"drafts/{code}.docx", f"word/{code}.docx", f"word/{code}.pdf"]
        )
        if upgrade:
            required.add(code + ".returned.md")
    require(required <= report["hashes"].keys(), "缺少发稿必备文件")
    for code in codes:
        plan = read(inputs / (code + ".yaml"))
        require(
            draft(code, bind_fields(plan, db)) == text(issue / (code + ".auto.md")),
            "输入方案不能重建自动稿 " + code,
        )
        require(
            plan["links"] == read(issue / (code + ".plan.yaml"))["links"],
            "缺少对应章节引用 " + code,
        )
        require(bool(changes[code]) == upgrade, "回传记录与换版状态不符 " + code)
        if upgrade:
            require(
                sha(local(folder, "returns/" + code + ".docx"))
                == changes[code]["returned"],
                "缺对应回传原件 " + code,
            )
    return {k: db[k] for k in ("project", "client", "version")}


def seal(folder, receipt):
    require(not receipt.resolve().is_relative_to(folder.resolve()), "核验清单须另存")
    manifest = files(folder)
    data = {
        "identity": verify_issue(folder),
        "environment": installation(),
        "files": manifest,
    }
    save(receipt, data)
    return {
        "identity": data["identity"],
        "receipt": sha(receipt),
        "files": len(manifest),
    }


def environment_error(expected, actual):
    details = ["请按清单恢复工具、依赖及模板版本"]
    if not isinstance(expected, dict):
        return details[0]

    def show(value):
        if value is None:
            return "缺少"
        if isinstance(value, str) and re.fullmatch(r"[0-9][\w.!+-]{0,63}", value):
            return value
        return "版本异常"

    def compare(label, before, now):
        if before != now:
            details.append(f"{label} 期望 {show(before)}，实际 {show(now)}")

    compare("Python", expected.get("python"), actual.get("python"))
    before, now = expected.get("dependencies", {}), actual.get("dependencies", {})
    if isinstance(before, dict):
        for name in sorted(k for k in before.keys() | now.keys() if isinstance(k, str)):
            label = name if re.fullmatch(r"[\w.-]{1,80}", name) else "未知依赖"
            compare(label, before.get(name), now.get(name))

    before, now = expected.get("skill", {}), actual.get("skill", {})
    if isinstance(before, dict):
        groups = {}
        for name in sorted(k for k in before.keys() | now.keys() if isinstance(k, str)):
            if name not in now:
                change = "缺少"
            elif name not in before:
                change = "多余"
            elif before[name] != now[name]:
                change = "内容变化"
            else:
                continue
            label = "模板" if name.startswith("templates/") else "工具"
            if not re.fullmatch(r"(?:scripts/|templates/|references/)?[\w. ()-]{1,160}", name):
                name = "[路径已隐藏]"
            groups.setdefault(label + change, []).append(name)
        for label, names in groups.items():
            summary = "、".join(names[:5])
            if len(names) > 5:
                summary += f"（另有 {len(names) - 5} 项）"
            details.append(f"{label} {summary}")
    return "；".join(details)


def restore(folder, receipt, expected, dest):
    require(
        not dest.exists() and not dest.resolve().is_relative_to(folder.resolve()),
        "请在档案外选择新目录",
    )
    require(sha(receipt) == expected, "外部核验摘要不符")
    data = read(receipt)
    require(files(folder) == data["files"], "项目档案有增删改")
    actual = installation()
    if actual != data["environment"]:
        raise ValueError(environment_error(data["environment"], actual))
    shutil.copytree(folder, dest, symlinks=True)
    require(
        files(dest) == data["files"] and verify_issue(dest) == data["identity"],
        "复制复验失败，保留原档，勿使用副本",
    )
    return data["identity"]


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    commands = parser.add_subparsers(dest="action", required=True)
    inspect = commands.add_parser("schema")
    inspect.add_argument("database", type=Path)
    inspect.add_argument("output", type=Path)
    inspect.add_argument("tables", nargs="+")
    inspect.add_argument("--dictionary", type=Path)
    for action in ("seal", "restore"):
        cmd = commands.add_parser(action)
        cmd.add_argument("folder", type=Path)
        cmd.add_argument("receipt", type=Path)
        if action == "restore":
            cmd.add_argument("digest")
            cmd.add_argument("destination", type=Path)
    args = parser.parse_args()
    if args.action == "schema":
        data = schema(args.database, args.tables)
        save(args.output, data)
        if args.dictionary:
            dictionary(data, args.dictionary)
        return {"tables": len(args.tables), "evidence": sha(args.output)}
    if args.action == "seal":
        return seal(args.folder, args.receipt)
    return restore(args.folder, args.receipt, args.digest, args.destination)


if __name__ == "__main__":
    try:
        print(json.dumps(main(), ensure_ascii=False, indent=2))
    except (OSError, ValueError, KeyError, TypeError, sqlite3.Error, BadZipFile) as exc:
        raise SystemExit("未完成，请保留原档核对：" + str(exc)) from exc
