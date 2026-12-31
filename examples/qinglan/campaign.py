"""Isolated QL simulation. Run each client and edition in a fresh process."""

import json
import subprocess
import sys
from pathlib import Path

from docx import Document

EX = Path(__file__).resolve().parent
TOOLS = EX.parents[1] / "software-docs/scripts"
sys.path.insert(0, str(TOOLS))
from baseline import require, sha
from customer import PROFILES, audit_template, edit, scope, template
from objects import observed, transfer
from word import save


def fixture(path, client, n):
    # Recreate only known, versioned demo sources. No code from user documents.
    require(client in PROFILES and n in (1, 2, 3), "未知演练批次")
    for name in ("contract.md", "ql.py", "qualify.py", "scale.hex"):
        data = (EX / name).read_bytes()
        if name != "scale.hex":
            data = data.replace(b"V1.0", f"V1.{n}".encode()).replace(
                b"BL01", f"BL{n + 1:02}".encode()
            )
            data = data.replace(b"MISS", b"NONE" if n == 1 else b"VOID")
            if n == 3:
                data = data.replace(b"DUP", b"SAME")
        target = path / name
        if not target.exists():
            with target.open("xb") as f:
                f.write(data)
        require(target.read_bytes() == data, "模拟来源与预期不符 " + name)
    sys.path.insert(0, str(path))
    try:
        import qualify
    finally:
        sys.path.pop(0)
    require(qualify.ROOT == path, "请分进程执行版本演练")
    qualify.CLIENT = client


def prepare(root, client, n):
    work = root / client / str(n)
    work.mkdir(parents=True)
    fixture(work, client, n)
    import books
    from baseline_data import dump, records
    from rules import guide

    logfile = work / "run.json"
    with logfile.open("xb") as f:
        subprocess.run(
            [sys.executable, "-B", str(work / "qualify.py")],
            cwd=work,
            stdout=f,
            check=True,
        )
    log = books.load_log(logfile)
    require(
        books.EDITION == n
        and log["steps"][-1]["stdout"].strip() == ("NONE" if n == 1 else "VOID")
        and log["steps"][-3]["stdout"].strip() == ("SAME" if n == 3 else "DUP"),
        "返回码与本轮预期不同",
    )
    records(log)
    form = work.parent / "template.docx"
    if n == 1:
        template(form, client)
    audit_template(form)
    plans = {code: books.plan_for(code, log) for code in books.PACKET}
    for code, p in plans.items():
        guide(code, p)
    books.generate(work / "auto", log, plans, form)
    if n == 1:
        return
    for name in ["draft", "rendered", "human"]:
        (work / name).mkdir()
    prior = work.parent / str(n - 1)
    info = {
        "client": client,
        "version": books.VERSION,
        "template": sha(form),
        "log": sha(logfile),
        "objects": {},
    }
    for new in sorted((work / "auto").glob("*.docx")):
        code = new.stem[2:]
        original = prior / "auto" / new.name
        source = prior / ("rendered" if n == 3 else "auto") / new.name
        key = scope(client, code)
        human = work / "human" / new.name
        d = Document(source)
        if n == 3:
            previous = json.loads((prior / "migration.json").read_text("utf8"))[
                "objects"
            ][code]
            require(
                sha(prior / "human" / new.name) == previous["human"], "上轮人工稿被改写"
            )
            require(
                observed(d, key) == observed(Document(prior / "human" / new.name), key),
                "上轮渲染对象变化 " + code,
            )
        edit(d, client, code, n)
        save(d, human)
        dest = work / "draft" / new.name
        moved = transfer(original, human, new, key, dest)
        require(moved["transferred"] == ["handover"], "对象迁移不完整")
        info["objects"][code] = dict(
            moved,
            original=sha(original),
            human=sha(human),
            source=sha(source),
            fresh=sha(new),
        )
    dump(work / "migration.json", info)
    print(client, books.VERSION, len(info["objects"]), flush=True)


if __name__ == "__main__":
    task, folder, client, edition = sys.argv[1:]
    root = Path(folder).resolve()
    n = int(edition)
    if task == "prepare":
        prepare(root, client, n)
    else:
        raise ValueError(task)
