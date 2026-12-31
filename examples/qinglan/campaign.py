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
    require(client in PROFILES and n in (1, 2, 3, 4, 5, 6), "未知演练批次")
    for name in ("contract.md", "ql.py", "qualify.py", "scale.hex"):
        data = (EX / name).read_bytes()
        if name != "scale.hex":
            data = data.replace(b"V1.0", f"V1.{n}".encode()).replace(
                b"BL01", f"BL{n + 1:02}".encode()
            )
            data = data.replace(b"MISS", b"NONE" if n == 1 else b"VOID")
            if n >= 3:
                data = data.replace(b"DUP", b"HELD" if n >= 5 else b"SAME")
            if n >= 4:
                data = data.replace(b"VOID", b"EMPTY" if n == 6 else b"NULL")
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


def prepare(
    root,
    client,
    n,
    *,
    plain=False,
    extended=False,
    native=False,
    portfolio=False,
    packets=False,
):
    first = 3 if plain else 1
    require(n in range(first, first + (4 if extended else 3)), "轮次不符")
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
        and log["steps"][-1]["stdout"].strip()
        == {1: "NONE", 2: "VOID", 3: "VOID", 4: "NULL", 5: "NULL", 6: "EMPTY"}[n]
        and log["steps"][-3]["stdout"].strip()
        == {1: "DUP", 2: "DUP", 3: "SAME", 4: "SAME", 5: "HELD", 6: "HELD"}[n],
        "返回码与本轮预期不同",
    )
    records(log)
    form = work.parent / "template.docx"
    if n == first:
        template(form, client)
    audit_template(form)
    plans = {code: books.plan_for(code, log) for code in books.PACKET}
    for code, p in plans.items():
        guide(code, p)
    books.generate(work / "auto", log, plans, form, plain=plain)
    if n == first:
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
    if extended:
        (work / "decisions").mkdir()
    for new in sorted((work / "auto").glob("*.docx")):
        code = new.stem[2:]
        original = prior / "auto" / new.name
        source = prior / ("rendered" if n >= first + 2 else "auto") / new.name
        key = scope(client, code)
        human = work / "human" / new.name
        d = Document(source)
        if n >= first + 2:
            previous = json.loads((prior / "migration.json").read_text("utf8"))[
                "objects"
            ][code]
            require(
                sha(prior / "human" / new.name) == previous["human"], "上轮人工稿被改写"
            )
            from unmarked import snapshot

            inspect = snapshot if plain else lambda doc, key=key: observed(doc, key)
            require(
                inspect(d) == inspect(Document(prior / "human" / new.name)),
                "上轮渲染对象变化 " + code,
            )
        dest = work / "draft" / new.name
        if plain:
            from field_trial import revise
            from unmarked import reconcile

            revise(d, client, new.name[0], n)
            decision = None
            if extended:
                from hashlib import sha256

                from complex_trial import annotate
                from unmarked import proposal

                payload = annotate(d, client, code, n)
                if native:
                    from drawing_trial import revise_native

                    binary = revise_native(d, client, code, n, portfolio=portfolio)
                    if packets:
                        import packet_trial

                        evidence = packet_trial.revise(d, client, code, n)
            save(d, human)
            if extended:
                decision = proposal(original, human, new)
                rows = decision["candidates"][1]["rows"]
                if packets:
                    actual = rows[-1]["content"]["attachments"]
                    require(
                        [(v["name"], v["text"].encode()) for v in actual]
                        == list(evidence.items()),
                        "交接包错配",
                    )
                    rows = rows[:-1]
                if native:
                    require(
                        rows[-1]["content"]["attachments"][0]["xls"]
                        == sha256(binary).hexdigest(),
                        "二进制附件数据变化",
                    )
                record = rows[-2 if native else -1]["content"]["attachments"]
                require(
                    len(record) == 1
                    and record[0]["xlsx"] == sha256(payload).hexdigest(),
                    "附件与模拟来源不一致",
                )
                decision["approved"] = True
                dump(work / "decisions" / (code + ".json"), decision)
            moved = reconcile(original, human, new, dest, decision=decision)
            require(len(moved["changes"]) == 1, "应有一组现场改动")
        else:
            edit(d, client, code, n)
            save(d, human)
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
    if task in ("prepare", "unmarked", "extended", "native", "portfolio", "packets"):
        prepare(
            root,
            client,
            n,
            plain=task != "prepare",
            extended=task in ("extended", "native", "portfolio", "packets"),
            native=task in ("native", "portfolio", "packets"),
            portfolio=task in ("portfolio", "packets"),
            packets=task == "packets",
        )
    else:
        raise ValueError(task)
