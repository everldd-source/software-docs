"""Reproduce the synthetic 1.0 -> 1.1 release without touching the old project."""

import json
import os
import subprocess
import sys
import tempfile
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile

from docx import Document

EX = Path(__file__).resolve().parent
TOOLS = EX.parents[1] / "software-docs/scripts"
sys.path.insert(0, str(TOOLS))
from baseline import require, sha
from flow import recover, text
from rules import blocks, draft, guide, impact, merge
from sources import changed, inventory

HELP = "交接时由接班人复述完整盒号。"
ACTION = "按完整盒号查询"
NOTE = "人工建议改为模糊匹配"


def prepare(work):
    for name in ["qualify.py", "contract.md", "ql.py", "scale.hex"]:
        data = (EX / name).read_bytes()
        if name != "scale.hex":
            require(b"MISS" in data, "旧版样例已变更")
            data = (
                data.replace(b"MISS", b"NONE")
                .replace(b"V1.0", b"V1.1")
                .replace(b"BL01", b"BL02")
            )
        (work / name).write_bytes(data)
    # Only import the fixture we just wrote, never import code from the old archive.
    sys.path.insert(0, str(work))
    try:
        import qualify
    finally:
        sys.path.pop(0)
    require(qualify.ROOT == work, "需在独立进程执行演练")
    log = work / "run.json"
    with log.open("xb") as f:
        subprocess.run(
            [sys.executable, "-B", str(work / "qualify.py")],
            check=True,
            cwd=work,
            stdout=f,
        )
    return log


def manual(work, stem, old, src, fresh, proof):
    code = stem.split("-")[1]
    doc = Document(src)
    if code == "SUM":
        p = next(p for p in doc.paragraphs if p.text.startswith("执行 python ql.py -h"))
        p.text += HELP
        target = "3.7"
    else:
        row = next(r for r in doc.tables[-1].rows if r.cells[0].text == "SW05")
        row.cells[1].text = ACTION
        target = "6"
    edited = proof / (stem + "-人工.docx")
    doc.save(edited)
    edited_sha = sha(edited)
    human = proof / (stem + "-回收.md")
    state = recover(old, src, edited, human)
    require(not state["comments"] and not state["review_original_objects"], str(state))
    base = text(old)
    merged, flags = merge(base, text(human), fresh)
    require(not flags, str(flags))
    if code == "SUM":
        require(HELP in merged and "NONE" in merged, "操作说明未合并")
    else:
        require(
            "|SW05|" + ACTION + "|未命中返回 NONE|TC05|" in merged, "同行异格未合并"
        )
        row.cells[2].text = NOTE
        conflict = proof / "同格冲突-人工.docx"
        doc.save(conflict)
        h = proof / "同格冲突-回收.md"
        require(
            not recover(old, src, conflict, h)["review_original_objects"], "回收失败"
        )
        for _ in range(2):
            candidate, flags = merge(base, text(h), fresh)
            require(flags == ["6"] and NOTE in candidate, "同格冲突消失")
        (proof / "同格冲突-禁止发布.md").write_text(candidate, encoding="utf8")
        removed = fresh.replace("|SW05|等值查询|未命中返回 NONE|TC05|", "")
        candidate, flags = merge(base, text(human), removed)
        require(flags == ["6"] and ACTION in candidate, "删行冲突丢失")
    require(merge(fresh, merged, fresh) == (merged, []), "重复更新漂移")
    require(sha(edited) == edited_sha, "人工原件改变")
    require(
        [k for k, b in blocks(merged).items() if blocks(fresh).get(k) != b] == [target],
        "越界修改",
    )
    return target, merged


def simulate(oldzip, dest, work):
    logfile = prepare(work)
    from baseline_data import dump, records
    from books import PACKET, generate, library_data, load_log, plan_for
    from review import deliver

    log = load_log(logfile)
    proof = work / "proof"
    proof.mkdir()
    before = sha(oldzip)
    report = {"previous": before, "manual": {}, "automatic": {}, "unchanged": 0}
    plans = {}
    with ZipFile(oldzip) as old:
        manifest = json.loads(old.read("manifest.json"))
        require(
            [manifest[k] for k in ("project", "client", "version")]
            == ["QL", "demo", "V1.0"],
            "基线归属不符",
        )

        oldroot = work / "old"
        oldroot.mkdir()

        def copy(key):
            item = manifest["files"][key]
            path = oldroot / Path(item["path"]).name
            require(not path.exists(), "基线路径重复")
            path.write_bytes(old.read(item["path"]))
            require(sha(path) == item["sha256"], "旧资料摘要异常 " + key)
            return path

        old_log = json.loads(copy("raw").read_text("utf8"))
        old_log["version"] = "V1.1"
        fake = work / "fake.json"
        dump(fake, old_log)
        try:
            load_log(fake)
        except ValueError as e:
            require("基线" in str(e), "未按构建拦截")
        else:
            raise ValueError("旧版日志被接受")
        for f in ["ql.py", "scale.hex"]:
            path = oldroot / f
            ref = manifest["files"]["运行/" + f]
            path.write_bytes(old.read(ref["path"]))
            require(sha(path) == ref["sha256"], "旧源码摘要错误")
        names = ["ql.py", "scale.hex"]
        code = records(log)[1]["code"]
        report["source"] = changed(
            inventory(oldroot, names),
            inventory(work, names),
            [dict(r, file=Path(r["file"]).name) for r in code],
        )
        require(
            set(report["source"][0]["symbols"]) == {"main", "register"}, "源码定位不符"
        )
        oldfacts = copy("facts")
        newfacts = work / "new.json"
        dump(newfacts, library_data(log))
        oldplans = []
        for code, spec in PACKET.items():
            stem = spec["ref"][0] + "-" + code
            oldplans.append(copy(stem))
            base = copy(stem + ".md")
            plan = plan_for(code, log)
            guide(code, plan)
            fresh = draft(code, plan)
            current = blocks(fresh)
            previous = blocks(text(base))
            require(current.keys() == previous.keys(), "章节对应变化 " + code)
            report["automatic"][code] = [
                k for k in current if current[k] != previous[k]
            ]
            report["unchanged"] += sum(current[k] == previous[k] for k in current)
            if code in {"DBDD", "SUM"}:
                src = work / (stem + ".docx")
                ref = manifest["documents"][code]
                src.write_bytes(old.read(ref["docx"]))
                require(sha(src) == ref["sha256"]["docx"], "旧稿摘要错误")
                key, merged = manual(work, stem, base, src, fresh, proof)
                (proof / (stem + "-自动.md")).write_text(fresh, encoding="utf8")
                report["manual"][code] = key
                plan["body"][key] = blocks(merged)[key].split("\n\n", 1)[1]
                require(blocks(draft(code, plan)) == blocks(merged), "合并稿不一致")
            require(
                "MISS" not in draft(code, plan) and "BL01" not in draft(code, plan),
                "遗留旧值 " + code,
            )
            plans[code] = plan
        effects = impact(oldfacts, newfacts, oldplans)
        effects["review"] = {Path(k).stem: v for k, v in effects["review"].items()}
        require({"SW05", "SYS05", "TC05"} <= set(effects["changes"]), "缺需求影响")
        report["facts"] = effects
    print("Verified upgrade, manual edits, conflicts and replay", flush=True)
    generate(work / "draft", log, plans)
    folder = work / "rendered"
    folder.mkdir()
    subprocess.run(
        [
            "powershell.exe",
            "-NoProfile",
            "-STA",
            "-File",
            str(TOOLS / "render.ps1"),
            "-Batch",
            "-InputDoc",
            str(work / "draft"),
            "-OutputDoc",
            str(folder),
        ],
        check=True,
        env=dict(os.environ, TMP=str(work), TEMP=str(work)),
    )
    deliver(logfile, folder, dest, plans)
    require(before == sha(oldzip), "历史包变化")
    dump(proof / "变更.json", report)
    with ZipFile(dest / "增量演练证据.zip", "x", ZIP_DEFLATED) as z:
        for f in sorted(proof.iterdir()):
            z.write(f, f.name)


if __name__ == "__main__":
    previous, output = (Path(s).resolve() for s in sys.argv[1:])
    require(not output.exists(), "选择新的交付目录")
    tests = EX.parents[1] / "build/tests"
    tests.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(dir=tests) as tmp:
        simulate(previous, output, Path(tmp))
