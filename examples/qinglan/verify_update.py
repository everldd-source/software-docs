"""Check both generations, including negative tests on actual saved Word fields."""

import json
import sys
import tempfile
from pathlib import Path
from zipfile import ZipFile

from docx import Document
from upgrade import ACTION, EX, HELP, NOTE

sys.path.insert(0, str(EX.parents[1] / "software-docs/scripts"))
from acceptance import batch, document_values, match_binding, validate_locations
from baseline import require, sha
from flow import view
from forms import read
from rules import blocks


def reject(fn, *args):
    try:
        fn(*args)
    except ValueError as err:
        return str(err)
    raise AssertionError("错误样本未被拒绝")


def mutate(file, dest, rule, values):
    doc = Document(file)
    value = str(values[rule["object"]][rule["field"]])
    if "row" in rule:
        hits = []
        for table in doc.tables:
            head = [c.text for c in table.rows[0].cells]
            if not (set(rule["row"]) | {rule["column"]}) <= set(head):
                continue
            for row in table.rows[1:]:
                cells = dict(zip(head, row.cells, strict=True))
                if all(cells[k].text == str(v) for k, v in rule["row"].items()):
                    hits.append(cells[rule["column"]])
        require(len(hits) == 1 and hits[0].text == value, "试验行不唯一")
        hits[0].text = "错误值"
    else:

        def line(x):
            return rule.get("prefix", "") + x + rule.get("suffix", "")

        matches = [p for p in doc.paragraphs if p.text == line(value)]
        require(len(matches) == 1, "试验段落不唯一")
        matches[0].text = line("错误值")
    doc.save(dest)


def check(previous, folder, tmp):
    package = folder / "青岚模拟项目及20类文档.zip"
    with ZipFile(folder / "增量演练证据.zip") as proof:
        require(proof.testzip() is None, "增量证据损坏")
        changes = json.loads(proof.read("变更.json"))
        require(sha(previous) == changes["previous"], "历史交付包改变")
        require(NOTE in proof.read("同格冲突-禁止发布.md").decode(), "冲突副本丢失")
    with ZipFile(package) as archive:
        require(archive.testzip() is None, "包损坏")
        archive.extractall(tmp)
    manifest = read(tmp / "manifest.json")
    evidence = tmp / "证据"
    result = batch(tmp / "manifest.json")
    require(result == read(evidence / "batch.json"), "复查不一致")
    require(
        not result["issues"]
        and result["pending"] == ["STR check_exceptions ['4.t.2', '4.t.3']"],
        "额外问题",
    )
    model = read(evidence / "model.json")
    ledger = read(evidence / "ledger.json")
    values = document_values(model, result["results"])
    require(
        len(result["documents"]) == 20 and result["results"]["TC05/2"] == "NONE",
        "交付不完整",
    )
    require(model["version"] == "V1.1" and model["build"] == "BL02/R02", "版本不符")
    old = ZipFile(previous)
    with old:
        before = json.loads(old.read("证据/run.json"))
        after = read(evidence / "run.json")
        for name in ("contract.md", "ql.py", "qualify.py", "scale.hex"):
            same = before["baseline"][name] == after["baseline"][name]
            require(same == (name == "scale.hex"), "构建差异不符")
        require(len(before["steps"]) == len(after["steps"]) == 17, "步骤缺失")
        for idx, (a, b) in enumerate(zip(before["steps"], after["steps"], strict=True)):
            for key in [
                "case",
                "step",
                "command",
                "rc",
                "before",
                "after",
                "stderr",
                "stdout",
                "expect",
            ]:
                if idx == 16 and key in ("stdout", "expect"):
                    require(
                        (a[key].strip(), b[key].strip()) == ("MISS", "NONE"),
                        "返回码变更错误",
                    )
                else:
                    require(a[key] == b[key], "无关行为变化 " + key)
        data = {}
        for code, ref in manifest["documents"].items():
            src = tmp / ref["docx"]
            require(sha(src) == sha(folder / ref["docx"]), "外置 Word 不同")
            plan = read(tmp / manifest["files"][ref["plan"]]["path"])
            md = "证据/文稿与计划/" + src.stem + ".md"
            prev = blocks(old.read(md).decode())
            current = blocks((tmp / md).read_text("utf8"))
            altered = {k for k in prev if prev[k] != current[k]}
            wanted = set(changes["automatic"][code])
            if code in changes["manual"]:
                wanted.add(changes["manual"][code])
            require(
                altered == wanted and prev.keys() == current.keys(),
                "非目标章节改变 " + code,
            )
            content = "\n".join(current.values())
            require(
                "V1.1" in content
                and "BL02" in content
                and "MISS" not in content
                and NOTE not in content,
                "旧值或冲突残留",
            )
            if code == "SUM":
                require(
                    HELP in content and "|NONE|未查到|" in content, "漏人工说明或返回码"
                )
            if code == "DBDD":
                require(
                    "|SW05|" + ACTION + "|未命中返回 NONE|TC05|" in content,
                    "表格合并错误",
                )
            rules = [r for r in model["bindings"] if r["document"] == code]
            report = result["documents"][code]
            require(
                len(rules) == report["fields"] and all(report["trace"].values()),
                "位置或追踪不全",
            )
            # Remove the entire type, duplicate a location, and move one binding.
            rule = next(r for r in rules if not r.get("title"))
            others = [r for r in model["bindings"] if r["document"] != code]
            for bindings in [
                others,
                model["bindings"] + [rule],
                others + [dict(r, block="1.3") if r is rule else r for r in rules],
            ]:
                reject(validate_locations, dict(model, bindings=bindings), ledger)
            dest = tmp / "mutated.docx"
            mutate(src, dest, rule, values)
            sections, _ = view(dest, plan["links"], captions=True)
            error = reject(match_binding, sections, rule, values)
            require(
                error.startswith(
                    rule["block"] + " " + rule["object"] + "." + rule["field"]
                ),
                "定位偏差",
            )
            data[code] = {
                "fields": len(rules),
                "changed": len(altered),
                "unchanged": len(prev) - len(altered),
                "negative": error,
                "trace": report["trace"],
            }
    return {
        "batch": result["batch"],
        "sha256": sha(package),
        "documents": data,
        "pending": result["pending"],
        "source": changes["source"],
        "facts": changes["facts"]["changes"],
    }


if __name__ == "__main__":
    old, folder, out = (Path(arg).resolve() for arg in sys.argv[1:])
    with tempfile.TemporaryDirectory(dir=EX.parents[1] / "build/tests") as tmp:
        verification = check(old, folder, Path(tmp))
    with out.open("x", encoding="utf8") as f:
        json.dump(verification, f, ensure_ascii=False, indent=2)
    print(
        verification["batch"], len(verification["documents"]), verification["pending"]
    )
