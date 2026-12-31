"""Read actual Word and printed pages independently of the writing pass."""

import argparse
import sys
from pathlib import Path

import pymupdf
from docx import Document

sys.path.insert(0, str(Path(__file__).resolve().parents[2] / "software-docs/scripts"))
from hashlib import sha256

from acceptance import compare_body, native_layout
from baseline import local, require, sha
from briefs import CASES, persist, printable
from check import verify
from flow import view
from forms import library, read
from intake import unresolved
from rules import PACK, outline
from word import sample_styles


def check_objects(doc, root, kind, sections, pages):
    graphic = {"SRS": "3.3.1", "IDD": "3.1", "SUM": "3.4", "SSDD": "4.3.1"}.get(kind)
    pics = doc.inline_shapes
    require(len(pics) == int(bool(graphic)), "图数量不符")
    if graphic:
        shape = pics[0]._inline
        rid = shape.xpath(".//a:blip/@r:embed")[0]
        require(
            sha256(doc.part.related_parts[rid].blob).hexdigest()
            == sha(root / "route.png"),
            "图形已变化",
        )
        bounds = [
            (page.rect, pymupdf.Rect(info["bbox"]))
            for page in pages
            for info in page.get_image_info()
        ]
        require(
            len(bounds) == 1 and bounds[0][0].contains(bounds[0][1]), "打印图形异常"
        )
        items = sections[graphic][1]
        require(items.count(None) == 1, "图形未定位")
        items[items.index(None)] = "接口路径见图。"
    maths = doc._element.xpath("//m:oMath")
    require(len(maths) == int(kind == "STR"), "公式数量不符")
    if maths:
        value = "".join(maths[0].xpath(".//*[local-name()='t']/text()"))
        require(
            value == "3 ÷ 3 × 100% = 100%"
            and any(
                value.replace(" ", "") in page.get_text().replace(" ", "")
                for page in pages
            ),
            "实测比例不符",
        )
        siblings = maths[0].xpath("ancestor::*[local-name()='p'][1]")[0]
        require(
            "源码" in "".join(siblings.getprevious().itertext())
            and "接口观察记录" in "".join(siblings.getnext().itertext()),
            "公式位置异常",
        )
        sections["5"][1].insert(2, "样例符合率计算式")


def examine(folder):
    root = folder / "suite"
    db = library(folder / "facts.yaml")
    reg = read(root / "register.json")
    code = db["project"]
    case = CASES[code]
    require(
        not unresolved(db) and reg["facts"] == sha(folder / "facts.yaml"),
        "事实库变化或未决",
    )
    for name, data in db["intake"]["files"].items():
        require(
            sha(local(folder / "inputs", name)) == data["sha256"], "材料变化 " + name
        )
    log = read(folder / "log.json")
    require(
        sha(folder / "log.json") == db["execution"]
        and log["source"] == sha(folder / "inputs" / case["module"]),
        "日志变化",
    )
    require(
        log["actual"] == [x[1] for x in case["cases"]]
        and log["version"] == db["version"],
        "实测异常",
    )
    cfg = sample_styles(root / "template.docx")
    theme = read(root / "theme.yaml")
    output = {}
    paths = {}
    require(reg["documents"].keys() == read(PACK)["documents"].keys(), "文种缺漏")
    for kind, record in reg["documents"].items():
        stem = record["file"]
        source = root / "plans" / (stem + ".json")
        plan = read(source)
        require(
            record["plan"] == sha(source)
            and record["draft"] == sha(root / "final" / (stem + ".md"))
            and record["input"] == sha(root / "input" / (stem + ".docx")),
            "成品依据变化",
        )
        if plan.get("manual"):
            require(
                sha(folder / "manual" / (stem + ".docx")) == plan["manual"]["sha256"],
                "人工稿变化",
            )
        path = root / "rendered" / (stem + ".docx")
        pdf = path.with_suffix(".pdf")
        doc = Document(path)
        result = verify(
            kind, folder / "facts.yaml", source, path, pdf, sources=folder / "inputs"
        )
        errors = result["issues"]
        order = outline(kind, plan)
        errors.extend(native_layout(path, pdf, order))
        live = sample_styles(path)
        require(
            all(
                abs(a - b) < 0.1
                for a, b in zip(cfg["margins"], live["margins"], strict=True)
            )
            and all(
                live[k] == cfg[k] for k in ["font", "heading", "size", "line", "latin"]
            ),
            stem + " 样式不符",
        )
        require(any(p.style.name == "SD Body" for p in doc.paragraphs), "缺正文样式")
        sections, comments = view(path, plan["links"], captions=True)
        require(
            not comments
            and not result.get("hidden_check")
            and not result.get("check_sources"),
            stem + " 批注、隐藏或缺来源",
        )
        with pymupdf.open(pdf) as pages:
            check_objects(doc, root, kind, sections, pages)
            visible = ["".join(p.get_text().split()) for p in pages]
            require(
                code + "-" + kind in visible[0]
                and db["version"] in visible[0]
                and all(code + "-" + kind in q for q in visible[1:]),
                stem + " 标识版本页眉异常",
            )
        compare_body(kind, plan, db, PACK, sections, errors, errors)
        if code == "PV" and kind in ("SRS", "SDD", "IDD"):
            require(
                any(
                    "构造 Version 对象" in p.text and "str()" in p.text
                    for p in doc.paragraphs
                ),
                "须区分构造结果和字符串转换",
            )
        if kind not in ("DBDD", "FSM"):
            cells = [[c.text for c in row.cells] for row in doc.tables[-1].rows]
            require(
                cells[1:]
                == [[f"R{i}", "IF-01", "U-01", f"TC{i}"] for i in range(1, 4)],
                "反向索引异常",
            )
            require(
                doc.tables[-1].cell(0, 0)._tc.xpath("w:tcPr/w:shd/@w:fill")
                == [theme["shade"]],
                "表头样式不符",
            )
        for i, (value, want) in enumerate(case["cases"], 1):
            if kind == "STR":
                require(
                    sections["5"][1][-1][i]
                    == [f"TC{i}", printable(value), want, log["actual"][i - 1]],
                    "实测表与日志不符",
                )
            if kind == "STD":
                require(
                    sections[f"4.test.tc{i}.4"][1] == [want]
                    and sections[f"4.test.tc{i}.3"][1] == [printable(value)],
                    "用例与预期不符",
                )
            if kind == "SRS":
                require(
                    db["facts"][f"R{i}"]["value"] in sections["3.2.cap"][1],
                    "需求正文不符",
                )
        require(not errors, stem + str(errors))
        for entry in result["coverage"]:
            for ref in entry["sources"]:
                require(entry["block"] in result["reverse"][ref], "章节反查缺失")
                paths.setdefault(ref, []).append(
                    [kind, entry["section"], entry["block"]]
                )
        output[kind] = {
            "docx": sha(path),
            "pdf": sha(pdf),
            "pages": len(visible),
            "headings": len(order),
            "style": live,
            "review": result["guide"],
            "manual": plan.get("manual"),
            "exceptions": result.get("check_exceptions", []),
        }
    require(paths.keys() == db["facts"].keys(), "未追踪事实")
    return {
        "id": [code, db["client"], db["version"]],
        "inputs": reg,
        "reverse": paths,
        "documents": output,
    }


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("folder", type=Path)
    args = parser.parse_args()
    report = examine(args.folder)
    persist(args.folder / "checked.json", report)
    print(report["id"], sum(d["pages"] for d in report["documents"].values()))
