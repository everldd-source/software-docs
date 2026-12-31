"""Re-open customer campaigns, challenge the semantic checks and package verified pairs."""

import json
import sys
import tempfile
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile

import pymupdf
from campaign import EX, fixture
from docx import Document
from docx.oxml.ns import qn

sys.path.insert(0, str(EX.parents[1] / "software-docs/scripts"))
from baseline import require, sha
from customer import PROFILES, scope
from objects import observed, query, regions
from semantics import audit_prose, statements
from unmarked import snapshot


def policies(docs):
    return [
        {
            "id": "SW05",
            "kind": "code",
            "source": "TC05/2",
            "step": "TC05/2",
            "required": list(docs),
            "terms": [
                "未命中",
                "找不到盒号",
                "未查到盒号",
                "查询无结果",
                "查无此盒",
                "盒号不存在",
                "查询不到记录",
                "空集",
                "输入不存在的 B0008",
            ],
        },
        {
            "id": "SW04",
            "kind": "code",
            "source": "TC04/1",
            "step": "TC04/1",
            "required": list(docs),
            "terms": [
                "重复登记",
                "重复提交",
                "再次录入同一盒号",
                "再次登记",
                "第二次登记",
                "同号重录",
                "插入冲突",
            ],
        },
        {
            "id": "SW04.write",
            "kind": "action",
            "source": "SYS04",
            "value": False,
            "terms": ["重复登记", "重复提交", "再次登记", "同号重录", "重复录入"],
            "opposites": [
                "保留原值",
                "保持原值",
                "原值保持",
                "保留首条",
                "原值仍为",
                "原重量不变",
            ],
            "verbs": [
                "覆盖原值",
                "改写旧值",
                "覆盖原记录",
                "覆盖首条",
                "覆盖原重量",
                "覆盖已有记录",
                "替换原值",
            ],
        },
        {
            "id": "SW01.max",
            "kind": "quantity",
            "source": "SYS01",
            "unit": "g",
            "value": 5000,
            "terms": [
                "默认上限",
                "解码后上限",
                "最大合法重量",
                "默认镜像上限",
                "量程上限",
                "最大允许重量",
            ],
            "required": ["FSM"],
        },
        {
            "id": "T01",
            "kind": "verdict",
            "source": "T01/17",
            "steps": 17,
            "terms": ["五例17步", "17个步骤", "全部测试", "本轮测试"],
            "required": ["SDSR"],
        },
    ]


def verify(work, client, n, dest):
    from baseline_data import dump, stage
    from books import PACKET, SCOPE
    from review import check_set, load_log, summary
    from rules import blocks

    plain = n >= 4
    form = work.parent / "template.docx"
    data = json.loads((work / "migration.json").read_text("utf8"))
    log = load_log(work / "run.json")
    require(
        data["client"] == client
        and data["version"] == SCOPE["version"]
        and data["log"] == sha(work / "run.json")
        and data["template"] == sha(form),
        "客户、版本、模板或日志不符",
    )
    label, color, _, font, margin = PROFILES[client]
    prior = work.parent / str(n - 1)
    oldlog = json.loads((prior / "run.json").read_text("utf8"))
    changed = [
        (a["case"], a["step"], a["stdout"].strip(), b["stdout"].strip())
        for a, b in zip(oldlog["steps"], log["steps"], strict=True)
        if a["stdout"] != b["stdout"]
    ]
    require(
        changed
        == [
            {
                2: ("TC05", 2, "NONE", "VOID"),
                3: ("TC04", 1, "DUP", "SAME"),
                4: ("TC05", 2, "VOID", "NULL"),
                5: ("TC04", 1, "SAME", "HELD"),
            }[n]
        ],
        "软件行为变化超出约定",
    )
    require(
        oldlog["baseline"]["scale.hex"] == log["baseline"]["scale.hex"]
        and all(
            oldlog["baseline"][name] != log["baseline"][name]
            for name in ("ql.py", "qualify.py", "contract.md")
        ),
        "基线变更不符",
    )
    folder = work / "rendered"
    with tempfile.TemporaryDirectory(dir=work) as tmp:
        scratch = Path(tmp)
        reports = check_set(scratch, folder, log)
        require(not any(r["issues"] for r in reports.values()), "分册核查异常")
        expected = {}
        for name in reports:
            code = name[2:]
            entry = data["objects"][code]
            filename = name + ".docx"
            key = scope(client, code)
            manual = work / "human" / filename
            for which, source in {
                "human": manual,
                "fresh": work / "auto" / filename,
                "original": prior / "auto" / filename,
                "source": prior / ("rendered" if n in (3, 5) else "auto") / filename,
            }.items():
                require(sha(source) == entry[which], "三方输入变化 " + which)
            doc = Document(scratch / filename)
            if plain:
                from field_trial import NOTES

                expected[code] = snapshot(Document(manual))
                require(
                    not doc._element.body.xpath(".//w:sdt")
                    and snapshot(doc)
                    == expected[code]
                    == snapshot(Document(work / "draft" / filename)),
                    "无标记改动未保留 " + code,
                )
                item, addition = expected[code]
                require(
                    NOTES[ord(name[0]) - 65] in addition["paragraphs"][0]
                    and addition["math"]
                    == (["1250 g = 1.25 kg"] if n == 4 else ["2500 g = 2.5 kg"])
                    and addition["paragraphs"][0].count("已复读") == n - 4,
                    "新增段落或公式错配",
                )
                note = "值班复读" if client == "lake" else "交班确认"
                italic = "逐盒核实"
                initial = snapshot(Document(work / "auto" / filename))[0]
            else:
                expected[code] = observed(Document(manual), key)
                require(
                    observed(doc, key)
                    == expected[code]
                    == observed(Document(work / "draft" / filename), key),
                    "人工稿未保留 " + code,
                )
                item = expected[code]["handover"]
                note = "双人复读盒号" if client == "lake" else "交班复核原值"
                italic = "逐项核实"
                initial = observed(Document(work / "auto" / filename), key)["handover"]
            text = "".join(item["paragraphs"])
            require(
                text.count(note) == 1
                and text.count(italic) == n % 2
                and item["spans"] == ["2"]
                and item["math"] == ["5 kg = 5000 g"]
                and len(item["media"]) == 1
                and item["media"] != initial["media"],
                "合并表、公式或图片缺失",
            )
            require(
                any(
                    note in v and props.get("b") == "1" and props.get("color") == color
                    for _, props, v in item["formatting"]
                ),
                "强调格式丢失",
            )
            if n % 2:
                require(
                    any(
                        italic in v and props.get("i") == "1"
                        for _, props, v in item["formatting"]
                    ),
                    "斜体丢失",
                )
            heading = doc.styles["Heading 1"]
            require(
                doc.core_properties.subject == client
                and str(heading.font.color.rgb) == color
                and heading.element.rPr.rFonts.get(qn("w:eastAsia")) == font
                and all(
                    abs(s.left_margin.mm - margin) < 0.1
                    and label in s.header.paragraphs[0].text
                    for s in doc.sections
                ),
                "客户模板错配 " + name,
            )
            with pymupdf.open(folder / (name + ".pdf")) as pdf:
                pages = ["".join(p.get_text().split()) for p in pdf]
                require(
                    label in pages[0]
                    and all(label in page for page in pages[1:])
                    and note in pages[1],
                    "PDF 缺客户标识或人工修改 " + name,
                )
                require(
                    not any(
                        other[0] in "".join(pages)
                        for cid, other in PROFILES.items()
                        if cid != client
                    ),
                    "客户串稿",
                )
            require(len(doc.tables[0].rows) == n + 2, "历史版本数不符")
            md = blocks((scratch / (name + ".md")).read_text("utf8"))
            require(
                all(
                    not any(
                        stale in body
                        for stale in (
                            ["MISS", "NONE", "BL02", "BL01"]
                            + (["DUP"] if n >= 3 else [])
                            + (["VOID"] if n >= 4 else [])
                            + (["SAME"] if n >= 5 else [])
                        )
                    )
                    for body in md.values()
                ),
                "正文残留旧值",
            )
        package = scratch / "package"
        rules = [] if plain else policies(PACKET)
        result = stage(
            package,
            scratch,
            folder,
            work / "run.json",
            reports,
            objects=None if plain else expected,
            unmarked=expected if plain else None,
            semantics=rules,
            template=form,
        )
        negative = {}
        for name in reports:
            code = name[2:]
            doc = Document(scratch / (name + ".docx"))
            if plain:
                query(doc.tables[1]._tbl, ".//m:t")[0].text = "5 kg = 500 g"
                bad = scratch / "negative.docx"
                doc.save(bad)
                require(snapshot(Document(bad)) != expected[code], "未检出公式篡改")
                negative[code] = "无标记公式篡改已检出"
                continue
            target = next(p for p in doc.paragraphs if "VOID" in p.text)
            target.text = target.text.replace("VOID", "MISS")
            bad = scratch / "negative.docx"
            doc.save(bad)
            policy = dict(rules[0], required=[])
            _, errors, _ = audit_prose(
                [policy], {code: list(statements(bad, []))}, result["results"]
            )
            require(
                any(code + "/" in e and "冲突" in e and "MISS" in e for e in errors),
                "语义错报未定位 " + code,
            )
            region = regions(doc, scope(client, code))["handover"]
            query(region, ".//m:t")[0].text = "5 kg = 500 g"
            doc.save(bad)
            require(
                observed(Document(bad), scope(client, code)) != expected[code],
                "对象篡改漏检",
            )
            negative[code] = errors[0]
        total = sum(len(r["hits"]) for r in result.get("semantics", {}).values())
        semantic_note = (
            "自由文本由 Skill 另行逐段审阅，见配套语义报告"
            if plain
            else f"另按五项策略核对 {total} 处自由文本"
        )
        report = summary(reports, log)
        report += f"\n## {label} · {result['batch']}\n\n全套核对 {sum(r['fields'] for r in result['documents'].values())} 处绑定，{semantic_note}。各册人工交接表按合并关系、文字格式、公式和实际图片内容比对。详细位置见证据目录 batch.json。\n\nSTR 两个零实例组保留待核标记。未做正式签署。语义核查范围以对应记录为准。反例测试与交付件分离。\n"
        (package / "核查报告.md").write_text(report, encoding="utf8")
        dump(
            package / "证据/演练.json",
            {
                "changes": changed,
                "previous_log": sha(prior / "run.json"),
                "inputs": {
                    k: {
                        key: v
                        for key, v in e.items()
                        if key in ("human", "original", "fresh", "source")
                    }
                    for k, e in data["objects"].items()
                },
                "negative": negative,
            },
        )
        dest.mkdir(parents=True, exist_ok=True)
        output = dest / (label + f"-V1.{n}.zip")
        with ZipFile(output, "x", ZIP_DEFLATED) as z:
            for f in sorted(package.rglob("*")):
                if f.is_file():
                    z.write(f, f.relative_to(package))
        print(output, total, sha(output))


if __name__ == "__main__":
    root, c, version, out = sys.argv[1:]
    require(c in PROFILES and version in {"2", "3", "4", "5"}, "演练参数无效")
    base = Path(root).resolve() / c / version
    fixture(base, c, int(version))
    verify(base, c, int(version), Path(out).resolve())
