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
                6: ("TC05", 2, "NULL", "EMPTY"),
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
        extended = (work / "decisions").is_dir()
        approved = {}
        if extended:
            from unmarked import proposal

            for code, spec in PACKET.items():
                filename = spec["ref"][0] + "-" + code + ".docx"
                manual = work / "human" / filename
                proof = json.loads(
                    (work / "decisions" / (code + ".json")).read_text("utf8")
                )
                record = proposal(
                    prior / "auto" / filename, manual, work / "auto" / filename
                )
                record["approved"] = True
                require(proof == record, "批准证据过期")
                approved[code] = snapshot(Document(manual))
        reports = check_set(scratch, folder, log, approved=approved)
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
                "source": prior / ("rendered" if n in (3, 5, 6) else "auto") / filename,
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
                item, addition = expected[code][:2]
                if extended:
                    from hashlib import sha256

                    from complex_trial import workbook

                    packets = len(expected[code]) == 5
                    native = len(expected[code]) in (4, 5)
                    if packets:
                        from packet_trial import materials

                        files = expected[code][4]["attachments"]
                        require(
                            [(f["name"], f["text"].encode()) for f in files]
                            == list(materials(client, code, n).items()),
                            "交接附件内容不符",
                        )
                        nodes = expected[code][3]["floating"][0]["drawing"]["children"][
                            0
                        ]["children"][0]["children"]
                        require(
                            nodes[0]["kind"] == ["triangle", "hexagon", "plus"][n - 4]
                            and nodes[1]["text"] == ["登记"],
                            "缩放子组不符",
                        )
                    if native:
                        last = expected[code][3]
                        caption = ["初次交接", "再次复核", "终次复核"][
                            n - 4
                        ] + " · 保留首次登记值"
                        attachment = last["attachments"][0]
                        if "sheets" in attachment:
                            from drawing_trial import ledger

                            require(
                                attachment["sheets"] == ledger(client, code, n),
                                "历史记录或抽查明细错配",
                            )
                            rows = attachment["sheets"]["登记"]
                            children = last["floating"][0]["drawing"]["children"]
                            require(
                                children[0]["children"][1]["kind"]
                                == ["chevron", "diamond", "rightArrow"][n - 4],
                                "嵌套图元错配",
                            )
                        else:
                            rows = attachment["rows"]
                        require(
                            rows
                            == [
                                ["客户", "文种", "复核轮次"],
                                [client, code, str(n - 3)],
                            ]
                            and len(last["floating"]) == 2
                            and last["paragraphs"][1:] == ["登记", "核对", caption],
                            "嵌入表或浮动图文错配 " + code,
                        )
                    sheet = expected[code][2]
                    blob = workbook(f"{client} / {code} / 第{n - 3}次核对")
                    require(
                        sheet["attachments"][0]["xlsx"] == sha256(blob).hexdigest()
                        and sheet["floating"][0]["positionH"]
                        == ["column", "posOffset", str((100 + 7 * (n - 4)) * 36000)],
                        "附件内容或浮动位置不符",
                    )
                require(
                    NOTES[ord(name[0]) - 65] in addition["paragraphs"][0]
                    and addition["math"]
                    == [
                        {
                            4: "1250 g = 1.25 kg",
                            5: "2500 g = 2.5 kg",
                            6: "3750 g = 3.75 kg",
                        }[n]
                    ]
                    and addition["paragraphs"][0].count("已复读") == int(n >= 5),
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
                and text.count(italic) == (n % 2 if n < 5 else 1)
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
            if n % 2 or n == 6:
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
                if extended:
                    page = pdf[1]
                    boxes = [pymupdf.Rect(i["bbox"]) for i in page.get_image_info()]
                    x = (margin + 100 + 7 * (n - 4)) * 72 / 25.4
                    require(
                        "随附交接单" in pages[1]
                        and len(boxes) == (8 if packets else 6 if native else 3)
                        and (not packets or "交接附件" in pages[1])
                        and (
                            not native
                            or ("登记核对" + "".join(caption.split())) in pages[1]
                        )
                        and sum(
                            abs(b.x0 - x) < 1.5 and abs(b.width - 20 * 72 / 25.4) < 1
                            for b in boxes
                        )
                        == 1
                        and all(
                            page.rect.contains(b)
                            and not any(b.intersects(other) for other in boxes[j + 1 :])
                            for j, b in enumerate(boxes)
                        ),
                        "浮图或附件落页异常 " + name,
                    )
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
                if extended:
                    from complex_trial import workbook

                    for kind in ("浮图移位", "预览替换", "附件替换"):
                        changed_doc = Document(scratch / (name + ".docx"))
                        node = query(changed_doc._element, ".//w:object")[0]
                        if kind == "浮图移位":
                            query(changed_doc._element, ".//wp:posOffset")[
                                0
                            ].text = "777"
                        elif kind == "预览替换":
                            node[-2][0].set(
                                qn("r:id"),
                                query(changed_doc._element, ".//a:blip")[0].get(
                                    qn("r:embed")
                                ),
                            )
                        else:
                            rid = node[-1].get(qn("r:id"))
                            changed_doc.part.rels[rid].target_part._blob = workbook(
                                "其他批次"
                            )
                        changed_doc.save(bad)
                        require(
                            snapshot(Document(bad)) != expected[code], kind + "漏检"
                        )
                        negative[code] += "、" + kind + "已检出"
                    if len(expected[code]) in (4, 5):
                        from binary_sheet import build, office_layout
                        from drawings import primary

                        for kind in ("二进制替换", "组合移位", "文本框改写"):
                            mutant = Document(scratch / (name + ".docx"))
                            body = primary(mutant._element.body)
                            group, textbox = query(body, ".//wp:anchor")[-2:]
                            if kind == "二进制替换":
                                rid = query(body, ".//w:object")[1][-1].get(qn("r:id"))
                                mutant.part.rels[rid].target_part._blob = office_layout(
                                    build([["其他版本"]])
                                )
                            elif kind == "组合移位":
                                query(group, ".//a:xfrm/a:off")[-1].set("x", "12000")
                            else:
                                query(textbox, ".//w:t")[0].text = "其他"
                            mutant.save(bad)
                            require(
                                snapshot(Document(bad)) != expected[code], kind + "漏检"
                            )
                            negative[code] += "、" + kind + "已检出"
                        if len(expected[code]) == 5:
                            for index, label_name in [
                                (2, "文本包替换"),
                                (3, "CSV包替换"),
                            ]:
                                mutant = Document(scratch / (name + ".docx"))
                                obj = query(mutant._element, ".//w:object")[index]
                                part = mutant.part.rels[
                                    obj[-1].get(qn("r:id"))
                                ].target_part
                                from data_package import build as make_package

                                part._blob = make_package(
                                    expected[code][4]["attachments"][index - 2]["name"],
                                    b"changed",
                                )
                                mutant.save(bad)
                                try:
                                    snapshot(Document(bad))
                                except ValueError as exc:
                                    require("预览与数据不符" in str(exc), str(exc))
                                else:
                                    raise ValueError(label_name + "漏检")
                                negative[code] += "、" + label_name + "已检出"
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
        if extended:
            report += "\n逐册比对浮动图、预览及内嵌工作簿，核对交接页图片数量、边界与水平位置。附件仅含模拟交接标识。公式、浮动位置、预览与附件替换反例见证据目录演练记录。\n"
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
    require(c in PROFILES and version in {"2", "3", "4", "5", "6"}, "演练参数无效")
    base = Path(root).resolve() / c / version
    fixture(base, c, int(version))
    verify(base, c, int(version), Path(out).resolve())
