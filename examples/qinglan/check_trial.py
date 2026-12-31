"""Pin a host-model reading to an already verified local Qinglan release copy."""

import json
import sys
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZIP_DEFLATED, ZipFile

sys.path.insert(0, str(Path(__file__).resolve().parents[2] / "software-docs/scripts"))
from acceptance import batch
from baseline import require, sha
from reading import collect, evaluate


def finalize(source, answers, dest):
    require(not dest.exists() and dest.suffix == ".zip", "选择新的输出包")
    answer = json.loads(answers.read_text("utf-8-sig"))
    result = evaluate(collect(source), answer)
    require(result["status"] == "已核对", "开放语义仍有冲突或待核")
    with TemporaryDirectory(dir=answers.parent) as tmp:
        root = Path(tmp)
        with ZipFile(source) as z:
            require(
                len(z.namelist()) == len(set(z.namelist())) and z.testzip() is None,
                "原包异常",
            )
            for name in z.namelist():
                require(
                    (root / name).resolve().is_relative_to(root.resolve()), "非法路径"
                )
            z.extractall(root)
        manifest = root / "manifest.json"
        m = json.loads(manifest.read_text("utf8"))
        rel = "证据/开放语义判读.json"
        require(
            "open_review" not in m["files"] and not (root / rel).exists(),
            "请使用原始候选包",
        )
        (root / rel).write_bytes(answers.read_bytes())
        m["files"]["open_review"] = {"path": rel, "sha256": sha(root / rel)}
        m["reading_source"] = "验证/contract.md"
        manifest.write_text(
            json.dumps(m, ensure_ascii=False, indent=2), encoding="utf8"
        )
        report = batch(manifest)
        require(
            report["reading"] == result
            and not report["issues"]
            and report["pending"] == ["STR check_exceptions ['4.t.2', '4.t.3']"],
            "成套复核未通过",
        )
        (root / "证据/batch.json").write_text(
            json.dumps(report, ensure_ascii=False, indent=2), encoding="utf8"
        )
        with (root / "核查报告.md").open("a", encoding="utf8") as f:
            f.write(
                f"\n## 开放语义核对\n\n本批按主文档段落和表格行抽取 {result['occurrences']} 处文本，去重后 {result['passages']} 条。由运行 Skill 的模型结合来源判读，按适用条件核对 {len(result['compared'])} 组。程序重新读取原件核验定位、分组和覆盖。语义判断需结合上下文复核。\n\n"
            )
            f.write("|主题|适用范围|核对结果|涉及文档数|\n|---|---|---|---:|\n")
            for row in result["compared"]:
                f.write(
                    f"|{row['topic']}|{row['scope']}|{row['claims'][0]['value']}|{len(row['documents'])}|\n"
                )
            f.write(
                "\n逐条原文与定位见证据目录 batch.json 的 reading 部分。单册说明未作为跨册互证。\n"
            )
        dest.parent.mkdir(parents=True, exist_ok=True)
        with ZipFile(dest, "x", ZIP_DEFLATED) as output:
            for f in sorted(root.rglob("*")):
                if f.is_file():
                    output.write(f, f.relative_to(root))
    print(
        dest.name,
        result["passages"],
        len(result["compared"]),
        report["pending"],
        sha(dest),
    )


if __name__ == "__main__":
    finalize(*map(Path, sys.argv[1:]))
