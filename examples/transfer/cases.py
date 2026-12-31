"""Independent, fixed input/output cases for three published Python distributions."""

import argparse
import json
import subprocess
import sys
from pathlib import Path

CASES = {
    "PV": {
        "distribution": "packaging",
        "versions": ["23.2", "24.0", "24.2", "25.0"],
        "module": "packaging/version.py",
        "symbols": ["Version.__init__", "Version.__str__", "parse"],
        "title": "构建版本名规范化",
        "client": "星瀚发布组",
        "purpose": "统一构建清单中的版本名，避免把同一候选版登记成两条记录",
        "actor": "发布管理员",
        "api": "packaging.version.Version",
        "output": "规范化的版本字符串或 InvalidVersion 异常",
        "input": "单个版本文本（str）",
        "method": "先用版本模式匹配，分离发布号与预发布段，构造内部版本记录，再按字段顺序转回字符串",
        "data": "发布段按整数元组处理，预发布段分离标记与序号。原始字段仍由调用方保存",
        "error": "捕获 InvalidVersion，记录输入并要求发布管理员修正。不能自动改为最近成功版本",
        "limit": "不比较不同产品的先后，不判断制品来源，也不发布制品",
        "cases": [["01.02RC1", "1.2rc1"], ["2.0", "2.0"], ["bad!", "InvalidVersion"]],
        "example": 'from packaging.version import Version\nprint(str(Version("01.02RC1")))',
    },
    "NX": {
        "distribution": "networkx",
        "versions": ["3.4.2"],
        "module": "networkx/algorithms/dag.py",
        "symbols": [
            "topological_sort",
            "topological_generations",
            "is_directed_acyclic_graph",
        ],
        "title": "任务依赖排程",
        "client": "远帆调度室",
        "purpose": "把有向依赖关系转换成先后可行的作业顺序，拦截循环依赖",
        "actor": "作业编排员",
        "api": "networkx.topological_sort",
        "output": "节点迭代器，消费时可能抛出 NetworkXUnfeasible",
        "input": "由有序边对构成的有向图 DiGraph",
        "method": "按入度收集可执行节点，取出一层后减少后继的剩余入度。耗尽可选节点后若仍有依赖，报告不可行",
        "data": "边起点为前置任务，终点为后续任务。工作状态保存在入度映射和当前就绪节点列表中",
        "error": "完整消费迭代器后才提交排序。出现 NetworkXUnfeasible 时撤销候选，核查依赖环及运行期间的图变更",
        "limit": "不计算工时和关键路径。多解时不得把一种合法顺序当成唯一答案",
        "cases": [
            [[["A", "B"], ["B", "C"]], "A,B,C"],
            [[], "空序列"],
            [[["A", "B"], ["B", "A"]], "NetworkXUnfeasible"],
        ],
        "example": 'import networkx as nx\ng = nx.DiGraph()\ng.add_edges_from([("A","B"),("B","C")])\nprint(",".join(nx.topological_sort(g)))',
    },
    "MD": {
        "distribution": "Markdown",
        "versions": ["3.7"],
        "module": "markdown/core.py",
        "symbols": ["Markdown.convert", "Markdown.build_parser", "markdown"],
        "title": "说明文字转网页片段",
        "client": "简文编辑部",
        "purpose": "将编辑提交的短文转换为网页片段，交给预览流程核对段落与强调范围",
        "actor": "内容编辑",
        "api": "markdown.markdown",
        "output": "HTML 片段（str），空白输入得到空串",
        "input": "单段 Unicode 文本（str）",
        "method": "按行预处理，块解析生成元素树，树处理器处理行内标记。序列化后执行后处理，得到页面片段",
        "data": "源文本拆为行序列，中间表示为元素树，返回值不含完整页面外壳",
        "error": "空串不能替代发布正文。强调标记不配对时核对原文，预览失败则退回编辑，保留原始输入",
        "limit": "仅采用默认扩展配置。转换本身不承担不可信 HTML 的过滤和发布审批",
        "cases": [
            ["**通过**", "<p><strong>通过</strong></p>"],
            ["   ", "空串"],
            ["**未闭合", "<p>**未闭合</p>"],
        ],
        "example": 'import markdown\nprint(markdown.markdown("**通过**"))',
    },
}


def evaluate(code, value):
    if code == "PV":
        from packaging.version import InvalidVersion, Version

        try:
            return str(Version(value))
        except InvalidVersion:
            return "InvalidVersion"
    if code == "NX":
        import networkx as nx

        graph = nx.DiGraph()
        graph.add_edges_from(value)
        try:
            return ",".join(nx.topological_sort(graph)) or "空序列"
        except nx.NetworkXUnfeasible:
            return "NetworkXUnfeasible"
    import markdown

    return markdown.markdown(value) or "空串"


def exercise(code, version, folder):
    """Only run against the explicitly installed public test dependencies."""
    import hashlib
    import importlib
    from importlib.metadata import distributions

    spec = CASES[code]
    assert version in spec["versions"]
    root = (folder / (spec["distribution"] + "-" + version)).resolve(strict=True)
    name = spec["distribution"].lower()
    matches = [d for d in distributions(path=[str(root)]) if d.name.lower() == name]
    if len(matches) != 1 or matches[0].version != version:
        raise ValueError("测试依赖版本不符")
    sys.path.insert(0, str(root))
    module = importlib.import_module(spec["module"][:-3].replace("/", "."))
    src = root / spec["module"]
    if Path(module.__file__).resolve() != src:
        raise ValueError("加载路径异常")
    observed = [evaluate(code, row[0]) for row in spec["cases"]]
    print(
        json.dumps(
            {
                "actual": observed,
                "source": hashlib.sha256(src.read_bytes()).hexdigest(),
                "version": version,
                "python": sys.version.split()[0],
            }
        )
    )


def record(code, version, deps):
    log = json.loads(
        subprocess.check_output(
            [sys.executable, "-I", "-B", "-S", __file__, code, version, str(deps)],
            timeout=45,
        )
    )
    expected = [row[1] for row in CASES[code]["cases"]]
    if log["actual"] != expected:
        raise ValueError(f"{code} {version} 实测与独立预期不符 {log}")
    return log


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("code", choices=CASES)
    parser.add_argument("version")
    parser.add_argument("folder", type=Path)
    args = parser.parse_args()
    exercise(args.code, args.version, args.folder)
