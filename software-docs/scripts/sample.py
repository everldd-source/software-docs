"""Generate a public, fictional working example without touching a real project."""

import argparse
from pathlib import Path

from forms import export_form, write
from word import generate

META = {
    "name": "历史数据查询软件",
    "number": "DEMO-SRS-001",
    "title": "软件需求规格说明",
    "version": "V1.0　排版样稿",
    "organization": "演示项目",
    "date": "示例版本",
    "history": [["1.0", "示例", "全文", "首次编制，演示文档版式", ""]],
}

SAMPLE = """<!-- block:1 -->
# 1 范围

<!-- block:1.1 -->
## 1.1 标识

本文档适用于历史数据查询软件 V1.0。软件标识为 DEMO，需求文档编号为 DEMO-SRS-001。

<!-- block:1.2 -->
## 1.2 系统概述

资料管理员每天从多个设备收集运行记录。排查数据缺口时，管理员需要先选定一台设备，再核对指定时间段内的记录，最后导出与查询结果一致的文件。

<!-- block:1.3 -->
## 1.3 文档概述

本样稿用虚构项目演示标题、分页、表格和交叉引用。只选取查询和导出两项能力，供排版评审使用。

<!-- block:2 -->
# 2 引用文档

表题 引用资料
| 编号 | 文件名称 | 版本 | 性质 |
| DEMO-SYS | 历史数据管理需求 | 1.0 | 示例 |
| DEMO-DATA | 运行记录字段说明 | 1.0 | 示例 |

<!-- block:3 -->
# 3 需求

<!-- block:3.1 -->
## 3.1 要求的状态和方式

本示例仅涉及已登录管理员的交互式查询和导出操作。

<!-- block:3.2 -->
## 3.2 软件能力需求

<!-- block:3.2.query -->
### 3.2.1 历史数据查询

REQ-001　管理员选择设备并输入起止时间后，软件应仅返回属于该设备且采集时间位于指定区间的记录。区间包含起始时刻，不包含结束时刻。

表题 查询条件
| 字段 | 类型 | 约束 |
| 设备编号 | 字符串 | 必须与所选设备一致 |
| 起始时间 | 日期时间 | 不得晚于结束时间 |
| 结束时间 | 日期时间 | 相邻区间共享边界时不得重复计入记录 |

<!-- block:3.2.export -->
### 3.2.2 查询结果导出

REQ-002　当查询结果非空时，软件应将完整结果按当前排序导出为 CSV 文件。导出范围应覆盖全部结果页。

REQ-003　当查询结果为空时，软件应提示没有可导出的记录，且不创建空文件。

<!-- block:4 -->
# 4 合格性规定

通过演示核对空结果提示，通过测试比对源数据与实际输出。判定要求见[[5]]中的对应条目。

[横向]

<!-- block:5 -->
# 5 需求可追踪性

表题 需求与合格性判据
| 系统需求 | 软件需求 | 功能 | 方法 | 判定依据 |
| SYS-01 | REQ-001 | 查询 | 测试 | 起始边界记录存在，结束边界记录排除，无其他设备数据 |
| SYS-02 | REQ-002 | 导出 | 测试 | 文件行数和行序与全部查询结果一致 |
| SYS-02 | REQ-003 | 空结果 | 演示 | 显示提示且保存目录内没有新增文件 |
[纵向]

<!-- block:6 -->
# 6 注释

CSV 表示以逗号分隔字段的文本文件。本例中的合格性规定为预定判据，未提供实测结果。
"""


def example(folder):
    folder.mkdir(parents=True, exist_ok=True)
    db = {"project": "DEMO", "client": "demo", "version": "1.0", "facts": {}}
    for uid, name, value, status, group in [
        ("ID-01", "软件名称", META["name"], "已确认", "项目基本信息"),
        ("ID-02", "交付版本", "1.0", "待确认", "项目基本信息"),
        ("REQ-001", "查询区间", "包含开始，不含结束", "待确认", "软件能力"),
        ("REQ-002", "导出范围", "全部查询结果", "已确认", "软件能力"),
        ("REQ-003", "无记录时的处理", "提示且不建文件", "需核实", "软件能力"),
    ]:
        db["facts"][uid] = {
            "scope": "demo",
            "name": name,
            "value": value,
            "status": status,
            "group": group,
            "source": "示例资料 DEMO-SYS",
            "kind": "requirement",
            "changed": uid == "REQ-003",
        }
    write(folder / "facts.yaml", db)
    write(folder / "meta.yaml", META)
    with (folder / "sample.md").open("x", encoding="utf-8") as f:
        f.write(SAMPLE)
    export_form(folder / "facts.yaml", folder / "review.docx", "详细")
    generate(folder / "sample.md", META, folder / "layout.docx")


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("folder", type=Path)
    example(parser.parse_args().folder)
