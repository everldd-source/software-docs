# 三种独立的接口集成评价

这组演练采用三个公开发行的未改写 Python 项目。测试目标分别为 packaging 的版本规范化、NetworkX 的任务依赖排序和 Markdown 的文本转换。源码入口、预期输入输出和模拟委托由 cases.py、briefs.py 给出。用例只反映指定接口，不能代表上游项目研发史或全量合格性。章节内容按本例的工作范围撰写。接入新项目要由 Skill 重新分析并写计划，不能只替换产品名。

## 复现

在仓库根目录操作，先按主 README 准备工具环境、微软雅黑等字体及 Windows 桌面 Word。下列脚本明确运行公开依赖的功能测试，只用于获准演练。不要用指向未知客户源码的路径代替 deps。示例要求 Python 3.12。

1. 对 packaging 的 23.2、24.0、24.2、25.0，networkx 的 3.4.2 和 Markdown 的 3.7 分别安装到 build/sd15-deps 下独立的包名-版本目录。如 `python -m pip install --no-deps --only-binary=:all: --target build/sd15-deps/packaging-23.2 packaging==23.2`。不要混装。
2. 执行 `python -B examples/transfer/briefs.py freeze build/sd15-deps build/tests/demo 0`，核对所选源码、模拟委托、观察日志和 forms/0 下的三张表。对 Word 副本填写“集成复核岗”，确认各项，另存至 build/tests/demo/returned/0 下，文件名不变。检查新版差异后才可选“采用新版依据”。执行同一命令把 freeze 换为 confirm。回传表只对应本次编号的数据库。
3. 执行 `python -B examples/transfer/author.py build/tests/demo PV 0`。同理运行 NX、MD。在软件包的 scripts 目录使用 render.ps1，先建立空的 suite/rendered 目录。用 -Batch，-InputDoc 指向各项目轮次目录（如 build/tests/demo/PV/0）内的 suite/input，-OutputDoc 指向 suite/rendered，需用绝对路径。执行 `python -B examples/transfer/verify.py build/tests/demo/PV/0`，对另两套分别核对。确认 checked.json 的 reverse、documents 和实际打印版式。
4. 对 PV 顺序执行第 1、2、3 轮，将上面命令的轮次改为对应数字。每次在 author 前用 Word 打开前一轮 suite/rendered 内每份 DOCX 的副本，在“本册记录集成评价”开头的注释段末追加 author.py 中 NOTES 对应的一句，保留旧内容，另存同名文档至当前轮次 manual 目录。不得覆盖上版。该脚本只接受此处的预期编辑，其他内容按通用流程复核。重做演练请用新目录。

每轮 20 类。无数据库、固件或集中站点时保留剪裁理由。未发生的问题和偏差不编造实例。核对记录将实际 Word、PDF 和输入、计划、事实、运行结果分别取摘要。人工稿与自动稿分开，Word 内容按章节和表格比对，图与公式独立核对。样例中的演练岗位和模拟委托只在本例有效。
