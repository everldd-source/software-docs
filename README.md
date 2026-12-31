# software-docs

从新项目开始请读[取证、模板和交付手册](software-docs/references/delivery.md)。[三项目演练](examples/transfer/README.md)覆盖不同接口、三套模拟客户模板及三次上游换版。

面向 Codex 的中文软件文档 Skill。从已有源码或任务书、技术协议等资料出发，按客户维护事实和人工稿，生成可编辑的 Word 及 PDF，支持基于 GJB 438C—2021 的章节规划与独立审查。

## 安装与使用

复制仓库内的 `software-docs` 子目录到 Codex 的 skills 目录。使用 Python 3.10 以上，在专用环境执行 `python -m pip install -r software-docs/scripts/requirements.txt`。Word 更新域和输出 PDF 需要 Windows 桌面版 Microsoft Word 与 Windows PowerShell。不要将私有项目或扫描原文放进公开仓库。

也可将已核实的本地仓库子目录链接到 skills 目录，更新仓库会同步改变本机 Skill。此模式优先使用工具仓库的 `build/python` 虚拟环境。不要在工具目录内处理客户数据。Windows 下建议启用 UTF-8 并使用 Python 的 `-B` 选项避免向源码目录写入字节码。

在 Codex 中可以直接要求：

> 使用 $software-docs，只读分析当前项目及技术协议，为本次交付生成详细 Word 确认表。列出源码实现与协议的差异。

> 使用 $software-docs，同步我改好的确认表，按 GJB 438C—2021 编写 SRS 和 SDD 审阅稿，保留人工改稿。未核实要求另列。

> 使用 $software-docs，按客户模板重新排版并对照原稿检查正文、表格、图片和引用，输出 DOCX 与 PDF。

在空闲目录体验虚构示例。以下命令以仓库根目录为起点。

```powershell
python software-docs/scripts/sample.py build/demo
python software-docs/scripts/flow.py catalog
python software-docs/scripts/flow.py sync build/demo/facts.yaml build/demo/review.docx
powershell.exe -NoProfile -STA -File software-docs/scripts/render.ps1 -InputDoc build/demo/layout.docx -OutputDoc build/demo/ready.docx
```

同步默认预览，明确写入时追加 `--apply`。避免并发编辑同一份事实库。渲染只接收核实过的本地工作副本。若 Word 询问是否设为默认应用，选择否即可。首次启动弹窗可能需要先完成手动处理。

## 对照 438C 编写与检查

运行 `python software-docs/scripts/flow.py guide SRS` 查看条款提示，追加计划文件可展开重复章节。用 `audit SRS plan.yaml existing.docx` 对照实际文稿。详见[逐文种核对记录](docs/438c-review.md)和[条款库](software-docs/references/clauses.yaml)。

## 能力边界

- [Skill 入口](software-docs/SKILL.md) 定义如何分析和写作。[操作指南](software-docs/references/workflow.md) 说明数据结构、命令、模板与回填限制。
- [文种索引](software-docs/references/438c.yaml) 包含 20 个附录对应的文种、印刷页、章节和检查提示。标准原文由使用方在本地提供。[检查指南](software-docs/references/checks.md) 区分自动核对和逐条复核。本项目不提供合规认证。
- 脚本提供格式处理、资料核对和增量合并，结合 Codex 进行语义判断。Markdown 支持约定的标题、段落、表格、图片及引用子集。复杂 Word 对象保留原件，逐个复核。脚本不会自动发布或向其他客户发送文档。
- [需求与验收](docs/SPEC.md) 和 [设计说明](docs/DESIGN.md) 包含预期范围。项目功能测试命令为 `python -B -m unittest discover -s tests -p "test_*.py" -v`，只使用虚构数据并在 build/tests 内工作。
