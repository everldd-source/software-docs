# 从原始资料到交付副本

本工具由 Codex 执行分析、选材、起草和语义判读，Python 辅助取证、回填、核查和生成。每次操作都要保留原件。文档交付目录放在被描述项目之外。不要把测试环境、确认表批次、原始附件或分析日志交给未获授权的客户。

## 首次安装

将软件包中的 software-docs 目录放到 Codex 的 skills 目录。已有安装先保留旧版，避免双份同名入口。另建 Python 环境，优先选 3.12，执行 `python -m pip install -r software-docs/scripts/requirements.txt`。以 `python -B software-docs/scripts/flow.py catalog` 核对文种代码。用本地标准原件校对规范包。字体与 Microsoft Word 需在交付机另行准备。C/C++ 取证需 tree-sitter 0.25 和 tree-sitter-cpp 0.23，向量候选按 [检索说明](discovery.md) 准备可选的本地依赖。最小安装不含模型。

可以直接交代 Codex “只读分析获准目录中的源码、需求和协议，按 438C 编制需求、设计和测试文档。由你建立取证清单，先出确认表，未确认字段不下结论。” 交回表格后指明客户、版本和变动范围。以下 F 代表上述解释器和 flow.py，路径均为示意。

## 选择和确认

先查实际入口、关键依赖、配置和调用者。逐项核对供方清单及客户授权。由执行者生成 selection.yaml，写明所选文件的相对路径、需定位的符号和 UTF-8 资料的行范围。下例要求文件有对应的两行和函数定义。只读核实原件后再采用摘录。扫描件、表格和 Word 要保留原件与转换记录，注明页、节、表或单元格。不能把 OCR 文本直接当签署依据。

```yaml
project: Demo
client: C01
version: '1.0'
files:
  app.py: [parse]
extracts:
  R1: {name: 输入约定, file: brief.txt, lines: [1, 2]}
questions:
  OWNER: 验收岗位
```

1. 执行 `F inventory inputs app.py` 核对定义。Python 静态解析及 C/C++ 语法树只说明可定位的定义。files 中 null 选取检出的全部定义。未支持、重名、缺失或解析不完整时查原件并另留人工依据。维护资料项目也可直接按 [操作指南](workflow.md) 建库。
2. 执行 `F intake inputs selection.yaml r1`。检查输出的 pending 和 changes，将 r1 下的项目信息确认表.docx 交责任人。保留同目录的 facts.yaml、forms 和首发副本。只编辑指定的值及下拉状态。客户填写 OWNER、逐条核实后选择“已确认”。源码定位、实测结果不能直接改成业务要求。
3. 执行 `F sync r1/facts.yaml returned.docx`，核对拟写入、pending 和 notes。确认后追加 `--apply`。允许合并的行可单独生效，检查实际 written，不能因部分写入就认定整表通过。批次不符、基线变化、删项、定位冲突或回传篡改时保留原表与回传表，按最新资料和责任人意见重出批次。不得直接去掉冲突标记充当确认。
4. 后续用 `F intake inputs2 selection2.yaml r2 --previous r1/facts.yaml`。客户与项目必须一致。未变的确认值复用。文件变化会保守复核该文件相关事实。已确认旧值与新版建议分开显示。核对后可选“采用新版依据”。同意新版不等于同意自动删除旧项。改名、撤销及局部解析失败由责任人复核来源和影响后，在新版本另建修订记录并重新确认。项目外维护的实测结果、人工判断等需按新版重取证，不能沿用上版结论。

### 摘录的分类变动

在 extracts 的每个条目内指定 kind。用 requirement 表示要求，implementation 表示程序、配置或界面实现，context 表示说明及其他背景。旧清单未指定时按 requirement 处理。不能把运行结果作为普通摘录登记为 result，须另存实测日志及位置。实现摘录不能在表格中直接改写，背景说明可单独核实。

同一编号改变类别时，保留旧值和新版提案。旧确认不再有效，表内不得直接采用。逐项记录责任人、理由、旧值与新值，按审定清单在新目录运行不带 --previous 的 intake。用旧表对照并重填人工值，逐行复核其余字段，重新回填。用旧库和新库分别查反向索引，复核所有关联章节。改回需求时重核合格性方法、上级或派生依据。未经审定保留冲突和原件。

## 起草和审查

按 [条款检查](checks.md) 从每类适用条件、原始对象清单和工作分解结构生成 plan。分别记录 body、links、items 与 cut，给免写项注明依据。将每个要求的上级、验证方法、单元、接口、测试及结果关联起来。依据缺失时只发审阅稿。按 [成套核查](baseline.md) 另行冻结应有项，防止计划与正文一起漏项。

```text
F guide SRS plan.json
F draft SRS r1/facts.yaml plan.json draft.md
F word draft.md meta.yaml input.docx
F audit SRS plan.json final.docx
python -B software-docs/scripts/check.py SRS r1/facts.yaml plan.json final.docx final.pdf --sources inputs
```

meta.yaml 可用 name、number、version、title、organization、date，签署与修改记录按操作指南补齐。用 scripts/render.ps1 对经检查的干净输入副本在真实 Word 中更新域、分页并导出 PDF。打开打印版式核对字体、表格续页、图题、公式、目录链接、页码、页眉页脚、空白页及裁切。核对 check 输出中的 issues、pending_facts、coverage、reverse 和逐项人工审查提示。核查命令输出报告，退出成功只表示检查完成。--sources 要指向本次原始取证根目录，不能只交数据库。旧库须另查原件。文件摘要不能证明业务正确或材料完整。

跨文档逐项核对版本、术语、单位、阈值、触发条件、例外及实测记录。按 [全文判读](reading.md) 和 [无配对发现](discovery.md) 归组所有相关段落，覆盖无候选句。候选不是冲突裁定。保留冲突两侧原句、文种、章节、版本、理由和处置。不能自行决定合同优先级。即使未检出，也须列明覆盖盲区。

## 模板与更新

默认省略 --template，由 layout.yaml 和 word.py 动态构造封面、修改记录、目录、编号和分节。随包的默认 DOCX 可供查看和改造，空签署和历史栏要按项目填写。客户历史稿先用 `F styles customer.docx style.yaml` 提取可识别的默认字体、行距与页边距，在干净副本上补齐颜色、字号和编号。追加 `--layout style.yaml`。仅继承样式时不复制旧正文。不要直接加载来源不明的宏、外链或嵌入对象。

有批准的干净母版时追加 `--template clean.docx`。须保留一个独占段落 {{BODY}}。将 {{name}}、{{number}}、{{version}}、{{title}}、{{organization}}、{{date}} 分别放在正文或主表内的完整文字片段中。页眉页脚、签署、历史、客户专有域需另配，不能指望脚本跨域替换。换模板后同时对照前后正文、原始图片、公式和实印页。三套示例的版式参数与母版成对保存，先去掉演练标识和历史。特殊分节、主题继承、缺字和多级编号以 Word 实际排版为准。

保留上一版自动稿、最终稿、客户回传稿及原件，按 [操作指南](workflow.md) 三方合并。按 [复杂对象保护](roundtrip.md) 和 [附件说明](attachments.md) 处理未标记对象。无唯一位置、对象同时变化、附件类型未知、隐藏内容、未决修订或语义矛盾时保留原件与候选，记录定位和差异，人工选位、重新插入或由客户确认后再核对内容和渲染。禁止运行不明附件。交付副本清除内部元数据前后复核正文，并在新副本重新计算摘要。标准符合性、剪裁、密级、实测充分性和批准仍由有权人员审定。
