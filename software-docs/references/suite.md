# 成套交付和连续换版

用户提供原始资料目录、版本和客户要求，已有交付稿与退稿另放。模型读源码和资料、建立清单、拟稿并审查。业务人员只需在 Word 补充或裁定实际业务信息，无须编写程序。以下命令由执行者调用，基于已安装的 scripts 目录及独立 Python 依赖环境。适用默认版式、同一客户同一批文种、稳定章节、正文文字改稿。版式变动、客户模板、复杂对象、删章及表格结构变化另按对应专项流程核查。保留输入原件。

## 取证及补缺

先按 [交付手册](delivery.md) 选材。跨版行号易变时，extracts 中每项可将 lines 换为 anchor 与 offset。anchor 是同文件内唯一匹配行的一段原文，offset 是相对该行的首尾行偏移，例如 [0, 3] 包含该行及后三行。只用于定位，逐版复读上下文与实际测试数据。命中零行或多行时先缩小范围或改用核实过的行号。sources 为只读原件。以下路径均按当前工作目录解析。

```text
python -B suite.py intake sources selection.yaml input
python -B flow.py sync input/facts.yaml returned-form.docx
python -B flow.py sync input/facts.yaml returned-form.docx --apply
```

将 input 内的项目信息确认表另存后填写，先预览，核对未决项再按授权写入。模型核对源码项，实际业务由有权人员确认。不得批量认定客户意见。每次取证用新目录，换版加 --previous 上轮输出/facts.yaml。

## 编制和核对

模型在 input 放入各册按 guide 起草的原有计划（文件名如 SUM.yaml）及 case.yaml。计划可省略项目、客户和版本以继承本轮事实库。每个正文键要有 links，标注来源及裁剪，先确定适用文种。清单示意如下，替换示意值。

```yaml
version: "1.0"
books: [SRS, SUM]
meta:
  name: 项目名
  number: 项目标识
  date: 编制日期
  history: [["1.0", "日期", "正文", "初版", "未签署"]]
coverage:
  R1: [SRS, SUM]
```

### 从独立清单反查整项遗漏

先从受控原始版本逐入口取证，保存 JSON 数组，每项含唯一 id、name、sources（相对路径:行号的非空数组），独立保管文件 SHA-256。再读旧稿，逐项保留原字段，追加 old（旧稿文件:行号数组，缺失时给最近章节）、status（已述、部分、缺失、待核或排除）、note（对应依据、缺口或排除审查理由；排除可令 old 为空数组）。运行 `python -B suite.py entries source.json coverage.json gaps.json --expected 已留存摘要`。报告中 missing 是整项没有映射，gaps 是已映射但有缺口。存在任一项时返回非零，先核对报告再整改。单独复查文件行号、证据内容和排除授权；脚本验证结构和集合，不会自动发现原清单之外的功能。

### 按册回读关键分支

完整应用核查时，先独立盘点各入口的权限、正常、拒绝、回退与副作用，逐项记录来源和范围，保留原清单。按审定分配在 case.yaml 增加 `branches`，每个分支、册、章节一行，例：

```yaml
branches:
  - {id: B1, fact: R1, book: SUM, block: '5.ops.3.delete', paragraph: '记录仍被引用时，系统拒绝删除。'}
```

用稳定章节键和已确认的分支事实，paragraph 须与该事实的 value 逐字相同，且作为默认版式 SD Body 的独立段落出现。各册措辞不同时分别登记带来源的确认表述，勿将源码摘录直接当成需求。`suite.py audit` 在 Word 回读后同时核对该章事实引用及整段原文，差异进入 audit.json 的 branches 和 issues。改写后先核对含义再更新约定，不从待审稿反填预期。表格、图注和复杂对象另核。旧批次未配置时不执行此项，不能据此认定分支覆盖；清单完整性、语义及实测仍需独立复核。

coverage 按实际需求分配要求出现的文种，未列项不会自动补齐。可用 additional 追加以编号为键的已核实条目。字段包括 name、group、kind、status、value、source 和 depends。depends 必须列已确认的其他编号。需求 kind 为 requirement，另列 parent 和 method。实测 kind 为 result，source 使用 input 内结果文件的相对路径，evidence 为其 SHA-256。其他说明用 context。不得把计划或源码推断写作实测。每版重新核实结果。

```text
python -B suite.py build sources input issue
mkdir issue/word
powershell.exe -NoProfile -STA -File render.ps1 -InputDoc issue/drafts -OutputDoc issue/word -Batch
python -B suite.py audit sources issue
```

只渲染可信的本地生成稿。审查 index.csv、audit.json、各册审查报告及实物版面。对 reading.json 和 groups.json 进行语义核读，候选只用于辅助。检查客户批注、正文外改动、依据、裁剪、页码与打印版式，回到实际资料复核。仅在无未决问题并获相应授权时在 issue/review.json 记录 status 为“已复核”、audit 为 audit 命令给出的摘要、notes 为复核依据和范围。此记录用于继续换版，不代替签署或认证。审核后的内部目录原样保留，另做脱敏交付副本。

## 从成品反查证据

用关键业务的反例逐一检查操作手册。把需求、设计及数据说明中的前提、例外和副作用对照到实际操作步骤。核实岗位、权限、开关、默认选项、提交前后会改变的字段和出错后的暂停条件。核对新旧版时也要复读未被改写的段落。

在 index.csv 中从结果反查到具体断言，核对样本建立、开关两种状态、应出现和应排除的结果。只有动作总数不能证明动作种类。单段摘录容纳不下时拆成相邻的多个编号，在同一正文键的 links 下并列引用，不能只保留结论附近的几行。再从改动的源文件或失败用例反查受影响章节。索引检查不能判断引文是否充分。

## 换版

单个平表若首列为重复类别，只有发稿和回传的标题、表外文字、位置、布局和全部行列与基线一致时才保留原块。自动分页缓存不参与比较。重复类别不能用作行标识。遇到表内改字、调序、改版式或对象变化，先核对原件。自动稿改变此表时，按稳定章节键核对并裁定整块正文。

从上轮 word 文件夹复制整套进行模拟退稿，实际退稿须与原件身份对应。无改动册原样放入。换版时对 build 追加 --previous issue --returns 退稿目录。每次使用新输入及新输出目录。保留上轮自动稿、实际发稿、回传和新自动稿四份文本，逐项读 changes.json。双改或回退时先读四稿和原件，在本版 case.yaml 的 decisions 下按文种和稳定章节键填写 body（完整裁定正文）及 reason（依据），更新计划的 links，再换新输出目录生成。对保留的人工句也要重新核查事实。发生身份或结构变化、批注、复杂对象及样式改动时保留全部原件，按 [回传指南](roundtrip.md) 核实后处理。
