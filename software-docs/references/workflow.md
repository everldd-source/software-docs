# 操作指南

新项目优先按[取证及交付手册](delivery.md)运行 intake。事实库与确认表按同一批次归档。

## 环境

使用 Python 3.10 以上和 scripts/requirements.txt 中的依赖。优先使用已有环境。所有命令在当前客户获准的独立工作区运行。下文 F 表示 Python 解释器加本 Skill 的 scripts/flow.py 绝对路径。示例文件使用 UTF-8。输出路径必须是新文件。仅在源码清单或批次核查时读取明确指定的源码文件，不执行被分析的程序。脚本不调用在线服务。成套核查、源码影响分析、单元格合并和绑定事实见[成套核查](baseline.md)。

先以 scripts/sample.py 加一个未使用的本地目录生成最小样例。得到示例库、批次基线、确认表、正文、元信息和样稿。此样例选取部分章节用于展示版式。

## 资料和人工确认

每份 facts.yaml 只放一个项目中当前客户可用的条目。公共主库用 client 值 public。客户视图的 scope 只能是 public 或其自身标识。首次从直接证据建立，后续先保存基线，逐字段更新。不得根据名称相同推定两个客户的信息通用。示例：

```yaml
project: DEMO
client: demo
version: '1.0'
facts:
  REQ-01:
    group: 软件需求
    name: 数据导出
    kind: requirement
    scope: demo
    value: 仅导出当前筛选范围内的记录。
    status: 待确认
    source: DEMO-SYS 1.0 第3条
    parent: SYS-01
    method: 测试
    core: true
    changed: true
```

每个字段独立一条。kind 可取 requirement、implementation、design、result、context。用 depends 列出其他条目编号。实测结果用 evidence 指向获准的记录及准确位置。source 写入可向该客户展示的定位信息。内部源码细节另保存在私有证据索引。inferred、conflict、changed、core 用布尔值。基本信息、术语、环境、人员、接口、状态、性能、数据、故障处理、部署、版本、设计决策和验证均按需要分组。来源缺失时不要只写“已确认”。

- F form facts.yaml review.docx --mode 详细。可选简洁或增量。与库同级的 forms 目录保存批次清单，勿随 Word 一并外发。
- 在 Word 内容列中编辑。原来已确认的值发生更改时，选择“修改并确认”。单项优先。简洁表省略非核心已确认项，增量表显示变更或需核实项。补充事项和意见栏供提出新增、修改及删除建议。
- F sync facts.yaml returned.docx 预览。核对归属并留存回传件和库版本后，授权范围内追加 --apply 写入。冲突不写入。批注按建议处理。批量勾选不能确认未展示字段。部分成功时核对 written 与 pending，保存处理结果。基线丢失时不要猜测。
- 对比原始 Word 和回传件中的表格行、控件以外的新增内容、替换的图片和附件。新录入内容先查重，再按原命名体系分配未使用的编号。没有明确确认的保存为建议。不把缺行当成删除。检查被删条目反向依赖，批准后保留停用记录。公共条目修改转回公共主库确认。按需刷新视图，不能在公共库与客户库之间双向覆盖。
- 重复导入同一批次只处理新差异。建议或会改变已确认技术事实的修订无法确认时，保留双方摘要和证据。同步操作串行进行。

## 从资料到正文

执行 `F guide SRS` 查看文种用途、通则及按印刷页定位的章条提示。准备计划后用 `F guide SRS plan.yaml` 展开本项目的实际名称、编号、来源和剪裁。已安装 Skill 时，F 代表用该环境的 Python 执行 scripts/flow.py。新增约定如下。

- 在 SSS、IRS 中按实际对象设置 `level: system` 或 `level: subsystem`，IRS 还支持 `component` 表示更低层。明确为系统级且未另写第5章或登记剪裁时，保留标题和不适用理由。层级未明时留待复核。IRS 的 `3._priority` 在接口后自动顺延。
- SIP 多类用户或 SUM 多组使用指南可写 `groups: {ops: 操作员, admin: 管理员}`。从第5章逐组展开，注释键仍为 '6'。SIP 在 items 下列 `'5.ops': {north: 北区}`，SUM 可列 `'5.ops.3': {query: 查询}`。稳定键与可见编号分别使用。
- items 缺组时生成待补提示。仅在有充分依据且该条允许时，以空映射和同键正文说明没有实例或引用其他文件。如 STR 的 `items: {'4': {T1: 测试一}, '4.T1.2': {}, '4.T1.3': {}}` 配合 `body: {'4.T1.2': 无问题, '4.T1.3': 无规程偏差}`。逐条挂接实测依据，不能把空映射用作免检。整章删除按 cut 处理。
- 标题用实际对象名称，要求唯一标识的章节应在标题中列出项目编号。内部键 pending 保留给未展开的实例。计划来源 links 应列明各章条引用的事实编号，含剪裁依据。SDSR 将研制过程概述写入 '5'，活动列入 '5.2' 至 '5.10'。按需在 meta.yaml 提供 volume，默认版式将卷号列在封面和页眉。
- 保留自动稿首行规则标记。Word 的核心属性 version 记录规则摘要，与封面软件版本分开。比对旧稿出现摘要变化时按原文复核再生成。自定义规范无 clauses 字段时仅使用目录模式。使用独立规范时移除继承的 clauses，不能沿用其他标准的核对结果。

F catalog 返回各文种和页码。计划中的 project、client、version 与信息库相同。plan.yaml 示例：

```yaml
project: DEMO
client: demo
version: '1.0'
items:
  '3.2': {export: 查询结果导出}
links:
  '3.2.export': [REQ-01]
  '4': [REQ-01]
  '5': [REQ-01]
required_ids: [REQ-01]
body:
  '3.2.export': REQ-01　软件应仅导出当前筛选范围内的记录。
  '4': REQ-01 采用测试，比较导出结果与筛选条件匹配的源记录。
  '5': 系统需求 SYS-01 分配给 REQ-01。
```

1. F draft SRS facts.yaml plan.yaml auto.md。items 将动态组按稳定短标识展开，嵌套组使用父条目的标识路径。STD 可用 '4' 下 T1 以及 '4.T1' 下 C1、C2。固定条款的键是带引号的章条号。cut 用条款键映射已确认的剪裁理由。链接和正文不能指向已剪裁的下级。固定部分与动态部分按规范顺序组合。
2. 每个章节以独立 block 注释开始。保留标识。按原文和证据逐条编写，并同步正文与来源索引。一个非空文本行是一段。竖线表格需以竖线开头及结尾，列数一致。表格前用单独一行“表题 字段字典”。本地图用 `![图名称](figures/diagram.png)`。引用正文标题写 [[3.2.export]]。横向分节前后分别独占一行 [横向] 和 [纵向]。不支持的复杂公式、原生绘图、多级列表或合并表格须直接用 Word 原生对象补齐并核对，不能将原始 Markdown 语法直接交付。
3. meta.yaml 使用 name、number、version、title、organization、date。可选 classification、sign 和 history。sign 按编写、审核、会签、批准给出获准内容。history 每行依次为版本、日期、修改章节、内容及原因、修改人，均用字符串。借助 sample.py 查看实例。
4. F word confirmed.md meta.yaml draft.docx。该命令仅生成候选文档，不代表正式放行。按需通过全局选项 F --pack path.yaml draft 等加载同结构的自定义规范。规范转换以同一组已获准的事实重建章节映射，不替换事实编号。其他标准需另编规则，不能套用 438C 后改名。

## 版本更新

- 保存上次输入、库、每份计划、上次纯自动稿、累计确认正文、当时导出的 Word、后续人工稿、样式和版次。记录来源路径及摘要。使用已授权的本地版本管理机制。转移到另一客户或外发前重新核权。
- F recover confirmed.md exported.docx returned.docx revised.md。按原 Word 与相同基线正文回读普通段落。复杂块、表格、图、引用和样式另核。逐个比较原稿和回传件，保留人工版本或以原件为母版局部修改。无法确认位置时不要覆盖。删除、移动和新增章节须按实际含义核实。
- F impact old.yaml current.yaml plan.yaml other-plan.yaml。仅作线索，结合代码与配置变更检查遗漏的依赖。F merge previous-auto.md revised.md new-auto.md candidate.md。人工删除、未变块和独立段落差异按三方比较处理。对 conflicts 中每个块列出三版内容、影响与依据，候选中保留人工侧。正文合并通过后才更新累计稿。未解决前保留旧基线。
- 第二次升级继续使用上一次纯自动稿与累计人工稿。标题重排后核对编号、书签及引用。先导出到新目录，核对历史文件没有变化。

## 模板

- 智能适配默认从干净的基础版式重新创建。运行 scripts/style_review.py 客户样稿.docx 候选.yaml，提取主要字体、直接格式、页边距及标题字号。加 --before 原稿.docx 提取变动。未知样式、段落、表格、页眉、签署栏、编号等逐一与目标软件渲染结果核对并补齐。不要把单段变化当成客户全局意图。
- 局部继承只保留明确选中的参数。F word 可追加 --layout 候选.yaml。margins 依次为上右下左毫米，levels 为字号、段前、段后磅值。现代版可用深蓝 ink 和浅灰 shade。字体与行距服从正式客户要求。
- 原样模式仅接受确认清洁且有授权的 DOCX 空模板。正文预留一个独占段落 {{BODY}}，标题样式及多级编号在原模板预设。段落或主表格一个文字片段内可放 {{name}}、{{number}}、{{version}}、{{title}}、{{organization}}、{{date}}。追加 --template clean.docx。客户专用域、封面、附录和横向分节需单独检查。若模板只有局部组件，先复制批准的样式和组件到干净母版，避免导入其他项目的数据。
- 旧项目样稿只用于分析。检查修订、批注、图片、嵌入对象、链接、隐藏内容、文件属性和页眉页脚，无明确依据不复制旧信息。F compare 原.docx 新.docx 可比对段落、表值、媒体和标题。重新分页引起的目录变动合理，业务值和目标引用仍须单独核实。
- 仅将信任且已核对的自生成文档交给 powershell.exe -NoProfile -STA -File 路径/render.ps1 -InputDoc draft.docx -OutputDoc ready.docx。输入用副本，输出名和同名 PDF 都应为空闲路径。仅控制本次启动的 Word。若出现默认应用选择，选择否且不改设置。脚本不自动处理交互式 Office 首次启动窗口。不能使用 Word 时只交付已核实的范围。WPS 目标需另用 WPS 复核。
