# 成套核查与增量更新

## 适用范围

只有委托方已确认来源、分配、用例和判据并取得执行记录后，才运行成套测试核查。方案、草稿和单份检查仍走原有命令。受控输入与本次输出必须属于同一项目、客户、版本。保存原始数据和独立台账，不从待查 Word 逆推应有清单。首次确认的台账、判据、代码和用例文件应先在可追溯的存储中冻结。

在清单所在目录内用相对路径组织材料。运行 `python -B scripts/acceptance.py manifest.json`。另用规范包时加 `--pack 文件路径`。结果输出 JSON。退出码 0 仅说明自动核查未报错，1 表示有错误或输入无法核实，2 表示仍有待核项目。记录原始清单摘要，并在后续复用前独立比对。摘要无法证明测试确实发生，人工批准和视觉复查单列。项目实例见仓库 examples/qinglan 的生成器及其输出包。

## 清单和独立对象

所有数据文件支持 JSON 或 YAML，键不得重复。以下描述字段约定。

- 清单含 batch、project、client、version、files、documents。files 每个条目为 path 与 sha256，固定键 ledger、model、log、facts，另列各文种计划和受控文件。documents 以文种代码为键，值给出 plan（files 内键）、docx、pdf、layout。可指定 sha256 对象内 docx、pdf 摘要检查已归档副本。native 使用内置 Word 分节、页码域、目录落页和重复表头规则，customer 单独记录模板待核，禁止把默认排版作为标准强制要求。
- ledger 另存 project、client、version、confirmed 和 sources。每项含 id、file、sha256、location、text、status。文本和 Markdown 从 1 起编号，附 line 核原文。其他载体须另核页码和原文。allocated 表示已分配，可用 requirements 固定允许的完整分配清单。excluded 需附 reason。台账本身是否漏录由源资料持有人核证。
- model 和 log 共享 project、client、version、build、suite、baseline。baseline 按 files 键指向实际受控构建、配置和用例文件的 SHA-256。model.documents 列预期文种。requirements 每项含唯一 id、statement、method、criterion、sources 和可选 interfaces。派生需求可用 derivation 说明。designs 记录 id、name、requirements。interfaces 记录 id、name。cases 记录 id、requirements、designs 和 steps。步骤包含正整数 step、input、op、target、unit 和可选整数 rc。数值比较支持 =、<、<=、>、>=，文本只接受精确相等。多对多关系按各自编号反查。
- log 含 operator、time、steps，每步给出 case、step、input、actual、unit、passed 和适用的 rc。保留原始记录并在适配层核实原始记录与规范化数据的对应关系。非通过、缺步、错绑或版本不符均不能作为合格批次。
- model.bindings 是字段定位列表。用 document、block、object、field 定位对象。正文用 prefix、suffix 拼接完整段落，title 为真时核对完整标题。表格用 row 的列名到值映射选唯一行，用 column 指明目标列。步骤字段如 1.target 和 1.actual。model.coverage 先按 requirements、interfaces、designs、cases，再按文种列出每个对象必须核对的字段。用 *.actual 等展开所有步骤。正文、表题、表格另按书签块和已确认计划整体比对。图、引用、横向分节等复杂块会列入待核。
- 示例绑定 `{"document":"STD","block":"4.t.c.6","object":"TC01","field":"1.target","row":{"步":"1"},"column":"输出"}`。不得只查整篇是否出现过某个数字。

## 全套字段位置

20 类成套核查须在受控 ledger 中另列 required_locations。每个位置依次为文种、章节键、对象编号、字段、定位列及值组成的对象、目标列。普通段落的最后两项用空对象和空字符串，标题的目标列用 @title。例子为 `["DBDD","6","TC05","id",{"软件":"SW05"},"证据"]`。由资料与核查要求独立编制，禁止从生成结果导出作为依据。应在交付包外留存核准的台账和清单摘要。旧版全套缺少清单时另建核查批次，不改旧包。

按完整位置集合核对缺项、多项、重复、错位。每册须与其他文种共用至少一个已分配对象。documents 各项的 fields 是匹配成功的位置数，trace 按对象反查软件需求，relations.forward 再定位原始要求、接口、设计及用例。计数以对象和字段为单位，同一段可能有多个位置。未绑定的任意文本仍需业务复核。

## 源码分析和人工编辑

1. 在获准的文件范围内执行 `F inventory 根目录 src/a.py src/widget.hpp app.ini`，将 JSON 保存为本次清单。Python 用 AST，C/C++ 需在工具环境选装 tree-sitter 0.25 和 tree-sitter-cpp 0.23。识别常见 Qt 标注、类和重载签名，无法替代编译器的宏展开、调用分析和运行结果。非源码文件仅登记摘要。
2. 在 model.code 登记 file、可选 symbol 和 sections（如 SDD/5.u1）。用 `F changed 旧清单 新清单 model.json` 输出受影响章节候选。未映射或解析不全需复核文件。结合 F impact 继续核实事实依赖。禁止把实现变化自动解释为合同变化，实测结果需重测后更新。
3. 计划正文可用 `{{fact:ID}}` 插入同块 links 内已确认的单行文本。交付核查使用最终确认的计划，保留历次正文及人工稿。回收单张平表时，ID、编号、标识、需求编号、用例编号、文件标识、软件、文件、任务、返回等已约定列按唯一键处理。其他表头可用稳定的首列行名，按[回收与合并](roundtrip.md)核对三稿行序和格式。不同单元格可分别保留，同格异改交人工裁定。表题文字变化、合并单元格、域、图片和复合表格保留原件另核。
