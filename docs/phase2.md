# 第二阶段源码对照和成套验证

对照起点为本仓库 `a693b21`。本次静态阅读以下三个项目的 14 个实现或测试文件。链接锁定所读版本，结论限于列出的执行路径。只借鉴思路和反例，未运行参考项目，也未引入其服务或源码。GJB 438C—2021 的章节依据仍见[原文复核记录](438c-review.md)。下述摘要、字段定位和回归方法是工具的质量措施。

## 1. 从遗漏一整条需求开始查

如果任务书中的一项指标连同对应的需求、设计、用例和报告一并漏掉，仅检查现存编号之间的引用仍可能全部通过。原来的青岚脚本掌握固定的五项指标，换一个项目就要另写检查。通用核查需要一份独立于待查文稿的来源清单。

- liwg1995/GJB438C-software-docs 的 [traceability.py](https://github.com/liwg1995/GJB438C-software-docs/blob/cb8136cacb66acc016bca6723052b69a13d4879e/scripts/traceability.py#L82) 比较声明与实际分配集合，并按测试阶段追溯到方法、接口决策或需求。[srs_appendix_audit.py](https://github.com/liwg1995/GJB438C-software-docs/blob/cb8136cacb66acc016bca6723052b69a13d4879e/scripts/srs_appendix_audit.py#L17) 分开处理内外部接口及剪裁。这适合发现错配。不同客户的分解层次可能不同，不能规定一个需求只能对应一个单元。
- Mrrabbitan/gjb438c-docx-style-skill 的 [srs_model.py](https://github.com/Mrrabbitan/gjb438c-docx-style-skill/blob/e5ec20bbd18cb536c3a39c6b954babd751ed3df0/gjb438c-docx-style/scripts/srs_model.py#L224) 从来源清单核对处置状态、未知来源和覆盖情况。这个方向可以发现整条漏项。
- 本轮在 [baseline.py](../software-docs/scripts/baseline.py) 校验独立台账、原文位置和输入摘要。已分配来源要能反查需求，排除项要有理由。设计与用例允许多对多分配，同时检查引用双方。青岚的[适配层](../examples/qinglan/baseline_data.py)明确给出来源和预期分配，不从结果文档反推。仍需资料持有人确认初始台账是否完整。

## 2. 从代码变化找到需要复核的章节

zhouxian1/createWord 的 [ast_code_parser.py](https://github.com/zhouxian1/createWord/blob/7a21253dc5fa06069f37993f2d3508974efefa6a/backend/app/services/ast_code_parser.py#L88) 用 Python AST 提取实体，C 系语言路径使用模式匹配。[knowledge_graph.py](https://github.com/zhouxian1/createWord/blob/7a21253dc5fa06069f37993f2d3508974efefa6a/backend/app/services/knowledge_graph.py#L137) 将函数、方法等实体映射到章节。[document_generator.py](https://github.com/zhouxian1/createWord/blob/7a21253dc5fa06069f37993f2d3508974efefa6a/backend/app/services/document_generator.py#L118) 支持指定章节，但[直接输入源码的路径](https://github.com/zhouxian1/createWord/blob/7a21253dc5fa06069f37993f2d3508974efefa6a/backend/app/services/document_generator.py#L190)把整段生成结果写到首个一级章后结束。[validation_service.py](https://github.com/zhouxian1/createWord/blob/7a21253dc5fa06069f37993f2d3508974efefa6a/backend/app/services/validation_service.py#L159) 的相关规则对出现一个编号或未识别的表达式可能给出成功结果。

借鉴实体和章节之间的显式关联。函数变化可能涉及附录 K 第 5 章详细设计、执行方案或测试步骤，统一写入 4.2 会混淆用途。本轮 [sources.py](../software-docs/scripts/sources.py) 静态提取 Python 实体，可选用 tree-sitter 识别 C++ 重载和常见 Qt 声明。配置、镜像也登记文件摘要。[flow.py](../software-docs/scripts/flow.py) 根据已登记映射产生候选章节，未映射或解析不全时提示复核。实现变化不能自动修改合同指标。正文只按明确标记代入已确认的事实。

青岚的 `sample` 入口涉及 SDD 单元、SPS 和相应用例。仅修改 `scale.hex` 也会提示复核相应的操作、固件、设计和测试章节。Qt/C++ 已用语法样例验证，尚未覆盖大型工程的编译宏和动态调用。

## 3. 确认执行记录属于本批次

liwg1995 的 [system_test_evidence.py](https://github.com/liwg1995/GJB438C-software-docs/blob/cb8136cacb66acc016bca6723052b69a13d4879e/scripts/system_test_evidence.py#L30) 检查执行信息、用例、结果冲突和附件摘要。[upstream_reuse.py](https://github.com/liwg1995/GJB438C-software-docs/blob/cb8136cacb66acc016bca6723052b69a13d4879e/scripts/upstream_reuse.py#L30) 及 [test_upstream_reuse.py](https://github.com/liwg1995/GJB438C-software-docs/blob/cb8136cacb66acc016bca6723052b69a13d4879e/scripts/test_upstream_reuse.py#L71) 说明同名同版本仍可能替换内容。[generation_run.py](https://github.com/liwg1995/GJB438C-software-docs/blob/cb8136cacb66acc016bca6723052b69a13d4879e/scripts/generation_run.py#L53) 区分本次生成物和此前的成功结果。

原有通用检查能找到证据引用，青岚另有专用日志校验。现在先由适配层核实原始执行记录，再由通用层核实项目、版本、构建和用例集。逐项匹配用例号、步号、输入、单位、退出码及实测值，按预定运算符重算。阈值恰好相等时，`<=` 和 `<` 必须给出不同结论。核查前后比对输入摘要，归档时绑定 Word 和 PDF。独立保存清单摘要才能发现整套替换。此次提供按批次复查的能力，未建设历史版本服务。

## 4. 检查保存后的 Word 并保留人工修改

Mrrabbitan 的 [srs_docx_audit.py](https://github.com/Mrrabbitan/gjb438c-docx-style-skill/blob/e5ec20bbd18cb536c3a39c6b954babd751ed3df0/gjb438c-docx-style/scripts/srs_docx_audit.py#L430) 回读实际文档，核实判据与条件等字段的对应关系。[test_srs_consistency_regressions.py](https://github.com/Mrrabbitan/gjb438c-docx-style-skill/blob/e5ec20bbd18cb536c3a39c6b954babd751ed3df0/tests/test_srs_consistency_regressions.py#L91) 交换同一编号下的判据，说明仅检查关键词会漏报。[audit_gjb438c_docx.py](https://github.com/Mrrabbitan/gjb438c-docx-style-skill/blob/e5ec20bbd18cb536c3a39c6b954babd751ed3df0/gjb438c-docx-style/scripts/audit_gjb438c_docx.py#L264) 核对分节、纸型、页码域和表格等实际属性。

[acceptance.py](../software-docs/scripts/acceptance.py) 先按计划逐册核对书签块、正文、表题和表格，再按对象、章节、行键及列名检查指定字段。例如 STD 用例内按步号查预期输出，STR 汇总表按用例号与步号一起查实测输出。默认模板检查目录落页、页码域、分节及重复表头。客户模板和不支持的复杂块单独列为待核，不能把默认样式当作标准硬性条款。

原先平表也需要人工回收。本轮 [rules.py](../software-docs/scripts/rules.py) 按稳定主键合并基线、人工版和再生成版。不同单元格的修改可并存。同格冲突保留人工内容并列明冲突，重键、合并单元格和复杂结构留待核实。详见[使用约定](../software-docs/references/baseline.md)。

## 5. 验证结果与限制

青岚批次 `QL-7538f80811ad-269122557b9a` 使用 BL01 原始记录重新出文，另在隔离目录复跑并从解压包再次执行。分别核对 5 例 17 步的结果，未用复跑时间或耗时替换原记录。[复现说明](../examples/qinglan/README.md)列出生成和复查命令。

|检查对象|结果|
|---|---|
|附录 A 至 T 全套|20 份 Word，508 个标题节点，83 张表。内容、层级、引用、表格及分页按册核实，分册专项见交付包核查报告。|
|字段绑定|已配置的 11 个文种共核对 296 个位置。其余文种仍做逐册正文、结构和版式核查。|
|版式|用桌面 Word 重新导出 PDF。138 页逐页栅格比对，与此前已目视复核的基准一致。本轮未重复逐页人工审阅。|
|反例|分别在 20 份副本改错 1.3 节，20 次均定位到该节。分别修改任务书、程序、原始日志、归一化日志，4 次均检出摘要不符。|
|自动化回归|35 项通过，其中 [10 项新增用例](../tests/test_phase2.py)覆盖整链缺失、多对多错配、同版换件、阈值边界、步骤和版本错配、事实代入、平表合并、Word 字段错配及两类源码变化。|
|解包复查|93 项归档内容通过 ZIP 完整性检查。重新核查的结构化结果与归档记录一致，错误 0 项，待核 1 项。|

待核项是 STR 的两个空明细组 `4.t.2`、`4.t.3`。错误帧被拒绝符合预期，原始记录没有非预期结果或规程偏差。保留提示和处置说明，未虚构明细，也未把演练视为签批。对真实客户项目仍需核实原始资料、剪裁决定、签署和实际运行环境。
