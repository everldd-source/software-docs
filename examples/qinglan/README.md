# 青岚模拟项目

本例按 GJB 438C—2021 附录 A 至 T 生成 20 份 Word 演练文件。需求和岗位见 [模拟任务书](contract.md)。这是有固定日期、设备和用例的示例。真实项目需另行确认适用条款、客户模板与签署权限。

## 复现

使用 Windows 11、带 SQLite 的 Python 3.12、桌面版 Microsoft Word，以及仓库中 `software-docs/scripts/requirements.txt` 列出的依赖。在仓库根目录用 PowerShell 7 执行。每轮选用新的工作目录和输出目录。不要把客户文件放入批处理输入目录。

```powershell
$ex = Join-Path $PWD 'examples/qinglan'
$work = Join-Path $PWD 'build/tests/qinglan-demo'
$dest = Join-Path $PWD 'dist/qinglan-demo'
New-Item -ItemType Directory -Path $work -ErrorAction Stop | Out-Null
New-Item -ItemType Directory -Path "$work/rendered" | Out-Null
Push-Location $work
try {
    python -B "$ex/qualify.py" > run.json
    if ($LASTEXITCODE) { throw '模拟测试失败，请保留日志' }
} finally {
    Pop-Location
}
python -B "$ex/books.py" "$work/run.json" "$work/draft"
if ($LASTEXITCODE) { throw '文稿生成失败' }
powershell.exe -NoProfile -STA -File software-docs/scripts/render.ps1 -Batch -InputDoc "$work/draft" -OutputDoc "$work/rendered"
if ($LASTEXITCODE) { throw 'Word 渲染失败' }
python -B "$ex/review.py" "$work/run.json" "$work/rendered" $dest
if ($LASTEXITCODE) { throw '请复核报告中的异常' }
```

- 运行件只有 `ql.py` 和 `scale.hex`。取帧不建库，首次有效登记或查询在当前目录建立 SQLite 库。不要在业务目录运行。
- `qualify.py` 用子进程按顺序运行 5 例 17 步，测试目录独立，原始结果输出至标准输出。失败记录不能生成通过版报告。
- `books.py` 使用 `content.py` 和仓库规则包。它会核对执行文件摘要、指令跟踪、状态码、输出和数据库前后状态。模拟排期固定在 2026 年 12 月，交付场景使用北京时间。复跑的实际时刻与性能可能不同，需保留原始日志区分轮次。
- `review.py` 从 Word 核实正文、编号、引用、矩阵和实测表，按 PDF 核对落页、页码、页眉与表格。示例短表要求在单页内显示。输出含 Word、核查报告和整套压缩包，含未签署标识。生成后仍需逐页目视核对。
- 压缩包中的项目库、计划与 Markdown 可用于定位来源。修改模板或更新真实项目时按主 Skill 的增量流程操作，禁止用本示例脚本覆盖人工修订稿。

## 独立复查交付包

将压缩包完整解压到新目录。以解压到 `build/tests/qinglan-unpacked` 为例，在仓库根目录运行以下命令。

```powershell
python -B software-docs/scripts/acceptance.py build/tests/qinglan-unpacked/manifest.json
```

对照解压目录下的 `证据/batch.json` 查看核查结果。退出码 1 表示错误，2 表示待核，0 表示自动核查未报问题。青岚固定样例预期为 2，且仅有 STR 的非预期结果与规程偏差两个空明细组待核。处置说明见包内核查报告。出现其他提示要逐项查明。

交付时另存压缩包摘要。复查沿用原始 `证据/run.json`，重新实测时另存日志。详见[第二阶段源码对照和验证](../../docs/phase2.md)。

## 全套字段核查和增量演练

新批次使用 [独立位置清单](expected_fields.py) 核实 20 类文档的 328 个位置。每册核对的字段数和可反查的需求见核查报告，精确位置见 `证据/ledger.json`。第二阶段旧包尚无此清单，可作为升级输入。若需原样复核旧包的 11 类绑定，使用当时的工具版本 `646f6e2`。新工具不会把旧记录认定为已完成 20 类字段核查。

在仓库根目录执行以下命令。输入为自行生成并已核实摘要的青岚 V1.0 完整包。新旧两批均使用固定模拟日期。使用空闲的输出路径，不读取其他项目的程序。

```powershell
$old = 'dist/QL-Phase2/青岚模拟项目及20类文档.zip'
$new = 'dist/QL-Phase3'
python -B examples/qinglan/upgrade.py $old $new
if ($LASTEXITCODE) { throw '增量演练未完成' }
python -B examples/qinglan/verify_update.py $old $new "$new/增量复核.json"
if ($LASTEXITCODE) { throw '成品复核失败' }
```

- 在测试目录复制受控模拟程序、镜像、任务书及验证脚本。V1.1、R02、BL02 将 SW05 未查到时的输出从 MISS 改为 NONE，退出码保持 1。数据库模式仍为 V1.0。验证脚本独立执行 17 步，并用修改版本标签的旧日志作反例。
- 在 V1.0 的 Word 副本模拟改写 SUM 3.7 段落和 DBDD 第 6 章表格。对照旧自动稿、回收稿和新自动稿合并。另存同格冲突副本，检查删除冲突、重复操作和无关章节。只将无冲突的两项示例修改带入本次计划并重新渲染。禁止用冲突候选替换自动基线。
- 独立复查时逐册核对交付包、外置 Word、章节差异和追踪对象。在临时副本中分别错改字段、删去整册绑定、重复一项和迁移位置。预期异常均须命中。增量演练证据包含测试用冲突稿，单独保管。
- 示例仅演示已确认变更和结构稳定的正文、平表。真实业务中仍需复核人工描述与新事实是否矛盾。未接受的修订、批注、格式、复杂对象和客户审批单独处理。

## 双客户、两轮升级

使用上述依赖，在仓库根目录的 PowerShell 7 中执行。使用全新的演练路径。两套客户资料独立生成，程序只在测试目录运行。每次调用 Python 使用新进程以隔离版本。渲染仅适用于本例本地生成的可信文件。

```powershell
$ex = Join-Path $PWD 'examples/qinglan'
$work = Join-Path $PWD 'build/tests/qinglan-customers'
$dest = Join-Path $PWD 'dist/qinglan-customers'
foreach ($client in 'lake','pine') {
    foreach ($n in 1,2,3) {
        python -B "$ex/campaign.py" prepare $work $client $n
        if ($LASTEXITCODE) { throw '准备失败' }
        if ($n -eq 1) { continue }
        $dir = Join-Path $work "$client/$n"
        pwsh -NoProfile -STA -File software-docs/scripts/render.ps1 -Batch -InputDoc "$dir/draft" -OutputDoc "$dir/rendered"
        if ($LASTEXITCODE) { throw 'Word 渲染失败' }
        python -B "$ex/verify_campaign.py" $work $client $n $dest
        if ($LASTEXITCODE) { throw '版本复核失败' }
    }
}
```

- 两套模拟模板分别使用澄湖资料中心和松庭技术馆的封面、页眉、字体、颜色与页边距。V1.1 为各自的纯自动基线。V1.2 将未命中输出从 NONE 改为 VOID，V1.3 将重复登记输出从 DUP 改为 SAME。
- 首轮程序模拟人工更换交接表图片、修改公式并添加彩色粗体说明。次轮使用上轮经 Word 保存的成品继续添加斜体说明。三方输入和日志保留在测试目录。两轮都对 20 类成品检查章节、字段、追踪、客户标识和受保护对象。
- 每批 ZIP 内含核查报告、模板和实际执行记录。另在临时副本逐册错改返回值和公式，保留错误定位，避免反例进入交付稿。解压后可用 `python -B software-docs/scripts/acceptance.py 解压目录/manifest.json` 复查。STR 异常和偏差两个零实例组待人工判断，预期退出码为 2。
- 适用范围见[复杂对象与语义核对](../../software-docs/references/roundtrip.md)。五项示例规则和人工对象核查方法见 [verify_campaign.py](verify_campaign.py)。

## 无标记客户稿与自由文本复核

从两套独立的 V1.3 纯自动稿开始。V1.4 将查询未命中从 VOID 改为 NULL。V1.5 将重复登记从 SAME 改为 HELD。保留每一轮的自动稿和人工稿，第二轮在 Word 重存的上一轮成品上继续修改。检查交接表、图片、表内公式及新增公式。按上节环境在全新目录运行。

```powershell
$ex = Join-Path $PWD 'examples/qinglan'
$work = Join-Path $PWD 'build/tests/qinglan-unmarked'
$dest = Join-Path $work '候选包'
foreach ($client in 'lake','pine') {
    foreach ($n in 3,4,5) {
        python -B "$ex/campaign.py" unmarked $work $client $n
        if ($LASTEXITCODE) { throw '无标记迁移失败' }
        if ($n -eq 3) { continue }
        $dir = Join-Path $work "$client/$n"
        pwsh -NoProfile -STA -File software-docs/scripts/render.ps1 -Batch -InputDoc "$dir/draft" -OutputDoc "$dir/rendered"
        if ($LASTEXITCODE) { throw 'Word 渲染失败' }
        python -B "$ex/verify_campaign.py" $work $client $n $dest
        if ($LASTEXITCODE) { throw '版本复核失败' }
    }
}
foreach ($zip in Get-ChildItem -LiteralPath $dest -Filter '*.zip') {
    python -B software-docs/scripts/reading.py $zip.FullName "$dest/$($zip.BaseName)-分段.json"
    if ($LASTEXITCODE) { throw '提取失败' }
}
```

由运行 Skill 的模型按[开放语义核对](../../software-docs/references/reading.md)逐包阅读分段和来源，生成各自的判读文件。发现问题时回到生成源整改，重新核对新版原文。以下以一包为例，每个客户和版本都要使用对应的判读文件。示例保留 STR 两个零实例组的人工核定项。

```powershell
$name = '澄湖资料中心-V1.4'
python -B "$ex/check_trial.py" "$dest/$name.zip" "$dest/$name-判读.json" "dist/qinglan-unmarked/$name.zip"
if ($LASTEXITCODE) { throw '判读复核或打包失败' }
```

## 浮动图、工作簿和三轮升级

使用独立的新目录，沿用上节命令，将 `$work` 改为 `build/tests/qinglan-extended`，将 `3,4,5` 改为 `3,4,5,6`，使用 `campaign.py extended`，输出选用全新的 `dist/qinglan-extended`。每轮必须等 Word 保存完成后再启动下一轮。V1.6 将未命中应答改为 EMPTY，数据库非空约束保持原样。

- 演练程序创建两套模板、未标记交接表、原生换算公式、带预览的内嵌 XLSX 和四周环绕浮动图。按已知模拟附件字节批准每个选位记录。不同批次的交接单、图片位置和文字格式分别核对。真实客户稿严禁直接沿用示例的自动批准做法。
- 每批核查将附件替换、预览替换、浮图移位及公式修改分别注入隔离副本。另运行 `python -B -m unittest discover -s tests -p test_attachments.py` 检查重名、互换、间隔段、冲突及伪装附件。带样式工作簿测试可选依赖为 openpyxl。
- 独立语义盲测可使用 `python -B examples/qinglan/blind_trial.py 渲染目录 新建隔离目录 题组.json 事实.md`。题组的 `pairs` 为 60 个“上下文|断言”字符串。输出 cases.json 回指 20 个 Word 副本中的段落或单元格。运行 Skill 的模型按独立依据逐组判读，锁定后才揭晓参考答案。题组及答案分开保管，禁止将反例纳入成品。
- 真实客户稿处理范围见[浮动图、内嵌表格与重复对象](../../software-docs/references/attachments.md)。

## 二进制工作簿、原生图形与未配对盲测

按上节另选新的测试目录和输出目录，将 `campaign.py extended` 改成 `campaign.py native`。安装脚本依赖中的 xlwt。每轮还会在各册加入一个 Excel.Sheet.8 交接登记表、两个矩形和一个箭头组成的流程图、一个浮动文本框。核查程序对二进制附件、组合位置和文字另做三次替换，并检查 Word 重存后的兼容分支与交接页。模拟稿使用已知数据和固定图标，禁止自动批准来源不明的附件。

要演练多表二进制附件和嵌套组合，使用新的输出目录，将 native 模式换成 portfolio。三轮均带登记表、逐轮追加的交接记录和 40 行抽查明细。图形中左侧步骤和过渡图元组成子组，分别采用燕尾箭头、菱形和右箭头。后续版本先读取上轮实际重存的表格，核实历史未变后再追加。模拟附件使用已知数据，禁止套用到未确认的客户内容。

要复现三层组合及静态文本附件，将 portfolio 换成 packets。每册另附一份 TXT 和一份 CSV。过渡图元旁的子组按二分之一缩放，含登记框和随版本变换的三角形、六边形或加号。按[附件核对说明](../../software-docs/references/attachments.md)确认可迁移范围。

未配对盲测使用已渲染的 20 册和一份独立的 UTF-8 文本，每行一句，共 20 至 500 句。每句各插入一个段落和另一册的表格，计分去重。测试副本不进入成品。以项目根目录为起点运行

```powershell
python -B examples/qinglan/discovery_trial.py prepare build/tests/blind $rendered $contract $lines
python -B examples/qinglan/discovery_trial.py lock build/tests/blind $topics
# 保存上一步打印的摘要，取得答案后再执行
python -B examples/qinglan/discovery_trial.py score build/tests/blind $lines $key $hash
```

测量低字面相似度时，按[本地语义检索说明](../../software-docs/references/discovery.md)配置模型，将模型目录作为 prepare 的最后一个参数，紧接在 `$lines` 后。锁定时绑定字符检索和向量检索的结果。score 分别统计这两条路径、两者合并、独立归组和最终判读。测试集扩大至 160 句时，共有 12720 个无向组合。揭晓后引入的上版补查单列复测。

`$topics` 按[开放分组](../../software-docs/references/discovery.md)填写，并增加 conflicts 数组。每项包含两个已归组段号组成的 ids 和判为冲突的 reason。每条新增陈述都要归组或列为单独待复核。样本行号不用于分组。冻结时绑定样本文件摘要，改序后须重新生成。答案文件按原样本行号列出相关句对，用英文逗号分隔，例如 `01-03A,02-06B`。A 表示可并存，B 表示冲突。其余为无关对。编号位数与总句数一致，左侧补零，例如 120 句时写作 `001-003A`。score.json 只统计新增样本内部的无向组合，120 句对应 7140 对。
