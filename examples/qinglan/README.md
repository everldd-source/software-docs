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
