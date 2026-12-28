# TinyRepro

把一份会触发导入错误的表格缩到少数几行，同时复核你选定的错误标识。TinyRepro 在本机删行，保留表头、列顺序、键列与精确单元格值。支持 UTF-8 CSV 和严格受限的单工作表 XLSX。Python 3.9+，运行时只用标准库。

[中文离线图文教程](quickstart.zh.html) · [English guide](#english) · [软件许可](LICENSE) · [第三方声明](THIRD_PARTY.md)

## 试跑两个合成样例

下载源码 ZIP 并解压，进入包含本 README 的目录。在 macOS / Linux 上运行以下命令。Windows 可将两处 `python3` 都换成 PATH 中的 `python`，或都换成 `py -3`。目标目录必须尚未存在。

```sh
python3 -m tinyrepro examples/survey.csv --out demo-survey --key response_id --signature SURVEY_CODE_COLLISION -- python3 examples/check_import.py "{input}"
python3 -m tinyrepro examples/inventory.xlsx --out demo-stock --key item_id --signature STOCK_UNIT_CONFLICT -- python3 examples/check_import.py "{input}"
```

两个样例各有 8 行数据。问卷导入把不同文本码 `01` 和 `1` 转成同一个整数。缩减后可看到这两行；只留 `01` 会触发另一个错误，不能交付。库存样例留下同一文本货号 `01` 的两种冲突单位，并保留数值数量和布尔启用状态。这些是项目自带的独立合成导入检查。

在输出目录查看 `reduced.csv` 或 `reduced.xlsx`，再看 `report.json`；`report.html` 是可以直接离线打开、隐藏数据单元格与本机路径的摘要网页（适合优先分享，仍需人工审阅）。报告包含 SHA-256、前后字节与行数、原始数据行号（第一个数据行为 1）、保留的列名和类型、各类检查次数、耗时及精确复跑参数。`search.exhausted_without_uncertainty` 与兼容保留的旧字段 `one_row_minimal_verified` 同值，只表示搜索穷尽且没有不稳定/不确定结果，不证明全局单行最小。从源码目录复核问卷结果：

```sh
python3 -m tinyrepro demo-survey/reduced.csv --verify-only --signature SURVEY_CODE_COLLISION -- python3 examples/check_import.py "{input}"
```

**分享前人工审阅。** 所有列名与保留的单元格都取自原表，即使只剩两行也可能包含个人资料。报告也可能含本机路径、列名或自定义检查参数。工具不会自动脱敏或上传结果。

## 接入自己的检查器

在 `--` 后明确传入本机可信程序及其参数，使用一个单独的 `"{input}"` 参数。每次运行都有新的临时目录和候选副本。程序正常退出（状态码 0），在 stdout 输出一个 UTF-8 JSON 对象。协议严格区分三种结果：

| 检查器 stdout | 含义 |
| --- | --- |
| `{"status":"fail","signature":"ORDER_UNIT_CONFLICT"}` | 仅当标识与 `--signature` 完全相同，才接受目标错误 |
| `{"status":"pass"}` | 本次导入通过 |
| `{"status":"invalid"}` | 这份候选不满足检查器的输入条件 |

额外字段、重复 JSON 键、非零退出、格式错误和超量 stdout 归为 `inconclusive`。另一个错误标识记为 `different`，超时记为 `timeout`。stderr 不参与判定。检查器应把稳定的业务错误写成标识，避免引用行号、时间戳或临时文件名。路径类参数尽量写绝对路径，已有文件参数会在进入临时目录前解析。检查器仍拥有当前用户的权限，请使用你信任的本地程序。

重复指定 `--key` 可声明复合键。TinyRepro 保留全部列与原有行序，允许重复键值。默认每次 3 秒，总共最多 128 次。可用 `--timeout`（0.05 至 60 秒）及 `--max-checks`（6 至 512 次）调整。原件连续两次命中；若全表重建改变字节，再验证重建版本。每个采纳的删行结果以及最终成品也分别复核两次。耗尽预算时，仍可得到已确认的阶段结果。

## English

TinyRepro finds a smaller ordered set of rows that still triggers your chosen import-check failure. It adapts the published sequential **ddmin** algorithm to original row indices. It tests the header-only case and keeps every column. Search can reach a point where no single row can be removed. A budget stop or an unresolved check limits that conclusion. Global minimum size is not guaranteed.

**Run.** Use either example command above from a source checkout. The first reduces a text-code collision, the second an inventory unit conflict. Both include an independent local checker and synthetic data. For a single portable executable archive, download `tinyrepro.pyz` from the release, or build it offline with `python3 tools/build_zipapp.py tinyrepro.pyz`. Run `python3 tinyrepro.pyz --help`. The examples and offline tutorial ship in the source archive. Optional installation into an environment with package build tooling is available with `python3 -m pip install .`; the installed command is `tinyrepro`.

**Connect a checker.** Pass an explicit trusted executable and arguments after `--`, with exactly one standalone `{input}` placeholder. Use the zero-exit, single-object JSON protocol above. A different failure, invalid candidate, timeout, crash or malformed response cannot qualify as the selected failure. The checker gets a disposable working directory, a reduced environment and a private candidate. It retains your OS-user permissions. Keep checkers deterministic and avoid network or other side effects. On Windows the direct executable must be an .exe. Use a single-process checker that exits cleanly. On timeout TinyRepro terminates the direct Windows process; background descendants may survive and hold temporary files. On macOS/Linux it also signals descendants in the checker process group.

**Read the result.** Inspect the fixture and the JSON report. The report includes input and output SHA-256, schema, keys, before/after row and byte counts, observed cell types, dispositions and timing. Byte size can grow when a workbook is repacked. Use the `rerun_argv` array from `rerun_working_directory` to verify the fixture twice, or use the explicit `--verify-only` command above. Local paths in these fields may need updating on another computer. The input is opened read-only. An existing result directory is refused.

**Format profile.** CSV uses UTF-8 with an optional BOM, comma delimiters, quoted fields, and rectangular records. Field values are always text. XLSX accepts a plain visible single worksheet with a row-one header, unique text column names and supported literal cells. Plain numeric, boolean and string cells keep their types. Unsupported workbook features, including formulas, custom formatting, macros, named ranges, relationships to external data and additional sheets, are refused before a checker runs. Export to a **separate** plain file only if it still reproduces the same issue. The 8 MiB input cap and additional format limits also apply to local examples.

**Tests.** From the checkout, run `python3 -m unittest discover -s tests -v`. The suite includes process-level CLI checks, a deterministic portable build, an independent XLSX reader and negative cases. GitHub Actions defines Linux, macOS and Windows jobs. Check their actual status for the commit you use.

**Privacy.** Every retained row can still contain original sensitive values. Review the reduced document and report before sharing. Only the two bundled demonstration inputs are intended for public distribution.

[Release history](CHANGELOG.md) · [Algorithm attribution and notices](THIRD_PARTY.md) · [MITNC-1.0](LICENSE)

本分支中本项目有权授权的原创材料使用 [MITNC-1.0](LICENSE)。已发布的旧版、第三方组件和单独标注许可的快照，均保留各自的原许可。
