# BatchDesk Pro — Zero-Dependency Excel / CSV Batch Merger & Conflict Auditor

[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)](LICENSE)
![Python 3.9+](https://img.shields.io/badge/Python-3.9%2B-blue.svg)
![Zero Dependencies](https://img.shields.io/badge/Dependencies-None%20(Stdlib%20Only)-brightgreen.svg)

> **English** · [中文说明](#中文说明) · **[Free CSV Checker](https://ljr545.github.io/batchdesk-pro/tool/csv-conflict-checker.html)** · **[CSV UTF-8 BOM Fixer](https://ljr545.github.io/batchdesk-pro/tool/csv-encoding-bom-fixer.html)** · **[Bilingual SRT Tool](https://ljr545.github.io/batchdesk-pro/tool/srt-bilingual-cleaner.html)** · **[Storefront](https://ljr545.github.io/batchdesk-pro/)**

A pure Python standard-library GUI & CLI utility that merges folders of mixed `.xlsx` and `.csv` spreadsheets by header, preserves leading zeros (`0001`), **isolates conflicting IDs instead of silently deleting rows**, neutralizes spreadsheet formula injection, and exports a native 5-sheet `.xlsx` workbook + UTF-8-BOM `.csv` files + an interactive offline HTML audit report.

## Why BatchDesk Pro?

When reconciling weekly Excel/CSV exports from different teams or shifts, three common issues break spreadsheets:
1. **Mismatched column orders** across files (`OrderID, Item, Qty` vs `Item, Qty, OrderID`).
2. **Lost leading zeros** (`0001` silently converted to integer `1`).
3. **Silent data loss**: standard deduplication drops conflicting rows sharing the same ID (`Qty=18` in Sheet A vs `Qty=17` in Sheet B) with no warning.

**BatchDesk Pro** solves all three locally with **zero third-party packages** (`zipfile`, `xml.etree.ElementTree`, `csv`, `tkinter` only):
- **Mixed `.xlsx` & `.csv` folders**: auto-aligns headers and supports UTF-8 / UTF-8-BOM / GB18030 / GBK CSV encodings.
- **Exact Duplicate vs. Conflict Isolation**: identical duplicates are safely skipped; conflicting rows sharing a key are isolated into `Conflict_Review` with exact source filename, sheet name, and row number.
- **Read-only Source Safety**: original files are never modified; every run writes to a fresh timestamped output folder.
- **Formula-Injection Protection**: leading `=`, `+`, `-`, `@` values are neutralized as text.
- **Native 4-in-1 Export**: 5-sheet `.xlsx` workbook + CSV exports + filterable offline HTML audit report.

### Quick Start (Source)

Requires Python 3.9+ (with Tkinter included, no `pip install` needed).

```bash
# 1. Launch GUI
python batchdesk_pro.pyw

# 2. Run headless smoke test on the 5 bundled fictional sample files
python batchdesk_pro.pyw --smoke ./samples ./out 单号 数量

# 3. Run unit tests
python -m unittest discover -s tests -v
```

### Don't Want to Install Python — Or Need Custom Automation?

Get the ready-to-run **Windows 10/11 standalone `.exe`** bundle (includes English GUI + quick-start README + 5 fictional sample files, no Python setup required):
- **Global download (Payhip / PayPal)**: https://payhip.com/b/C9X5O

Need custom Excel/CSV/PDF automation, digital PDF table extraction, or FFmpeg batch video & bilingual SRT subtitles? Hire me directly on Fiverr:
- **Python Automation Scripts (Excel / CSV / PDF)** — from $15: https://www.fiverr.com/jinyonggu/build-python-automation-scripts-for-excel-csv-and-pdf-files
- **Digital PDF Tables to Clean Excel & CSV** — from $15: https://www.fiverr.com/jinyonggu/extract-digital-pdf-tables-into-clean-excel-and-csv-files
- **FFmpeg Batch Video & Bilingual SRT Subtitles** — from $15: https://www.fiverr.com/jinyonggu/batch-process-videos-and-bilingual-srt-subtitles-with-ffmpeg

---

## 中文说明

> 纯 Python 标准库实现，支持 `.xlsx` + `.csv` 混合目录一键按表头对齐合并、主键智能去重、同单号冲突隔离标红、编号前导零保护，并原生导出 5 工作表 `.xlsx` + UTF-8-BOM `.csv` + 可筛选离线 HTML 核对报告。

### 为什么做这个工具？

日常合并多张早晚班表、订单表或财务明细时，普通复制粘贴和 Excel「删除重复项」有三个高频翻车点：
1. **列顺序不一致**：早班表是 `单号, 品名, 数量`，晚班表是 `品名, 数量, 单号`，直接粘贴容易错列。
2. **前导零丢失**：编号 `0001` 一合并就变成数字 `1`。
3. **同号冲突被静默吞掉**：同一单号在表 A 写 `18`、表 B 写 `17`，直接按主键去重会悄悄删掉其中一行，事后查不出哪张原表录错了。

**BatchDesk Pro** 把上述边界一次性兜住：
- **零外部依赖**：仅用 Python 3 标准库（`zipfile`, `xml.etree.ElementTree`, `csv`, `tkinter`），无需 `pip install pandas/openpyxl`。
- **混合格式兼容**：同时扫描文件夹内的 `.xlsx`（可选首表或全部工作表）和 `.csv`（自动兼容 UTF-8 / UTF-8-BOM / GB18030 / GBK）。
- **冲突隔离不误删**：完全一致的重复行自动跳过；同主键但内容不同的行整组标红进入「待复核冲突清单」，保留来源文件名、工作表名与原行号。
- **原件只读零改动**：每次运行在输出目录新建时间戳文件夹，绝不覆盖源文件。
- **四合一原生导出**：
  - `合并去重结果.xlsx`（原生 OOXML 工作簿，含 `汇总概览`、`有效保留明细`、`待复核冲突清单`、`全量核对明细`、`文件提示` 5 个工作表，前导零按文本保存并做公式注入防护）
  - `保留记录.csv` / `核对明细.csv` / `文件提示.csv`（UTF-8-BOM，Excel 双击不乱码）
  - `核对报告.html`（离线可视化报告，支持按“全部 / 保留 / 待复核 / 跳过重复”一键筛选）

### 实测结果（内置 5 份虚构样例）

内置 `samples/` 包含 4 份 `.xlsx`（列序不同的早晚班表、缺列表、空表）和 1 份 `.csv`（含跨格式重复单号与新增单号）：
- 扫描文件数：`5`（异常空表自动写入 `文件提示`）
- 读取总行数：`12`
- 有效保留：`6` 行（合计数量 `50`，单号 `0001` 前导零完好）
- 跳过完全重复：`2` 行（含 `.xlsx` 跨表重复与 `.xlsx`/`.csv` 跨格式重复）
- 待复核隔离：`4` 行（同单号数量 `18 vs 17` 双行冲突 + 空主键 + 缺失数值）

### 不想配置 Python 环境？

- **国内 Windows 免安装双击版**：在闲鱼搜索「Excel批量合并去重工具Windows绿色免安装」（¥19.90，含中文说明书与测试样例，支持按业务表头定制规则）。
- **海外英文 Windows 独立版（Payhip / PayPal）**：https://payhip.com/b/C9X5O

### 开源协议与说明

- 本项目基于 [MIT License](LICENSE) 开源。
- 仓库内全部样本与截图均为自建虚构数据；开发与测试过程使用了 AI 辅助工具，所有边界用例均经过本地自动化测试与 Excel 打开验收。
