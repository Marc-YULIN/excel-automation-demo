English | [繁體中文](README.zh-TW.md)

# excel-automation-demo: Merge Many Excel Reports in One Click

[![CI](https://github.com/Marc-YULIN/excel-automation-demo/actions/workflows/ci.yml/badge.svg)](https://github.com/Marc-YULIN/excel-automation-demo/actions/workflows/ci.yml) ![.NET 10](https://img.shields.io/badge/.NET-10-512BD4) ![License: MIT](https://img.shields.io/badge/license-MIT-green)

C# / .NET 10 Excel automation demo: merges messy branch reports into one formatted summary workbook in one click.

Takes the monthly Excel reports that each branch maintains by hand and merges them in one click into a formatted report: branch subtotals, item ranking, a merged detail table, and an automatic list of problem rows. No macros, and it does not depend on your Office version.

## What problem does it solve?

Every month, reports from 3 branches have to be combined into one. Doing it by hand usually looks like this:

| Step | Manual work | This tool |
|---|---|---|
| Open files and copy/paste each branch's data | Open each file one by one, careful not to paste the total row | Automatically reads every `.xlsx` in the folder |
| Handle inconsistent formats | Extra spaces in item names, numbers stored as text, fixed row by row | Cleaned automatically |
| Find bad data | Done by eye, often missed | Listed in the "Anomalies (異常資料)" sheet with file name and row number |
| Calculate branch subtotals and item ranking | PivotTables or formulas, rebuilt every month | Generated automatically |
| Apply formatting (thousands separators, dates, colors) | Adjusted by hand | Applied automatically |
| **Time spent** | **About 30–60 minutes** | **About 1 second** |

## Screenshots

**Original monthly report** (one per branch, Taipei branch shown as an example)

![Taipei branch sales report, October 2026](docs/images/excel-before.png)

**Summary report produced in one click** (Overview sheet)

![Summary report: Overview sheet](docs/images/excel-after.png)

```text
已產生 3 份 2026-10 範例月報：
  sample-input\分店月報_台北店_2026-10.xlsx
  sample-input\分店月報_台中店_2026-10.xlsx
  sample-input\分店月報_高雄店_2026-10.xlsx

讀取 3 個檔案，有效資料 338 筆，異常 3 筆
  台中店：NT$144,000（35.7%）
  台北店：NT$140,660（34.8%）
  高雄店：NT$119,010（29.5%）
  ! 分店月報_台中店_2026-10.xlsx 第 97 列：金額無法辨識
  ! 分店月報_台北店_2026-10.xlsx 第 71 列：金額無法辨識
  ! 分店月報_高雄店_2026-10.xlsx 第 87 列：金額無法辨識

完成，耗時 0.5 秒
彙總報表：彙總報表.xlsx
```

The generated `彙總報表.xlsx` (summary report) contains:

| Sheet | Contents |
|---|---|
| Overview (總覽) | Per-branch transaction count, total quantity, total amount, share, and best-selling item; the total row uses a SUM formula so you can verify it in Excel yourself |
| Item Ranking (品項排行) | Ranked by amount, top three highlighted, with data bars, and amounts listed per branch |
| Merged Details (合併明細) | All branch data combined into a single Excel table, ready to filter or use for PivotTables |
| Anomalies (異常資料) | Data that could not be interpreted automatically: source file, row number, issue, and original content |

## Key Features

- **Does not depend on a fixed layout**: finds the header row automatically (it need not be row 1) and reads columns in any order
- **Cleans common hand-typing problems automatically**: leading/trailing spaces in item names, numbers stored as text, amounts like "NT$ 1,200", and dates stored as text
- **No silent miscalculation**: data it cannot interpret (for example an amount entered as "N/A") is excluded and listed, rather than treated as 0
- **Skips manual total rows**: avoids double counting
- **Reproducible sample data**: fake data is generated with [Bogus](https://github.com/bchavez/Bogus); the same random seed produces the same content
- **Tested**: 16 tests covering file reading and cleaning, summary calculations, and the end-to-end flow

## How to Run

Requires the [.NET 10 SDK](https://dotnet.microsoft.com/download).

```bash
git clone https://github.com/Marc-YULIN/excel-automation-demo.git
cd excel-automation-demo

# One-click demo: generate 3 sample monthly reports → merge them
dotnet run --project src/ExcelAutomationDemo

# Merge only your own files (put them in a folder named my-reports)
dotnet run --project src/ExcelAutomationDemo -- merge --dir my-reports --output 十月彙總.xlsx

# Run the tests
dotnet test
```

| Command / option | Description |
|---|---|
| (no command) | One-click demo: generate sample monthly reports, then merge them right away |
| `generate` | Only generate the sample monthly reports |
| `merge` | Only merge the monthly reports in the folder |
| `--dir <folder>` | Folder containing the monthly reports; default `sample-input` |
| `--output <file name>` | File name of the summary report; default `彙總報表.xlsx` |
| `--month <yyyy-MM>` | Month of the sample data; default is last month |
| `--seed <number>` | Random seed; default 42 |

Each monthly report must contain four columns: date, item, quantity, and amount (日期、品項、數量、金額). The branch name is taken from the file name `分店月報_{branch}_{yyyy-MM}.xlsx`; if the file name does not match this pattern, the file name itself is used.

## Project Structure

```text
src/ExcelAutomationDemo/
  Program.cs                Command-line commands and options
  SampleDataGenerator.cs    Generates sample monthly reports with Bogus (with deliberate formatting problems)
  BranchReportReader.cs     Reads files, finds the header row, cleans data, records anomalies
  ReportCalculator.cs       Branch subtotals and item ranking (pure calculation)
  SummaryReportWriter.cs    Writes the 4-sheet summary report
  ExcelLayout.cs            Column-width calculation that handles Chinese text well
tests/ExcelAutomationDemo.Tests/
```

Excel reading and writing uses [ClosedXML](https://github.com/ClosedXML/ClosedXML) (MIT license, free for commercial use); Office does not need to be installed.

## Services This Can Be Customized Into

- **Multi-file merging**: combine reports from branches, salespeople, or months into one
- **Fixed-format reports**: automatically produce weekly reports, monthly reports, or statements in your company's format
- **Data checks**: find duplicates, missing entries, and amounts that do not add up
- **Scheduled runs**: generate at a fixed time every day or month and email the result automatically
- **Other data sources**: pull data from databases, Google Sheets, or CSV exports from your systems

## License

[MIT](LICENSE)
