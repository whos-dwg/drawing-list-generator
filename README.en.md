![Drawing List Generator](app/public/assets/drawing-list-generator-cover.png)

# Drawing List Generator

[![v8.21](https://img.shields.io/badge/version-v8.21-1845B9)](https://github.com/whos-dwg/drawing-list-generator/releases/tag/v8.21) [![Core tests](https://github.com/whos-dwg/drawing-list-generator/actions/workflows/core-tests.yml/badge.svg)](https://github.com/whos-dwg/drawing-list-generator/actions/workflows/core-tests.yml) [![MIT](https://img.shields.io/badge/license-MIT-237A57)](LICENSE)

Read title blocks across AutoCAD layouts, review classifications and update an Excel drawing register locally on Windows.

**[Download v8.21 for Windows](https://github.com/whos-dwg/drawing-list-generator/releases/download/v8.21/DrawingList-Generator-v8.21-Windows-Portable.zip)** · [SHA-256](https://github.com/whos-dwg/drawing-list-generator/releases/download/v8.21/SHA256SUMS.txt) · [Release notes](docs/releases/v8.21.en.md) · [繁體中文](README.md)

## What changed

With **CURRENT BATCH** selected, provided that a footer containing issuance information has been configured, the **Tender** row receives a `v` in the same column as the drawings issued in that batch. Previous marks stay in their original columns.

- Five spacer rows precede a five-row Purpose of Issue legend. The print area ends at the legend. Excel uses the available printer’s page metrics to keep it with the last drawings.
- LF and DL now have separate LOOSE FURNITURE DETAIL and DECORATIVE LIGHTING DETAIL sections. Unambiguous older numbers in DETAILS move to the appropriate section with their issue history.

## Quick start

1. Extract the entire portable package and launch `DrawingList.exe`. Keep `app` and `runtime` beside the launcher. The GitHub source archive omits the launcher and runtime.
2. Select DWGs up to 512 MiB each. For the first issue use a blank workbook. For a revision use the previous issued XLS or XLSX.
3. In **ADMIN SETTINGS → CAD INPUT**, set exact block names and attribute tags. The defaults are `A1_TITLE_EN` and `DWG_NUMBER`. Save your mappings, choose the sheet size and check **CURRENT BATCH**.
4. Scan drawings. Select and confirm frames for layouts with multiple matches. Retry failed files or explicitly accept only the successful files.
5. Resolve duplicate numbers, field failures and category conflicts. Review the worksheet, batch column, previous marks and counts of new, reissued and retained drawings before generating.

## Requirements and support

Use Windows, AutoCAD, desktop Microsoft Excel and an available printer such as Microsoft Print to PDF. AutoCAD 2021 is preferred and identified as validated in the supplied notes. The 2018 and 2026 adapters await device testing. Use plain workbooks without macros, external data or embedded objects.

Settings and generated records default to `%LOCALAPPDATA%\DrawingList`. Cache and diagnostic records expire after 30 days. The bundled server still identifies itself as v8.20 in diagnostics.

Run `npm test` from `app` for the 20 core tests. CAD, Excel and printer integration require separate validation. See the [architecture guide](docs/ARCHITECTURE.md), [changelog](CHANGELOG.md), [security policy](SECURITY.md), [MIT license](LICENSE) and [third-party notices](THIRD_PARTY_NOTICES.md).
