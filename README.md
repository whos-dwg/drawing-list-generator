![Drawing List Generator](app/public/assets/drawing-list-generator-cover.png)

# Drawing List Generator

[![v8.21](https://img.shields.io/badge/version-v8.21-1845B9)](https://github.com/whos-dwg/drawing-list-generator/releases/tag/v8.21) [![Core tests](https://github.com/whos-dwg/drawing-list-generator/actions/workflows/core-tests.yml/badge.svg)](https://github.com/whos-dwg/drawing-list-generator/actions/workflows/core-tests.yml) [![MIT](https://img.shields.io/badge/license-MIT-237A57)](LICENSE)

批次讀取 AutoCAD 配置頁的圖框，檢查圖號與分類，將本次發圖合併到既有 Excel 圖紙清單。DWG 與活頁簿都在 Windows 本機處理。

**[下載 Windows 免安裝版 v8.21 · 37.8 MB](https://github.com/whos-dwg/drawing-list-generator/releases/download/v8.21/DrawingList-Generator-v8.21-Windows-Portable.zip)** · [校驗檔](https://github.com/whos-dwg/drawing-list-generator/releases/download/v8.21/SHA256SUMS.txt) · [發布說明](https://github.com/whos-dwg/drawing-list-generator/releases/tag/v8.21) · [English](README.en.md)

[快速開始](#快速開始) · [圖框設定](docs/CONFIGURATION.zh-TW.md) · [續發與列印](docs/USAGE.zh-TW.md) · [疑難排解](docs/TROUBLESHOOTING.zh-TW.md) · [版本紀錄](CHANGELOG.md)

## v8.21 更新

每次勾選 **CURRENT BATCH** 發圖，若有設置頁尾出圖資訊欄位，清單下方的 **Tender 投標** 會在同一批次欄寫入 `v`，先前批次的標記會留在原欄。若上一批是 D 欄，這批是 E 欄，重發圖紙會保留 D 欄紀錄並在 E 欄加註。新圖紙的 D 欄留空。

- **發圖目的**。清單或既有頁尾內容後保留五列空白，再放五列 Purpose of Issue 圖例。列印範圍到圖例末列。Excel 依可用印表機的分頁結果調整間距，讓圖例和最後幾張圖紙同頁。
- **圖紙分類**。LF 活動家具詳圖與 DL 裝飾燈具詳圖各自成組。歷史清單中歸在 DETAILS、且代碼能明確判別的圖紙也會重新分組，保留原圖號與發圖紀錄。

## 快速開始

1. 完整解壓縮下載的免安裝版，保留 `DrawingList.exe`、`app` 與 `runtime` 的相對位置。雙擊 `DrawingList.exe` 開啟本機工作台。
2. 選擇 DWG，每檔上限 512 MiB。用 **ADD DWG** 加入其他資料夾的檔案。首次發圖選空白 Excel 範本，續發選上次發出的清單。
3. 在 **ADMIN SETTINGS → CAD INPUT** 確認圖框與屬性。預設圖框是 `A1_TITLE_EN`，圖號取自 `DWG_NUMBER`。選擇尺寸，確認是否勾選 **CURRENT BATCH**。
4. 按 **SCAN DRAWINGS**。若同一配置有多個圖框，勾選本次要發出的圖框並確認。失敗檔案可單獨重試，或核對後明確接受只匯出成功的圖紙。
5. 處理重複圖號、欄位計算失敗與分類衝突。核對預覽中的實際工作表、列號、批次欄及張數，按 **GENERATE DRAWING LIST** 下載。

## 續發範例

上次發圖用 D 欄，本次用 E 欄。下表省略分類與空白列，展示歷史標記如何跟著圖號移動。

| 圖號或圖例 | 本次狀態 | D | E |
| --- | --- | --- | --- |
| L2-LF-201 | 重發 | v | v |
| L2-LF-202 | 新增 | | v |
| L2-DL-001 | 保留 | v | |
| Tender 投標 | 發圖目的 | v | v |

## 系統需求

| 項目 | 使用條件 |
| --- | --- |
| Windows | 免安裝版隨附 Node.js，請從啟動器進入已授權的本機工作階段 |
| AutoCAD | 優先使用 2021。原發行說明列為已驗證目標，2018、2026 隨附掃描器仍待裝置測試 |
| Excel | 桌面版 Excel，支援一般 XLS 與 XLSX。活頁簿會先檢查巨集、外部資料及嵌入物件 |
| 列印 | Excel 需要可用的印表機才能計算分頁，可用 Microsoft Print to PDF |

本機設定、快取與診斷資料預設位於 `%LOCALAPPDATA%\DrawingList`。快取與診斷紀錄保留 30 天。詳見[資料與安全](SECURITY.md)。

## 開發與驗證

從儲存庫根目錄執行 `cd app`，然後執行 `npm test`。20 項核心測試涵蓋發圖標記、分類、欄位失敗及批次處理。AutoCAD、Excel 與實際列印需另行實測。原包診斷識別仍顯示 v8.20，詳見[版本說明](docs/releases/v8.21.zh-TW.md)。

[架構與啟動方式](docs/ARCHITECTURE.md) · [合成範例](examples/README.md) · [貢獻指南](CONTRIBUTING.md) · [MIT](LICENSE) · [第三方聲明](THIRD_PARTY_NOTICES.md) · [whos-dwg](https://github.com/whos-dwg)
