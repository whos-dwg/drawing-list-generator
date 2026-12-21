# 架構與開發

[首頁](../README.md) · [操作指南](USAGE.zh-TW.md)

## 本機啟動

免安裝版由 `DrawingList.exe` 建立本機工作階段。從原始碼啟動時，在儲存庫根目錄執行以下指令，開啟終端機顯示的完整工作階段網址。預設連接埠為 4310，可用 PORT 調整。網址含工作階段資訊，請勿貼到 Issue。

~~~powershell
cd app
node server.mjs
~~~

## 處理流程

| 檔案 | 責任 |
| --- | --- |
| `app/server.mjs`、`local-service.mjs` | 本機 HTTP 服務、工作階段檢查、佇列、工作逾時與資料清理 |
| `public/app.js`、`public/batch-scan.mjs` | 檔案明細、重試、部分成功確認與多圖框選取 |
| `workers/cad-installations.ps1`、`run-cad-scan.ps1` | 偵測 AutoCAD，優先使用 2021，載入對應年份 DLL 執行 DLSCANFILE |
| `cad-input.mjs`、`scan-cache.mjs` | 屬性映射與快取資格。含 Field 的圖紙須重算 |
| `core.mjs`、`floor-order.mjs` | 分類、驗證、樓層與補圖排序 |
| `workbooks.mjs`、`revision.mjs` | 活頁簿檢查、圖號合併、批次欄位及發圖目的圖例 |
| `workers/workbook-register.ps1`、`WorkbookPreflight.cs`、`ExcelProcessJob.cs` | 範本預檢、獨立 Excel 處理程序、寫入與列印分頁 |

## 測試範圍

在 `app` 執行 `npm test`。測試使用合成資料，涵蓋圖框映射、分類、重複圖號、欄位錯誤、批次保留及 Tender 標記。實際 DWG 掃描、Excel 寫入與印表機分頁需在目標環境另測。

此版隨附三個年份的預編譯掃描 DLL，未附相應的掃描器或啟動器原始碼。舊版材料可在 [v8.13](https://github.com/whos-dwg/drawing-list-generator/tree/v8.13) 查閱。GitHub 原始碼封存不含啟動器與 Node.js 執行檔。
