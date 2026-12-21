# 從 DWG 到發圖清單

[返回首頁](../README.md) · [圖框與欄位設定](CONFIGURATION.zh-TW.md)

## 選擇檔案

完整解壓縮免安裝包，再雙擊 `DrawingList.exe`。選取本次 DWG，單檔上限 512 MiB。可用 **ADD DWG** 從不同資料夾追加同名檔。首次發圖用空白範本，後續發圖請選上一次已發出的 XLS 或 XLSX，以便讀取歷史標記。

## 掃描與核對

1. 在 ADMIN SETTINGS 核對圖框名稱與圖號標籤，按 SAVE INPUT SETTINGS。掃描後可在 DISCOVERED BLOCKS 查看有哪些圖塊和屬性。
2. 設定 DRAWING SIZE 和 CURRENT BATCH，按 SCAN DRAWINGS。含 Field 的 DWG 每次重新計算，無 Field 且驗證成功的結果可重用快取。
3. 核對每檔結果。重試失敗的 DWG，或勾選「我已核對失敗檔案，本次只匯出成功讀取的圖紙」。若同一配置有多個符合的圖框，核對各圖號、選取圖框並確認。
4. 綠色代表自動分類，藍色代表手動指定，琥珀色代表待確認。圖號代碼衝突時請手動選擇分類。確實屬於 OTHER DRAWINGS 時按 CONFIRM OTHER。
5. 按「更新預覽」，確認工作表、實際列號、舊標記及本批欄位，核對新增、重發與保留張數，再按 GENERATE DRAWING LIST。

## 續發與列印

XLS 與 XLSX 均以圖號合併。舊圖重排時歷史標記隨圖號移動，本次未重發的舊圖保留，新增圖紙的舊批次欄留白。樓層依 B2、B1、GF、L1、L2、L10、RF 排列，別名僅影響分組與排序。

勾選 CURRENT BATCH 時，新批次欄同時標記本次圖紙與 Tender。取消勾選可保留既有批次而不新增標記。發圖目的圖例前有五列空白。請用 Excel 列印預覽核對最後幾張圖紙和圖例，分頁取決於可用的印表機。

## 本機資料

已儲存的圖框設定預設放在 `%LOCALAPPDATA%\DrawingList\local-settings.json`。服務也會嘗試讀取舊版安裝目錄中的設定。快取與診斷保留 30 天，可在 ADMIN SETTINGS 立即清除。清除前先保留仍需要的錯誤紀錄。
