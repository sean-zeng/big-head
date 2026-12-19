---
name: books-stock-sync
description: >-
  根據公司每日庫存表（含本倉與凱耀倉）與博客來供應鏈系統的「百貨轉單可供貨量異動」資料進行比對，依既定規則產出庫存下調核對明細表（xlsx）與調整任務清單。凡是使用者提到博客來庫存調整、博客來供應鏈、ec-supplier.books.com.tw、百貨轉單可供貨量、跨平台同步博客來庫存，即使沒有明說 skill 名稱，也務必使用此 skill。
---

# books-stock-sync（博客來百貨轉單可供貨量同步 SOP）

將公司目前庫存（本倉 + 凱耀倉）與 **博客來供應鏈系統**（`https://ec-supplier.books.com.tw/shipper/available_stock/`）的轉單可供貨量進行精準比對，產出供人工核對的異動明細表，並在確認後安全地完成逐筆下調與驗證。

> **安全原則**：預設**只產出本地 `.xlsx` 核對報表，未經使用者明確確認，絕對不要直接修改博客來後台或按「儲存」**。

## 庫存調整規則（預設 SOP）

以 **可用總庫存 = `本倉 + 凱耀`**（若凱耀欄空白則視為 `0`）判斷，**僅在「博客來轉單可供貨量 > 目標庫存」時向下調整，不自動加量**：

| 公司總庫存（本倉 + 凱耀） | 博客來目標可供貨量上限 | 動作 |
| --- | --- | --- |
| `< 3`（0、1、2） | **`0`** | `可賣數量減少多少數量` 填 `原量` |
| `3 ～ 5`（含 3 與 5） | **`1`** | 若原量 > 1，減少至 **`1`** |
| `> 5` | **`本倉 + 凱耀`** | 若原量 > 總庫存，減少至總庫存 |

> 註：博客來此頁面官方說明：`此功能只顯示上架商品，若下架商品已恢復正常供貨，請通知博客來上架後，再到此功能維護可供貨量。`

## 執行流程

### 步驟 0：向使用者確認當日庫存表與登入狀態

1. **先詢問使用者提供目前（例如當日）的庫存 `.xlsx` 檔案路徑**（若已放進 `workspace/` 或 `workspace/inbox/`，先確認檔名與凱耀倉日期）。
2. **不要修改或覆蓋原始庫存檔。**
3. 確認博客來供應鏈系統已在 Paseo 瀏覽器中完成登入（帳號 + 密碼 + 圖形驗證碼 + 二階段動態密碼）；若停在登入頁，請使用者手動完成後再繼續。

### 步驟 1：擷取博客來「百貨轉單可供貨量異動」資料

1. 前往 `https://ec-supplier.books.com.tw/shipper/available_stock/`。
2. 選擇供應商（例如 `莎莎貝拉`，代碼 `5452459401`），點擊 **「查詢」** 確認總筆數。
3. **重要平台特性**：`POST /shipper/available_stock/getResult/` 在空條件下**即使改 `start`/`limit` 仍只會回傳前 100 筆**（`query_guid` 批次快取限制）。要拿到完整覆蓋率，請以公司庫存表的所有 `品號` **逐一用 `query_single_serial_no` 查詢**（`Promise.all` 每 15 筆一組速度很快，約數秒即可掃完數百筆品號），並合併預設第 1 頁以捕捉未填 `廠商貨號` 的商品。
   - 依 `item`（店內碼）去重後儲存至 `workspace/tmp/books_inventory_merged.json`。
   - JSON 列格式：`[cat_name, item, title, barcode, serial_no, available_stock, alert_quantity]`。
4. 若實際查得筆數小於頁面顯示的「總計 X 筆」，務必誠實說明差額（通常是不在公司庫存表或未填廠商貨號的品項）。

### 步驟 2：執行比對與產檔腳本

統一使用 `uv run --with openpyxl` 執行內建腳本：

```bash
uv run --with openpyxl .agents/skills/books-stock-sync/scripts/plan_books_stock_sync.py \
  --inventory "workspace/每日庫存表_含凱耀倉.xlsx" \
  --books-json "workspace/tmp/books_inventory_merged.json" \
  --platform-total 294 \
  --out-dir "workspace/outputs/YYYY-MM-DD_博客來庫存異動"
```

腳本會在 `--out-dir` 產出：
- `博客來庫存異動核對明細_YYYY-MM-DD.xlsx`：包含 `總覽統計`、`需異動清單`（含 `填寫「減少多少數量」` 正數欄）、`未匹配有庫存`、`全部比對明細`。
- `books_sync_plan_YYYY-MM-DD.json`：供使用者確認後逐筆執行的任務清單。

### 步驟 3：核對與提醒項目

回覆使用者時清楚列出：
1. 平台總筆數、依公司品號實際查得筆數、業種分佈（`3C`、`鞋包配件` 等）。
2. 建議下調筆數與減少總數量（依 `< 3`、`3～5`、`> 5` 分類）。
3. `未匹配有庫存`（例如 `廠商貨號` 空白的商品）。
4. 驗證狀態（若本機未安裝 LibreOffice，說明動態公式將於 Excel 開啟後重新計算）。

### 步驟 4：使用者確認後執行博客來後台調整

博客來 `/shipper/available_stock/` 頁可直接用 ExtJS `detail_panel` 進行逐筆調整：

1. 先用 `query_single_item` 載入單一店內碼，確認 live `available_stock`。
2. 計算 `reduce = current - target`（若 `reduce <= 0` 則跳過）。
3. 將 `rec.set('reduce_marketable_quantity', String(reduce))`（填**正數**代表減少多少）。
4. 觸發 `save_result` 按鈕（啟用並呼叫 `handler`），等待出現 `異動成功。` 提示視窗並關閉。
5. **每筆儲存後立即重新查詢該 `item` 驗證伺服器端 `available_stock === target`**。
6. 建議先示範 1 筆並驗證無誤後，再分批（每批約 6–7 筆）完成剩餘項目，避免單次 `browser_evaluate` 逾時（15 秒）。

## 任務結束後

- 清理 `workspace/tmp/` 中不再需要的暫存檔。
- 絕不對 `workspace/` 內任何檔案執行 `git add -f`。
