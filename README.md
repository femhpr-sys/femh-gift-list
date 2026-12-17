# 亞東醫院 禮品清單

院內禮品清單網站（只供瀏覽，不接受申請）。前台依分類陳列商品與剩餘數量；後台可上下架商品、登記領用與請購、匯出 Excel。

網頁放在 GitHub Pages（`index.html` 前台、`admin.html` 後台）；資料存在 Google 試算表、商品照片存在 Google 雲端硬碟，由 Google Apps Script 當資料窗口，網頁用網路請求和它溝通。

## 內容

| 路徑 | 說明 |
|---|---|
| `apps-script/Code.gs` | 後端（資料存取、登入驗證、庫存計算） |
| `apps-script/Index.html` | 前台 |
| `apps-script/Admin.html` | 後台（商品管理、領用狀況、頁面設定、操作紀錄；資材人員另有只能填攤提成本的畫面） |
| `index.html`、`admin.html` | 放在 GitHub Pages 的前台與後台（由 `tools/build_pages.py` 從 `apps-script/` 的同名檔產生，填入 Apps Script 網址） |
| `tools/` | 本機工具（匯入資料、預覽用腳本） |
| `部署步驟.md` | 部署與使用說明 |

## 部署

1. 把 `apps-script/` 的三個檔案貼進同一個 Apps Script 專案，部署為網頁應用程式（詳見 [部署步驟.md](部署步驟.md)）。
2. 執行 `python tools/build_pages.py` 產生 `上傳包/index.html`、`上傳包/admin.html`（需要 `tools/webapp-url.txt`，內容是 Apps Script 網址，不放進版本控制）。
3. 把這兩個檔案放到倉庫根目錄，Settings → Pages 選 `main` 分支的根目錄。

密碼不放在程式碼裡，都設定在 Apps Script 的「指令碼屬性」：

- `ADMIN_PASSWORD`：後台管理員密碼
- `COST_PASSWORD`：資材人員密碼（選填）
- `EDIT_TOKEN`：`setup` 自動產生，供本機工具寫入使用

## 本機預覽

`tools/build_preview.py` 會用假資料產生預覽頁到 `tools/preview/`，可用任何靜態伺服器開啟，不需要連上 Google。

> 本倉庫不含實際的商品資料與照片、領用紀錄、網站網址與任何密碼。
