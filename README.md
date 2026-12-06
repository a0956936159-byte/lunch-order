# 辦公室每日午餐訂飯系統

單一 HTML 檔的午餐訂便當系統：值日生設定店家與菜單（可貼文字或拍照辨識）、同事點餐、轉帳收款視窗、自動彙整叫餐清單與催款名單。

- `index.html`：整個前端（HTML + Tailwind CDN + JavaScript）
- `Code.gs`：Google Apps Script 後端（選用），部署步驟見檔案開頭註解

`index.html` 頂部的 `GAS_API_URL` 留空時使用瀏覽器 localStorage（單機展示）；填入 Apps Script 網址後改為與 Google 試算表同步，多人共用同一份訂單。
