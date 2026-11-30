# 專案協作與自動部署規範 (CYP135 推薦小幫手)

## 1. 語言與風格規範
- 一律使用**台灣的繁體中文（zh-TW）**回覆使用者、撰寫介面文案、註解與 Commit 訊息。
- 前端介面維持溫暖親切的「🌿 森林暖綠 × 亞麻米白」色調與鼓勵語氣，避免使用生硬冰冷的純黑區塊或系統藍。

## 2. 修改後自動上傳與部署生效規範
每當完成程式碼修改並測試／檢查無誤後，無須等待使用者額外提醒，請**自動完成前後端同步上線**：

1. **同步版本號**：若修改涉及前端或後端功能／樣式，同步遞增 `Code.gs` 與 `index.html` 的 `APP_VERSION`（方便從畫面底部核對前後端版本一致）。
2. **後端 Google Apps Script 自動部署**（若有修改 `Code.gs` 或 `appsscript.json`）：
   - 推送程式碼：`npx.cmd @google/clasp push`
   - 原地更新正式環境部署（保持 `GAS_URL` 與 LINE Webhook 網址不變）：
     `npx.cmd @google/clasp deploy -i AKfycbyxa8Zbw9EkZRfp-XWcdWRp_xMoBUeSVSIvHBKdW6WMSjd2C40faKjv_iiB58OBumtB -d "<版本號與更新摘要>"`
3. **前端 GitHub Pages 自動推送生效**：
   - 執行 `git add`、`git commit` 並 `git push origin main`，讓線上 LIFF 網頁自動更新生效。

## 3. 效能與安全開發守則
- Google Sheet 讀取請優先使用 `readSheet(sheet, cols, skipHeader)` 指定欄數，避免 `getDataRange()` 讀取到殘留空白欄拖慢執行佇列。
- 寫入與審核相關 API 須維持後端權限驗證（`getPresidentInfo` / `checkSubmitPermission`）與 `LockService` 防撞單保護。
