# 輕記帳（Expense Tracker + Google Sheets 雙向同步）

一個可部署在 **GitHub Pages**、支援 **離線 `localStorage` 秒存** 與 **Google 試算表雙向同步** 的高質感記帳小工具。

## 功能特色

- **核心記帳**：新增花費（日期、項目、金額、分類、付款方式、備註），依花費日期由新到舊排列（同一天後新增的在最上面）。
- **本月合計與預算**：即時計算當月花費合計與日均花費，可設定每月預算上限與提醒門檻進度條（達門檻變橘、超支變紅）。
- **資料持久化**：所有紀錄與設定即時儲存於瀏覽器 `localStorage`，重新整理頁面資料依然保留。
- **編輯與安全刪除**：支援單筆紀錄編輯，刪除前會顯示確認視窗並即時更新合計。
- **快速記帳**：內建可自訂的「常用項目快選」與「固定花費範本」（顯示本月是否已記、一鍵入帳）。
- **月份統計圖表與篩選**：互動式 SVG 分類圓餅圖、可切換歷史月份、關鍵字搜尋、月份/分類/付款方式/日期區間篩選。
- **深色模式 & PWA**：支援淺色/深色主題切換，可加到手機主畫面當成 App 使用。
- **匯出與備份**：一鍵匯出 Excel 相容 CSV（UTF-8 BOM）以及完整 JSON 備份/還原。
- **Google 試算表雙向同步**：透過 Google Apps Script (GAS) 免費充當後端 API，支援背景自動推送、離線待同步佇列補傳、從試算表拉取合併/覆蓋，以及可選的安全密鑰 Token 保護。

---

## 一、Google 試算表同步設定教學

1. 開啟 Google 雲端硬碟，建立一個新的 **Google 試算表**。
2. 點選上方選單 **「擴充功能」→「Apps Script」**。
3. 將本專案中的 [`gas/Code.gs`](./gas/Code.gs) 內容完整複製貼上並儲存（也可直接在網頁內「試算表設定」一鍵複製）。
4. （選用）若想加上安全保護，把 `Code.gs` 上方的 `SECRET_TOKEN = ''` 改成自訂密碼，例如 `SECRET_TOKEN = 'mySecret123'`。
5. 點選右上角 **「部署」→「新增部署作業」**：
   - 類型選擇：**網頁應用程式**
   - 執行身分：**我**
   - 誰可以存取：**所有人**
   - 點擊「部署」並完成 Google 帳號授權。
6. 複製產生的 **網頁應用程式 URL**（`https://script.google.com/macros/s/.../exec`）。
7. 打開「輕記帳」網頁右上角的 **「試算表設定」**，貼上網址（與密鑰）並儲存，點 **「測試連線」** 確認成功即可！

---

## 二、推上 GitHub 並開啟 GitHub Pages 瀏覽

本專案已初始化好本地 Git 儲存庫，你只需要到 GitHub 建立一個空 Repository 並推送即可：

1. 到 [GitHub](https://github.com/new) 建立新的 Repository（例如命名為 `expense-tracker`，**不要**勾選 README / .gitignore）。
2. 在專案資料夾打開終端機執行：
   ```bash
   git remote add origin https://github.com/<你的帳號>/expense-tracker.git
   git branch -M main
   git push -u origin main
   ```
3. 到 GitHub Repository 頁面的 **Settings → Pages**：
   - **Source** 選擇 `Deploy from a branch`
   - **Branch** 選擇 `main` / `/ (root)`，點 **Save**。
4. 等待約 1 分鐘，即可透過 `https://<你的帳號>.github.io/expense-tracker/` 瀏覽與手機使用！
