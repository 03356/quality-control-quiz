# 公共工程品質管理（土建）題庫練習網頁

## 網站功能
直接開啟 `index.html` 即可練習。題庫已嵌入網頁，支援章節篩選、隨機抽題、搜尋、交卷評分及錯題練習。

## GitHub 每日自動更新
1. 將本資料夾內所有檔案（包含隱藏資料夾 `.github/workflows`）上傳到 GitHub repository 根目錄。
2. 在 GitHub 專案的 **Actions** 頁面，選擇「每日更新土建品管題庫」。
3. 點選 **Run workflow** 手動測試。
4. 成功後，若題庫內容有變動，Actions 會自動 commit 更新 `index.html`。
5. 若 Netlify 已連結同一個 GitHub repository，且部署分支為 `main`，commit 後會觸發 Netlify 重新部署。若使用 GitHub Pages，請確認 Pages 的來源分支及資料夾設定。

預設官方來源為公共工程委員會 115 年 1 月起適用之土建班 XLSX API。每天 UTC 00:15（臺灣時間 08:15）執行。若官方更換下載網址，可在 **Settings → Secrets and variables → Actions → Variables** 新增 `QUESTION_SOURCE_URL` 覆蓋預設網址。

## 錯誤保護
- 若下載回傳非 Excel、Excel 欄位改版或解析題數異常，流程會停止並保留原本 `index.html`，不會用空題庫覆蓋網站。
- 若官方題庫沒有變動，不會產生多餘 commit。
- Actions 成功只代表下載與更新步驟完成；Netlify / GitHub Pages 的公開部署仍須確認其部署紀錄。

## 手動更新
`python update_questions.py --file 新題庫.xlsx`

或設定 `QUESTION_SOURCE_URL` 後執行 `python update_questions.py`。
