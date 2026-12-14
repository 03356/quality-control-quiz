# 公共工程品質管理（土建）題庫練習網頁

## 立即使用
直接開啟 `index.html` 即可離線練習。支援單元篩選、隨機抽題、搜尋、交卷評分、錯題練習，手機亦可使用。

## 設定固定網址與每天自動更新
1. 登入 GitHub，建立 **Public** repository，例如 `civil-quality-quiz`。
2. 將本資料夾內的 **所有檔案與 `.github/workflows/update.yml`** 上傳到 repository 根目錄。
3. 在 GitHub repository → **Settings → Pages → Build and deployment**，選擇 **Deploy from a branch**，Branch 選 `main`、Folder 選 `/(root)`，儲存。
4. 網址一般會是 `https://你的帳號.github.io/civil-quality-quiz/`。
5. **已內建你提供的官方 Excel API 下載網址**，不必再設定來源網址。若將來官方改用新版課程網址，可在 repository → **Settings → Secrets and variables → Actions → Variables** 新增 `QUESTION_SOURCE_URL` 以覆蓋預設值。
6. 在 **Actions → 每日更新土建品管題庫 → Run workflow** 手動執行一次測試。之後排程預設為臺灣時間每天 08:15 檢查，若題目有變動會自動更新 `index.html`，網站會隨 GitHub Pages 重新部署。

### 注意
- 已設定你提供的 115 年 1 月起適用之官方下載 API；網站上線後，排程會檢查**這個網址所提供的內容**。若官方另行發布 116 年等新版下載網址，本程式不會自行發現新的 `qtClassName`，須更新網址。
- 此環境未能成功取得官方 API 的實際 Excel 回應，因此**遠端下載尚未通過端對端驗證**；可在 GitHub Actions 手動執行以確認。
- 來源網站若要求登入、驗證碼、使用 JavaScript 動態下載，或修改下載結構，程式可能需要依該網站客製調整。
- 若公告頁有多個 Excel，程式依連結文字的「土建、品管、品質管理、題庫、測驗」挑選；請優先使用直接下載網址避免抓錯。
- GitHub Actions 排程可能延遲；GitHub Pages 發布也需要一些時間，並非秒級同步。
- 來源檔必須是 `.xlsx` 或 `.xlsm`，且工作表包含「序號、課程名稱、題目、答案」四欄。
- 若要手動更新，執行 `python update_questions.py --file 新題庫.xlsx`，再上傳新的 `index.html`。
- 錯題紀錄儲存於瀏覽器 localStorage，題庫版本更換後不會混用舊版本錯題。

## 本次題庫
使用使用者提供的《品管(土建)班測驗題庫_公共工程品質管理訓練班(土建)【115年1月起適用】 (2).xlsx》建立。
