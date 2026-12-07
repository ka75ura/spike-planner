# SPIKE 任務規劃台

六年級 SPIKE 生活任務課程的課堂工具：學生分組規劃任務，老師即時審核回饋。

- **網頁**：本 repo 的 `index.html`，由 GitHub Pages 發布。
- **資料**：學生送出的規劃、老師的回饋都存在老師的 Google 試算表，透過 Google Apps Script 讀寫。網頁裡的 `API_URL` 就是 Apps Script 網頁應用程式的網址。這個 repo 不存任何學生資料。

## 檔案

| 檔案 | 用途 |
|---|---|
| `index.html` | 學生端與教師端網頁（GitHub Pages 發布這個檔案） |
| `apps-script/Code.gs` | 後端程式，貼到 Apps Script 專案使用 |

## 更新方式

- **只改網頁**（畫面、單元內容、課程瀏覽器）：更新 `index.html` 並推上 GitHub，約一分鐘後生效。
- **改到後端**（`apps-script/Code.gs`）：把內容貼到 Apps Script 的 `程式碼.gs`，再用「部署 → 管理部署 → 編輯 → 版本：新版本」部署，網址不變。
- 教師密碼存在 Apps Script 的「專案設定 → 指令碼屬性 → TEACHER_PIN」，不要寫進這個 repo。

## 舊網址

原本的 Apps Script 網址（結尾 `/exec`）仍然可以直接開啟，畫面相同。
