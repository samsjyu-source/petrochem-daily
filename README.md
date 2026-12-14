# 石化行情日報（GitHub Pages）

本專案將 `line automatic.xlsx` 中的 `maintable` 工作表轉換為適合手機閱讀的靜態網頁 `index.html`，可部署至 GitHub Pages 並定期更新。

## 檔案說明

- `line automatic.xlsx`：來源 Excel 行情檔（讀取 `maintable` 工作表）。
- `build.py`：純 Python 3（無須額外安裝套件）網頁產生腳本，輸出 `index.html`。
- `update.bat`：Windows 雙擊執行的快速更新腳本。
- `index.html`：產生的手機友善行情網頁（含 Brent 原油走勢圖與群組導覽列）。
- `.github/workflows/deploy.yml`：GitHub Actions 自動建置並部署至 GitHub Pages 的設定檔。

## 日後定期更新步驟

### 方法 A：本機產生後上傳（最直覺）
1. 在 Excel 更新並**儲存** `line automatic.xlsx`（確保公式已完成計算並存檔）。
2. 雙擊執行 `update.bat`（或在終端機執行 `python build.py`），重新產生 `index.html`。
3. 將更新後的 `line automatic.xlsx` 與 `index.html` 推送或上傳至 GitHub `main` 分支即可。

### 方法 B：只上傳 Excel 由 GitHub Actions 自動更新
1. 在 GitHub 儲存庫的 **Settings → Pages → Build and deployment → Source** 選擇 **GitHub Actions**。
2. 日後只需將最新的 `line automatic.xlsx` 覆蓋上傳（或 push）至 `main` 分支，GitHub 會自動執行 `python build.py` 並重新部署網頁。

## 首次建立 GitHub Pages 步驟

1. 在 GitHub 建立一個新的 Repository（例如 `petrochem-daily`），權限設為 Public（或依帳號方案選擇）。
2. 將本資料夾所有檔案（含 `index.html`、`build.py`、`line automatic.xlsx`、`.github/workflows/deploy.yml`）上傳或 push 至 `main` 分支。
3. 前往 GitHub Repository 的 **Settings → Pages**：
   - 若使用自動建置：Source 選擇 **GitHub Actions**。
   - 若使用靜態檔案直接託管：Source 選擇 **Deploy from a branch**，Branch 選擇 `main` / `/ (root)`。
4. 等待約 1 分鐘後，即可透過 `https://<你的GitHub帳號>.github.io/<Repository名稱>/` 在手機瀏覽器開啟。
