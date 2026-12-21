# StockPro 雲端全自動排程部署指南（關機也能 24/7 執行）

本指南帶你將 `D:\stock pro` 的全部 **6 個自動排程** 搬上 **GitHub Actions + Gemini API + GitHub Pages**，從此電腦關機也能全自動更新籌碼、寄送晨報／週末摘要，並用手機隨時開啟線上儀表板。

---

## 已為你建好的雲端檔案

| 檔案 | 功能 |
| :--- | :--- |
| `.github/workflows/01-daily-morning-brief.yml` | 每日 08:00（台灣時間）AI 晨報＋寄 Gmail |
| `.github/workflows/02-daily-sectors-ccl.yml` | 週一～五 16:30 強勢族群與 CCL 儀表板更新（含失敗自動重試 3 次） |
| `.github/workflows/03-daily-institutional.yml` | 週一～五 17:00 外資與投信買賣超及連三日排行更新 |
| `.github/workflows/04-daily-warrants.yml` | 週一～五 18:30 權證買賣前 10 名與券商分點更新 |
| `.github/workflows/05-weekly-whales.yml` | 每週六 10:00 集保大戶增減前 10 名更新（含逾時自動重試 3 次） |
| `.github/workflows/06-weekly-weekend-digest.yml` | 每週日 20:00 週末股市財經重點摘要＋寄 Gmail |
| `scripts/cloud_ai_brief.py` | 零依賴 Python 腳本：呼叫 Gemini API（含 Google Search 聯網搜尋）產生報表並透過 Gmail 寄出 |
| `scripts/sync_gdrive.py` | （選配）同步回 Google Drive 的小工具 |
| `index.html` + `.nojekyll` | GitHub Pages 入口，自動導向 `dashboard/index.html` |

---

## 步驟一：申請 3 個免費帳號／金鑰（約 10 分鐘）

### 1. 註冊 GitHub 帳號（免費）
1. 開啟 https://github.com/signup ，用你的 `lokagh1688@gmail.com` 完成免費註冊與信箱驗證。
2. 登入後，點右上角 **`+`** → **`New repository`**。
3. Repository name 填：`stock-pro`
4. 選擇權限（重要差異）：
   - **Public（推薦，可享免費 GitHub Pages 手機儀表板＋無限免費 Actions 額度）**：你的程式碼與台股公開數據不含任何密碼（所有金鑰都會加密存在 GitHub Secrets，外人完全看不到）。
   - **Private（完全私密）**：GitHub Actions 每月免費 2,000 分鐘（你的 6 個排程全月只用約 230 分鐘，完全免費），但免費帳號的 Private Repo 不支援 GitHub Pages（需改用本機或 Cloudflare Pages 看儀表板）。
5. 勾選不要加 README，按 **`Create repository`**。

### 2. 申請 Gemini API Key（免費額度，供 08:00 晨報與週日 20:00 週報）
1. 開啟 https://aistudio.google.com/apikey ，使用你的 Google 帳號（`lokagh1688@gmail.com`）登入。
2. 點 **`Create API key`** → 複製產生的金鑰（開頭為 `AIza...`），先貼在記事本暫存。

### 3. 建立 Gmail 應用程式密碼（供雲端自動寄信給你）
1. 開啟 https://myaccount.google.com/security ，確認「**兩步驟驗證（2-Step Verification）**」已開啟（若尚未開啟請先依畫面綁定手機開啟）。
2. 開啟 https://myaccount.google.com/apppasswords （應用程式密碼設定頁）。
3. 應用程式名稱輸入 `StockPro Cloud`，點「**建立**」。
4. 畫面會顯示一組 **16 位英文字母密碼**（例如 `abcd efgh ijkl mnop`），複製下來暫存。

---

## 步驟二：在 GitHub 設定加密金鑰（Secrets）

進入你剛建好的 `stock-pro` 儲存庫頁面：
1. 點上方分頁 **`Settings`** → 左側 **`Secrets and variables`** → **`Actions`**。
2. 點 **`New repository secret`**，依序新增以下 **3 筆必填金鑰**：

| Secret Name（名稱必須完全一致） | Value（填入值） |
| :--- | :--- |
| `GEMINI_API_KEY` | 步驟一取得的 Gemini API Key（`AIza...`） |
| `GMAIL_USER` | `lokagh1688@gmail.com` |
| `GMAIL_APP_PASSWORD` | 步驟一取得的 16 位 Gmail 應用程式密碼（空白可留可去，腳本會自動清除空白） |

> 選填：`GMAIL_TO`（若想寄到不同信箱才需要填，不填預設寄給 `GMAIL_USER`）、`FINMIND_TOKEN`（若未來追蹤標的超過 30 檔才需要填）。

---

## 步驟三：上傳 `D:\stock pro` 專案到 GitHub

**方式 A（最簡單，免裝 Git）**：
- 若想由 Antigravity 直接幫你一鍵推送，安裝 Git（`winget install Git.Git`）後告訴我你的 GitHub 儲存庫網址，我就能直接幫你初始化並推上去。
- 或到 GitHub Repo 頁面點 **`uploading an existing file`**（注意網頁上傳較難一次帶入隱藏的 `.github` 資料夾，建議用 Git 推送最乾淨）。

**方式 B（用終端機一鍵推送）**：
安裝 Git 後，在 `D:\stock pro` 執行：
```powershell
git init -b main
git add .
git commit -m "feat: initial StockPro cloud automation"
git remote add origin https://github.com/<你的GitHub帳號>/stock-pro.git
git push -u origin main
```

---

## 步驟四：啟用手機版線上儀表板（GitHub Pages）

（若 Repo 設為 **Public**）
1. 進入 Repo 的 **`Settings`** → 左側 **`Pages`**。
2. **Build and deployment → Source** 選 **`Deploy from a branch`**。
3. Branch 選 **`main`**、資料夾選 **`/ (root)`**，按 **`Save`**。
4. 等約 1–2 分鐘後，打開 `https://<你的GitHub帳號>.github.io/stock-pro/` 就能在手機或任何瀏覽器查看即時更新的 StockPro 儀表板！

---

## 步驟五：立即手動測試雲端排程

1. 進入 Repo 上方分頁 **`Actions`**（若看到綠色按鈕提示啟用 Workflows，點一下啟用）。
2. 點左側任一個工作流程（例如 `01 - 每日台股產業與 X 評論晨報` 或 `03 - 每日外資與投信買賣超`）。
3. 點右側 **`Run workflow`** → **`Run workflow`**，即可馬上在雲端試跑！
4. 確認 6 個工作流程在雲端都亮綠燈、且 Gmail 順利收到信後，回來告訴我，我再幫你停用本機重複的 Windows 與 Antigravity 排程，避免重複執行。
