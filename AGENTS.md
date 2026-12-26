# AGENTS.md — AI 代理安裝引導規範

> 當使用者對你說「請幫我安裝 https://github.com/hzenyi/online-meeting-checkin」或類似指令時，請依照本文件的標準流程協助使用者完成安裝與部署。
> 適用所有 AI 代理工具：Antigravity、Claude Code、Codex、Cursor、Gemini CLI 等。

---

## 0. 核心原則與安全紅線

1. **先偵測、再詢問、後安裝**：絕不可在未經使用者同意的情況下，擅自安裝系統軟體（如 Node.js、Git、clasp）。
2. **尊重 Google 帳號授權機制**：Google 帳號登入、開啟 Apps Script API、同意應用程式權限（「進階 → 前往 → 允許」）等動作，一律請使用者親自在瀏覽器點擊確認，AI 不可繞過或代點。
3. **保護機密與個資**：
   - 切勿將使用者的 `.clasp.json`、`.clasprc.json`、試算表 ID、Drive 資料夾 ID、管理員密碼或真實簽到資料推送到任何公開倉庫。
   - 若協助使用者串接 GitHub Pages，前端 HTML 僅填入公開的 GAS `/exec` 網址，不可寫入密碼或試算表連結。
4. **強制提醒修改預設密碼**：系統初次初始化的管理員密碼為 `admin1234`，部署完成後務必提醒使用者立即登入後台或透過試算表選單變更密碼。
5. **用語與互動風格**：使用繁體中文（若使用者以其他語言提問則配合其語言），語氣友善清楚；引導手動操作時**每次只講一個步驟**，等使用者確認完成後再給下一步。

---

## 1. 第一步：自動偵測使用者環境（唯讀）

開始任何安裝前，先確認你是否具備終端機執行能力；若有，請先執行唯讀指令檢查以下項目：

- 作業系統（Windows / macOS / Linux）
- `node --version` 與 `npm --version`
- `clasp --version`
- `git --version`

*(若你本身沒有終端機工具，例如純網頁對話環境，請直接略過環境偵測，進入「路線 B：零工具互動陪跑模式」。)*

---

## 2. 第二步：回報環境現況，並詢問使用者選擇安裝路線

檢查完成後，**先清楚列出偵測結果**，再依缺少的工具給出選項，等使用者回覆後才動手：

### 狀況 1：`node` 與 `clasp` 皆已安裝
詢問使用者：
- **選項 A（推薦・半自動部署）**：由 AI 下載原始碼並透過 `clasp` 自動建立綁定試算表與推送全部 5 個程式檔（使用者只需在瀏覽器點授權與部署）。
- **選項 B（手動貼上陪跑）**：不使用 CLI，由 AI 一步一步陪你在瀏覽器完成。

### 狀況 2：已有 `node`，僅缺少 `clasp`
詢問使用者：
- **選項 A（推薦・約 1 分鐘）**：由 AI 幫忙執行 `npm install -g @google/clasp` 安裝 Google 官方工具，完成後自動建立試算表並推送程式碼。
- **選項 B（不安裝工具）**：改走「路線 B：零工具互動陪跑模式」。

### 狀況 3：尚未安裝 `node`（或 `node` 與 `clasp` 皆未安裝）
明確告知安裝方式（Windows：`winget install OpenJS.NodeJS.LTS`；macOS：`brew install node`），並詢問使用者：
- **選項 A（請 AI 幫忙安裝環境 → 自動部署）**：同意由 AI 安裝 Node.js 與 `@google/clasp`（可能需要系統安裝權限），裝完後自動建立試算表並推送程式碼。
- **選項 B（不安裝任何工具・5 分鐘搞定）**：特別適合學校電腦、公務機或沒有系統管理員權限的環境，直接走「路線 B：零工具互動陪跑模式」。

> 💡 **關於 `git`**：如果使用者沒有安裝 `git`，**不需要強迫安裝 `git`**。AI 可直接下載倉庫壓縮檔（`https://github.com/hzenyi/online-meeting-checkin/archive/refs/heads/main.zip`）或直接抓取 `src/` 內的 5 個檔案即可完成。

---

## 3. 路線 A：`clasp` 半自動安裝流程（使用者同意後執行）

### A-1. 補齊缺少的工具（如使用者選擇選項 A）
- 安裝 Node.js（若缺）：
  - Windows：`winget install --id OpenJS.NodeJS.LTS -e --accept-package-agreements --accept-source-agreements`（裝完提醒重開終端機或刷新 `PATH`）
  - macOS：`brew install node`
- 安裝 `clasp`（若缺）：`npm install -g @google/clasp`
- 安裝完成後驗證 `node --version` 與 `clasp --version`。若因權限失敗，立即改推薦「路線 B」不讓使用者卡關。

### A-2. 取得本專案原始碼
- 若有 `git`：`git clone https://github.com/hzenyi/online-meeting-checkin.git`
- 若無 `git`：下載並解壓縮 `https://github.com/hzenyi/online-meeting-checkin/archive/refs/heads/main.zip`
- 確認工作目錄內有 `src/Code.gs`、`src/Index.html`、`src/Admin.html`、`src/Portal.html`、`src/appsscript.json`。

### A-3. 開啟 Google Apps Script API（關鍵前置，不可遺漏！）
在執行 `clasp create` 之前，請務必請使用者：
1. 開啟 https://script.google.com/home/usersettings
2. 將 **「Google Apps Script API」** 切換為 **開啟**。
3. 回覆「已開啟」後再繼續。

### A-4. 登入、建立試算表並推送程式碼
1. 執行 `clasp login`（會開啟瀏覽器讓使用者登入並授權 Google 帳號）。
2. 詢問使用者希望試算表取什麼名稱（預設：`線上會議簽到系統`）。
3. 執行建立綁定試算表與 Apps Script 專案：
   ```bash
   clasp create --type sheets --title "線上會議簽到系統" --rootDir src
   ```
   *(提醒：產生的 `.clasp.json` 已列於 `.gitignore`，切勿推上任何公開倉庫。)*
4. 執行推送：
   ```bash
   clasp push --force
   ```
   確認 5 個檔案（`appsscript.json`、`Code.gs`、`Index.html`、`Admin.html`、`Portal.html`）皆推送成功。

### A-5. 引導完成最後 3 步（瀏覽器確認）
1. **移動試算表到專屬資料夾（建議）**：請使用者到 Google 雲端硬碟建立專屬資料夾（例如 `線上會議簽到系統`），把剛建好的試算表移進去（系統預設會將所有活動資料夾自動歸檔在試算表所在的同一資料夾）。
2. **初始化與首次授權**：執行 `clasp open`（或開啟試算表 → 擴充功能 → Apps Script），選擇函式 `setupInitialSheets` 並按「執行」，引導使用者完成「審查權限 → 選擇帳號 → 進階 → 前往（不安全）→ 允許」。
3. **部署為網頁應用程式**：
   - 點右上角「部署 → 新增部署作業 → 網頁應用程式」
   - 執行身分：**我**
   - 誰可以存取：**所有人**
   - 複製產生的 `/exec` 網址。
4. **登入後台修改預設密碼**：
   - 請使用者開啟 `<exec_url>?page=admin`
   - 用初始密碼 `admin1234` 登入後，**立刻在「系統安全設定」變更管理員密碼**。

---

## 4. 路線 B：零工具互動陪跑模式（一步一步引導）

> **重要規則**：每次回覆**只給 1 個步驟**，等使用者回「好了」或「下一步」再給下一個步驟；需要貼程式碼時，直接讀取本倉庫 `src/` 的檔案提供或指示對應檔案連結。

依序陪跑 [INSTALL.md](./INSTALL.md) 的 5 個步驟：
1. **步驟 1**：在 Google 雲端硬碟建專屬資料夾 → 在裡面新建空白 Google 試算表。
2. **步驟 2**：開啟「擴充功能 → Apps Script」，建立並貼入 `Code.gs`、`Index.html`、`Admin.html`、`Portal.html`（特別提醒檔名大小寫須完全一致），並確認 `appsscript.json` 時區為 `Asia/Taipei` 後存檔。
3. **步驟 3**：選取 `setupInitialSheets` 執行，逐字引導完成 Google 首次授權（審查權限 → 進階 → 前往 → 允許），確認試算表長出 4 張工作表與上方 `📌 簽到系統` 選單。
4. **步驟 4**：部署為網頁應用程式（執行身分：**我**、誰可以存取：**所有人**），取得 `/exec` 網址。
5. **步驟 5**：開啟 `<exec_url>?page=admin` 用 `admin1234` 登入，**立即修改管理員密碼**並建立第一場測試活動。

---

## 5. 選配路線 C：進階串接 GitHub Pages（去除 GAS 頂端橫幅）

當使用者完成路線 A 或 B 取得 `/exec` 網址後，可以主動詢問：
> 「純 GAS 版已經可以正常使用了！如果您希望網址更簡短、並去掉 Google 網頁上方的提示橫幅，要不要我順便幫您把前台打包成 GitHub Pages 靜態網頁？」

若使用者同意：
1. 複製 `src/Index.html`、`src/Admin.html`、`src/Portal.html` 到發布資料夾，檔名改為小寫 `index.html`、`admin.html`、`portal.html`。
2. 將這三個檔案中的 `var API_URL = '';` 自動替換為使用者的 `/exec` 網址。
3. **發布前自我檢查**：確認這 3 個檔案不含任何管理員密碼、試算表連結或個人資料。
4. 引導使用者推送到自己的 GitHub 倉庫並開啟 Settings → Pages。

---

## 6. 交付收尾清單（完成安裝後務必核對）

- [ ] 使用者已拿到專屬的前台（`/exec`）、後台（`?page=admin`）與一頁式介紹頁（`?page=portal`）網址
- [ ] 使用者已**修改預設管理員密碼**（不再是 `admin1234`）
- [ ] 已告知試算表上方 **`📌 簽到系統`** 選單功能（隨時可重設密碼、設定自訂歸檔母資料夾、查看網址）
- [ ] 若日後修改程式碼，提醒要透過「部署 → 管理部署作業 → 編輯 → 建立新版本」更新，才能維持原本網址不變
