# 南崗國中 考科補考平臺（Google Apps Script）

專為國中考科補考設計的線上補考平臺，建置於 Google Apps Script + Google Sheets + Google Drive，免自建伺服器即可上線使用。

## 功能特色

- **學生補考端（平板友善）**
  - 須輸入「班級座號、姓名、個人驗證碼」核對補考名單，僅顯示該生須補考領域。
  - 伺服器時間排程閘門（早修定時自動開放／關閉），內建倒數計時與自動交卷。
  - 左側嵌入原卷 PDF（含考生姓名與座號動態浮水印），右側為大按鈕畫卡區，點擊答案不重載 PDF，並支援 `localStorage` 草稿自動暫存。
  - 批改完成後，學生再次登入即可檢視補考成績與是否及格（含非選待人工批改狀態提示）。
- **教師端（試卷上傳 ＋ 紙本非選登分）**
  - 支援三種試卷模式：**純選擇題（自動批改）**、**純非選擇題（平臺顯示題目、紙本作答、老師手動登分）**、**混合題型（選擇自動批改 ＋ 非選補登分）**。
  - 自動跳格填答標準答案、支援批次貼上與送分題（`*`）、每題均分或自訂配分。
  - 內建「✍️ 紙本非選登分」介面，老師批改完實體答案卷後可直接線上登分，系統自動重算領域總分。
- **教務管理後臺**
  - 白名單 Email ＋ 管理員密碼登入（首次使用預設密碼登入強制要求更改，採加鹽 SHA-256 雜湊儲存）。
  - 支援直接上傳 **Excel (`.xlsx`/`.xls`) 或 CSV（自動辨識 UTF-8／Big5）** 補考名單（提供範本下載、覆蓋／合併模式）。
  - 早修排程管理、一鍵批次重算成績、全校補考成績總覽篩選與 **一鍵匯出 Excel / CSV**。

## 快速部署步驟

1. **準備 Google 資源**
   - 建立一個 Google 試算表作為資料庫，記下網址中的 `SPREADSHEET_ID`。
   - 建立一個 Google Drive 資料夾存放補考 PDF 試卷，記下網址中的 `DRIVE_FOLDER_ID`。

2. **建立 Google Apps Script 專案**
   - 複製 `.clasp.json.example` 為 `.clasp.json` 並填入您的 `scriptId`（或直接於 Apps Script 網頁編輯器貼上 `程式碼.js`、`Index.html`、`appsscript.json`）。
   - 使用 `clasp push` 推送程式碼。

3. **設定「指令碼屬性 (Script Properties)」**
   - 開啟 Apps Script 編輯器 → 左側 **專案設定（齒輪圖示）** → **指令碼屬性**，新增以下屬性：

   | 屬性名稱 | 說明 | 範例 |
   | --- | --- | --- |
   | `NGJH_SPREADSHEET_ID` | 成績與名單試算表 ID | `1abc...xyz` |
   | `NGJH_DRIVE_FOLDER_ID` | PDF 試卷存放資料夾 ID | `1def...uvw` |
   | `NGJH_ADMIN_WHITELIST` | 管理員白名單 Email（逗號分隔） | `admin1@school.edu.tw,admin2@school.edu.tw` |
   | `NGJH_ALLOWED_DOMAIN` | 允許的校內教師信箱網域 | `@ngjh.ntct.edu.tw` |
   | `NGJH_DEFAULT_ADMIN_PASSWORD` | 首次登入後臺之預設密碼（登入後強制更改） | `123456` |
   | `NGJH_TEACHER_PASSCODE` | 教師匿名上傳／登分通行碼（亦可於後臺修改） | `teacher2026` |

4. **初始化工作表並部署 Web App**
   - 於 Apps Script 編輯器手動執行一次 `initSystemSheets()` 建立 4 個工作表。
   - 點選 **部署 → 新增部署作業 → 網頁應用程式**：
     - 執行身分：**我（部署者）**
     - 誰可以存取：**所有人**
   - 部署完成後，請立即以白名單帳號登入「🔒 教務管理後臺」並變更預設密碼。
