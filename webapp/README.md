# Rhema Teams 控制台

這是一個使用 React、TypeScript 與 Vite 建置的 Teams 個人應用程式頁面，提供以下功能：

- 自動偵測使用者的執行環境（瀏覽器直連、Teams 瀏覽器版、Teams 桌面版）
- 使用 Microsoft Entra ID (Azure AD) 登入，並於登入後顯示 Graph API 基本資訊
- 在 Teams 桌面版自動觸發登入流程；在其他環境提供登入按鈕，並採用重新導向而非另開視窗
- 為 Teams App 產生 manifest 與 icon，可直接上傳至 Microsoft Teams 管理中心

## 目錄結構

- `webapp/`：前端程式碼與建置腳本
- `teams-package/`：Teams manifest 與 icon，並已打包成 `teams-app.zip`

## 開發環境設定

1. 建立 `webapp/.env.local` 檔案並填入：

   ```
   VITE_AAD_CLIENT_ID=f2ae1812-de3c-47e0-8663-a8374a559401
   VITE_AAD_TENANT_ID=rhema.com.tw
   VITE_AAD_REDIRECT_URI=https://{your-domain}/
   ```

   - 開發測試可先填入 `http://localhost:5173`
   - 若在 Azure 入口網站有自訂「應用程式識別碼 URI」，請同步更新 Teams manifest 中的 `webApplicationInfo.resource`

2. 安裝套件與啟動開發伺服器：

   ```bash
   npm install
   npm run dev -- --host
   ```

3. 於 Azure 入口網站完成下列設定（使用 `f2ae1812-de3c-47e0-8663-a8374a559401` 應用）：

   - **Authentication → Platform configurations**
     - 新增 `Single-page application (SPA)` 平台
     - 在 Redirect URIs 中新增
       - `http://localhost:5173`
       - 完整的雲端部署網址（例如 `https://your-domain.vercel.app`）
     - 啟用 `Allow public client flows (mobile & desktop)`
   - **Expose an API**
     - 若尚未設定 `Application ID URI`，新增為：`api://f2ae1812-de3c-47e0-8663-a8374a559401`
   - **API permissions**
     - 確認已包含 `User.Read`, `User.ReadBasic.All`, `email`, `GroupMember.Read.All`, `profile`

4. Vercel 部署時，設定以下環境變數：

   | Key | Value |
   | --- | --- |
   | `VITE_AAD_CLIENT_ID` | `f2ae1812-de3c-47e0-8663-a8374a559401` |
   | `VITE_AAD_TENANT_ID` | `rhema.com.tw` 或 Tenant ID |
   | `VITE_AAD_REDIRECT_URI` | `https://{vercel-domain}/` |

## 準備 Teams 套件

1. 建置專案：

   ```bash
   npm run build
   ```

   建置輸出位於 `webapp/dist`，可作為靜態檔案部署至 Vercel。

2. 更新 `teams-package/manifest.json` 的下列欄位：
   - `contentUrl` / `websiteUrl`：指向實際部署網址
   - `validDomains`：加入實際網域與必要的子網域

3. 重新打包 Teams 應用（如需）：

   ```bash
   cd ../teams-package
   zip -r ../teams-app.zip manifest.json color.png outline.png
   ```

   產生的 `teams-app.zip` 可直接上傳至 Teams 管理中心或開發者入口。

## 登入流程摘要

- **瀏覽器直連**：使用者見到登入按鈕，點擊後以 redirect 進行 Microsoft 登入，登入完成後回到同一頁面。
- **Teams 瀏覽器版**：流程與瀏覽器相同，但為避免跳出新視窗，會以同分頁導向授權頁。
- **Teams 桌面版**：載入後自動觸發登入。若 Teams 阻擋導向，使用者需依提示調整權限或改用瀏覽器授權。

登入成功後，畫面會顯示 Microsoft Graph `/me` 端點回傳的基本資訊。

## 相關指引

- Azure：如需新增其他 Redirect URI 或平台，請至 Azure 入口網站 → Microsoft Entra ID → App registrations → 選取應用 → Authentication/Expose an API 操作。
- Vercel：登入後於專案的 Settings → Environment Variables 加入上述環境變數，再重新部署即可。
- 若需上傳至 GitHub，已初始化專案，可直接使用 Git 指令推送至 `https://github.com/RheC1e/teams` 儲存庫。
