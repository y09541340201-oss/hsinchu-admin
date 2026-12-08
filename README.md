# 新竹社會創新基地 行政文書系統 v0.2.0

進駐團隊名冊 + 行政文書製作（Word 匯出），純前端，可直接放 GitHub Pages。

## 檔案結構

| 檔案 | 用途 |
| --- | --- |
| `index.html` | 外殼，只負責載入樣式與 js，不含任何邏輯 |
| `css/style.css` | 介面樣式（含深色模式） |
| `js/docx.js` | 自寫的 .docx 產生器（ZIP + OOXML，不依賴任何外部套件） |
| `js/templates.js` | 六種文件的欄位定義與內容版型 |
| `js/firebase-config.js` | Firebase 設定（貼上 Console 的 Web 設定；留空則用本機儲存） |
| `js/store.js` | 資料層：Claude 雲端 → Firebase → 本機瀏覽器，依序自動選用 |
| `js/app.js` | 介面、路由、登入、預覽與下載 |
| `firestore.rules` | Firestore 安全規則（白名單帳號才讀得到資料） |

新增一種文件＝只動 `js/templates.js`，在 `TYPES` 陣列加一個物件（`fields` 欄位 + `blocks()` 版型），介面與 Word 匯出會自動支援。

## 功能

- 進駐團隊名冊：基本資料、進駐空間與期間、使用費、保證金狀態
- 總覽：進駐中團隊數、60 日內到期、已逾期、保證金待退還，並可直接從提醒列辦續約／退場／退保證金
- 文件製作（六種）：進駐合約書、續約申請暨同意書、保證金退還申請單、進駐證明書、退場點交確認單、課程學習單
- 填表即時預覽 A4 版面，可下載 .docx、複製純文字、存成文件紀錄
- 保證金退還單自動計算扣款與應退金額
- 文件完成後可把日期／金額／狀態寫回團隊名冊
- 設定與備份：單位資料、合約條款預設文字、JSON 匯出匯入

## 部署到 GitHub Pages

1. 把本資料夾所有檔案上傳到 repository。
2. Settings > Pages > Deploy from a branch > `main` / `root`。
3. 開啟產生的網址即可使用。

## 改用雲端資料（Firebase）

沒做這一段時，資料只存在各自電腦的瀏覽器。要跨裝置共用就照以下步驟：

1. **Firebase Console 建新專案**（建議名稱 Hsinchu Social Innovation Admin）。
2. **Authentication > Sign-in method > Google**：啟用。
3. **Firestore Database**：建立資料庫（正式版模式即可，規則下一步會換掉）。
4. **專案設定 > 你的應用程式 > Web**：建立 Web App，把 Config 六個欄位貼進 `js/firebase-config.js`。
5. **Firestore Database > 規則**：貼上本專案的 `firestore.rules`，把 `allowedEmails()` 裡的 `change-me@example.com`
   換成實際承辦人的 Google 帳號（可以多筆，逗號分隔），然後發布。
6. **Authentication > Settings > Authorized domains**：加入 GitHub Pages 網域
   （例如 `你的帳號.github.io`）。
7. 重新整理網站，就會出現 Google 登入畫面；沒有列在白名單裡的帳號登入後讀不到任何資料。

資料表：`adminTeams`（團隊名冊）、`adminRecords`（文件紀錄）、`adminConfig/org`（單位設定）。

填好設定前後都可以用「設定與備份」匯出／匯入 JSON 搬資料。

## 注意

- 合約條款為範本文字，正式簽約前請依基地管理規定與法務意見確認；本系統不提供法律意見。
- 保證金退還單的受款帳號欄位可留空，僅於紙本填寫。
