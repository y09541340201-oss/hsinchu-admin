/* firebase-config.js — 把 Firebase Console 的 Web 應用程式設定貼到這裡
   Firebase Console > 專案設定 > 你的應用程式(Web) > SDK setup and configuration > Config
   六個欄位都填好之後，GitHub Pages 版就會改用雲端資料庫並要求 Google 登入。
   全部留空時，系統會自動退回「本機瀏覽器儲存」，不會壞掉。 */
window.FIREBASE_CONFIG = {
  apiKey: "",
  authDomain: "",
  projectId: "",
  storageBucket: "",
  messagingSenderId: "",
  appId: ""
};

/* 使用的 Firebase JS SDK 版本（與 MUST 系統一致） */
window.FIREBASE_SDK_VERSION = "10.14.1";
