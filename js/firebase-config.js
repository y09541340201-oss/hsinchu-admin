/* firebase-config.js — Firebase Console > 專案設定 > 你的應用程式(Web) 的設定
   六個欄位都填好之後，GitHub Pages 版會改用雲端資料庫並要求 Google 登入。
   全部留空時，系統會自動退回「本機瀏覽器儲存」，不會壞掉。
   真正控管誰讀得到資料的是 firestore.rules 的 allowedEmails，不是這裡。 */
window.FIREBASE_CONFIG = {
  apiKey: "AIzaSyAfPV_H8o4onhC2SsEX3DEkeGqCg1Ldxd8",
  authDomain: "hhsh-a61b4.firebaseapp.com",
  projectId: "hhsh-a61b4",
  storageBucket: "hhsh-a61b4.firebasestorage.app",
  messagingSenderId: "184963798049",
  appId: "1:184963798049:web:ff9c0f547106b090917f60",
  measurementId: "G-9GW7JXXH6H"
};

/* 使用的 Firebase JS SDK 版本（與 MUST 系統一致） */
window.FIREBASE_SDK_VERSION = "10.14.1";
