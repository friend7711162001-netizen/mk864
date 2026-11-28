/**
 * 宿管家儀表板 - 前端設定檔
 * 
 * 部署說明：
 * 1. 請先部署 Google Apps Script 並取得「網頁應用程式 URL」。
 * 2. 將該 URL 貼入下方的 `GAS_URL` 欄位中。
 * 3. `DEFAULT_EMAIL` 為預設接收接送機時刻表的信箱。
 */
const CONFIG = {
    // 請在此處貼上您的 Google Apps Script 網頁應用程式 URL
    GAS_URL: "https://script.google.com/macros/s/AKfycbwF_vGrgZ-trrygG_Cl1VE3Da80rFzKry9YjluOT9znW1xvZT7xRAdAfRUg35Ikmb9b-Q/exec",

    // 預設的接送機表收件信箱（多組信箱以逗號分隔）
    DEFAULT_EMAIL: "service@yaling-hotel.tw, yu@yaling-hotel.tw",
    
    // 系統登入密碼
    LOGIN_PASSWORD: "496527"
};
