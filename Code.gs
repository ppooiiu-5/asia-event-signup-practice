/**
 * 作業 2-A 範本：活動報名的後端（Google Apps Script ＋ Google 試算表）
 * 網站系統建置與規劃
 * 繳交作業時，這個檔案要整份貼在 PDF 附錄（老師要確認後端有沒有做檢查）
 *
 * 怎麼用（不用改程式，只要複製貼上）：
 *   1. 開一個新的 Google 試算表 → 擴充功能 → Apps Script
 *   2. 把這整個檔案貼進去（取代原本的 myFunction）→ 儲存
 *   3. 只需要改下面「活動設定」：CAPACITY 要和網頁 EVENT.capacity 一樣、IDENTITIES 要和 EVENT.options 一樣
 *   4. 部署 → 新增部署作業 → 類型選「網頁應用程式」
 *        執行身分：我　　誰可以存取：所有人
 *   5. 複製「網頁應用程式網址」（https://script.google.com/macros/s/.../exec），貼到前端的 SCRIPT_URL
 *
 * 前端送來的資料（JSON）：{ name, email, identity, agree }
 * 回傳的資料（JSON）：
 *   成功 { ok: true,  message: "...", count: 12, remaining: 38 }
 *   失敗 { ok: false, message: "...", errors: { email: "Email 格式不正確" } }
 * 注意：Apps Script 不能自訂 HTTP 狀態碼（永遠回 200），所以用 ok 告訴前端成功或失敗。
 */

// ===== 活動設定：只要改這三行 =====
const SHEET_NAME = '報名資料';      // 試算表分頁名稱（沒有會自動建立）
const CAPACITY = 50;                // 名額
const SEND_CONFIRM_EMAIL = false;   // 改成 true：報名成功後用你的 Gmail 寄確認信（第一次會要求授權）

// 自訂欄位（下拉選單）的選項：要和網頁 EVENT.options 一模一樣
const IDENTITIES = ['本系學生', '外系學生'];
const HEADERS = ['報名時間', '姓名', 'Email', '身分'];
const EMAIL_PATTERN = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;   // 和前端 type="email" 差不多嚴格

/** GET：前端開頁面時查詢「已報名幾人、還剩幾位」（不回傳任何個資） */
function doGet(e) {
  const sheet = getSheet_();
  const count = Math.max(sheet.getLastRow() - 1, 0);
  return json_({ ok: true, count: count, remaining: Math.max(CAPACITY - count, 0), capacity: CAPACITY });
}

/** POST：收到一筆報名 → 檢查 → 寫進試算表 */
function doPost(e) {
  // 1. 讀資料：前端送的是 JSON 字串
  let data;
  try {
    data = JSON.parse((e && e.postData && e.postData.contents) || '{}');
  } catch (err) {
    return json_({ ok: false, message: '資料格式錯誤', errors: {} });
  }

  // 2. 後端驗證：前端擋過了，這裡還要再擋一次（有人可以不經過網頁直接送）
  const name = String(data.name || '').trim();
  const email = String(data.email || '').trim().toLowerCase();
  const identity = String(data.identity || '').trim();
  const errors = {};
  if (name.length < 1 || name.length > 20) errors.name = '請填姓名（1～20 個字）';
  if (!EMAIL_PATTERN.test(email) || email.length > 100) errors.email = 'Email 格式不正確，例如 ming@example.com';
  if (IDENTITIES.indexOf(identity) < 0) errors.identity = '請選擇一個選項';
  if (data.agree !== true) errors.agree = '請勾選同意個人資料使用說明';
  if (Object.keys(errors).length > 0) {
    return json_({ ok: false, message: '有欄位需要修正', errors: errors });
  }

  // 3. 商業規則：額滿、重複報名。用鎖避免兩個人同時報名搶到同一個名額
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = getSheet_();
    const count = Math.max(sheet.getLastRow() - 1, 0);
    if (count >= CAPACITY) {
      return json_({ ok: false, message: '活動已額滿，謝謝你的支持', errors: {} });
    }
    if (count > 0) {
      const emails = sheet.getRange(2, 3, count, 1).getValues().map(function (r) { return String(r[0]).toLowerCase(); });
      if (emails.indexOf(email) >= 0) {
        return json_({ ok: false, message: '這個 Email 已經報名過了', errors: { email: '這個 Email 已經報名過了' } });
      }
    }

    // 4. 寫入試算表（一筆報名＝一列）。開頭加 ' 讓試算表把內容當文字，避免公式注入
    sheet.appendRow([new Date(), safe_(name), safe_(email), identity]);

    // 5. 選做：寄確認信（特殊路線也可以用這段）
    if (SEND_CONFIRM_EMAIL) {
      MailApp.sendEmail({
        to: email,
        subject: '報名成功通知',
        body: name + ' 你好：\n\n我們已收到你的報名，活動當天見！\n\n（此信由系統自動寄出）',
      });
    }

    const newCount = count + 1;
    return json_({ ok: true, message: name + '，報名成功！', count: newCount, remaining: CAPACITY - newCount });
  } finally {
    lock.releaseLock();
  }
}

// ===== 以下是小工具，不用改 =====
function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(HEADERS);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/** 以 = + - @ 開頭的文字，試算表會當成公式執行；前面加 ' 就只是文字 */
function safe_(text) {
  return /^[=+\-@]/.test(text) ? "'" + text : text;
}

/** 在 Apps Script 編輯器按「執行」測試用：模擬一筆報名，看「執行記錄」 */
function testDoPost() {
  const fake = { postData: { contents: JSON.stringify({ name: '測試同學', email: 'test@example.com', identity: IDENTITIES[0], agree: true }) } };
  Logger.log(doPost(fake).getContent());
}
