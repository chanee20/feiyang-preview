/**
 * 飛揚接送｜預約後台（Google Apps Script）
 * 功能：
 *   1. 接收預約網頁送來的訂單 → 寫進 Google 試算表「訂單」分頁
 *   2. 用 LINE Messaging API 推播訂單給老闆（或司機群組）
 *   3. 老闆在 LINE 對機器人傳「綁定」→ 自動記下老闆的 ID（不用自己去找 userId）
 *
 * ── 設定步驟（約 20 分鐘）──────────────────────────────
 * A. LINE 端
 *   1. 到 LINE Developers（developers.line.biz）用老闆的 LINE 登入
 *   2. 建立 Provider → 建立 Messaging API channel（建議另開一個「飛揚派車通知」帳號，
 *      只有老闆／司機加好友，推播額度不會跟行銷用的官方帳號搶）
 *   3. Messaging API 分頁 → 最下方 Channel access token → Issue，複製起來
 * B. Google 端
 *   4. 新建一個 Google 試算表 → 擴充功能 → Apps Script → 把這整份貼上
 *   5. 左側「專案設定」→ 指令碼屬性 → 新增：LINE_TOKEN = 步驟 3 的 token
 *   6. 右上「部署」→ 新增部署作業 → 類型「網頁應用程式」
 *        執行身分：我　／　誰可以存取：所有人 → 部署，複製網址
 *   7. 把網址貼到 index.html 的 CONFIG.gasUrl
 * C. 綁定老闆
 *   8. LINE Developers → Messaging API → Webhook URL 貼同一個網址 → 開啟 Use webhook
 *   9. 老闆用手機加這個機器人好友，傳「綁定」→ 機器人回覆「綁定成功」就完成
 *      （要通知整個司機群組：把機器人拉進群組，在群組裡傳「綁定」）
 * D. 老闆後台（admin.html）
 *  10. 指令碼屬性再新增：ADMIN_KEY = 老闆自訂的管理密碼（例：6 位數字）
 *  11. admin.html 的 CONFIG.gasUrl 貼同一個網址，老闆用密碼登入
 *  12. 之後改程式碼要重新部署：部署 → 管理部署作業 → 編輯 → 版本選「新版本」
 * ─────────────────────────────────────────────────────
 */

const SHEET = '訂單';
const HEADERS = ['建立時間','訂單編號','服務','日期','時間','機場','航班','方向','地區','地址','目的地','時數',
                 '車型','人數','行李','加購','試算','姓名','電話','LINE ID','備註','狀態','司機','確認金額'];
// 後台用的欄位名稱（順序要跟 HEADERS 一樣）
const KEYS = ['created','oid','service','date','time','airport','flight','dir','region','addr','dest','hours',
              'car','pax','bags','addons','estimate','name','phone','lineid','note','status','driver','price'];
const EDITABLE = {status:'狀態', driver:'司機', price:'確認金額'};

/* 老闆後台讀訂單：GET ?action=list&key=密碼 */
function doGet(e) {
  const p = e.parameter || {};
  if (p.action !== 'list') return json({ok:true, msg:'飛揚預約後台運作中'});
  if (!checkKey_(p.key)) return json({ok:false, error:'unauthorized'});
  const sh = sheet_(), rows = sh.getDataRange().getValues().slice(1);
  const tz = Session.getScriptTimeZone();
  const orders = rows.slice(-500).map(r => {
    const o = {};
    KEYS.forEach((k, i) => {
      let v = r[i];
      if (v instanceof Date) v = (k === 'time') ? Utilities.formatDate(v, tz, 'HH:mm') : Utilities.formatDate(v, tz, k === 'created' ? 'yyyy-MM-dd HH:mm' : 'yyyy-MM-dd');
      o[k] = v === undefined ? '' : v;
    });
    return o;
  });
  return json({ok:true, orders: orders});
}
function checkKey_(k) {
  const real = PropertiesService.getScriptProperties().getProperty('ADMIN_KEY');
  return !!real && String(k) === real;
}
function update_(b) {
  if (!checkKey_(b.key)) return json({ok:false, error:'unauthorized'});
  const sh = sheet_(), ids = sh.getRange(2, 2, Math.max(sh.getLastRow() - 1, 1), 1).getValues();
  const idx = ids.findIndex(r => r[0] === b.oid);
  if (idx < 0) return json({ok:false, error:'not found'});
  Object.keys(EDITABLE).forEach(k => {
    if (b[k] === undefined) return;
    const col = HEADERS.indexOf(EDITABLE[k]) + 1;
    sh.getRange(idx + 2, col).setValue(b[k]);
  });
  return json({ok:true});
}

function doPost(e) {
  let body;
  try { body = JSON.parse(e.postData.contents); } catch (err) { return json({ok:false, error:'bad json'}); }

  // LINE webhook（老闆傳「綁定」）
  if (body.events) {
    body.events.forEach(handleLineEvent);
    return json({ok:true});
  }

  // 老闆後台改狀態／司機／金額
  if (body.action === 'update') return update_(body);

  // 預約訂單
  if (!body.oid || !body.phone) return json({ok:false, error:'missing fields'});
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const sh = sheet_();
    sh.getRange(sh.getLastRow() + 1, 4, 1, 2).setNumberFormat('@'); // 日期、時間存成文字，避免時區跑掉
    sh.appendRow([new Date(), body.oid, body.service, body.date, body.time, body.airport||'', body.flight||'',
      body.dir||'', body.region||'', body.addr||'', body.dest||'', body.hours||'', body.car, body.pax, body.bags,
      addonText_(body.addons), body.estimate, body.name, "'" + body.phone, body.lineid||'', body.note||'', '待確認', '', '']);
  } finally { lock.releaseLock(); }

  push_(String(body.text || ('新訂單 ' + body.oid)).slice(0, 4900) + '\n\n👉 確認後請回電客人');
  return json({ok:true, oid: body.oid});
}

function handleLineEvent(ev) {
  if (ev.type !== 'message' || ev.message.type !== 'text') return;
  const text = ev.message.text.trim();
  const src = ev.source;
  const id = src.groupId || src.roomId || src.userId;
  if (text === '綁定') {
    PropertiesService.getScriptProperties().setProperty('BOSS_ID', id);
    reply_(ev.replyToken, '綁定成功 ✅ 之後的新訂單會推播到這裡。\n（ID：' + id + '）');
  } else if (text === '測試') {
    push_('這是一則測試通知 🚗 飛揚接送預約系統運作正常');
  }
}

/* ---------- LINE ---------- */
function push_(text) {
  const p = PropertiesService.getScriptProperties();
  const token = p.getProperty('LINE_TOKEN'), to = p.getProperty('BOSS_ID');
  if (!token || !to) { console.warn('尚未設定 LINE_TOKEN 或尚未綁定'); return; }
  const res = UrlFetchApp.fetch('https://api.line.me/v2/bot/message/push', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { Authorization: 'Bearer ' + token },
    payload: JSON.stringify({ to: to, messages: [{ type: 'text', text: text }] })
  });
  if (res.getResponseCode() !== 200) console.error('LINE push 失敗', res.getContentText());
}
function reply_(replyToken, text) {
  const token = PropertiesService.getScriptProperties().getProperty('LINE_TOKEN');
  UrlFetchApp.fetch('https://api.line.me/v2/bot/message/reply', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { Authorization: 'Bearer ' + token },
    payload: JSON.stringify({ replyToken: replyToken, messages: [{ type: 'text', text: text }] })
  });
}

/* ---------- 工具 ---------- */
function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET);
  if (!sh) { sh = ss.insertSheet(SHEET); sh.appendRow(HEADERS); sh.setFrozenRows(1); sh.getRange(1,1,1,HEADERS.length).setFontWeight('bold'); }
  return sh;
}
function addonText_(a) {
  const names = {sign:'舉牌', stop:'加停點', seat:'安全座椅', boost:'增高墊'};
  return Object.keys(a || {}).filter(k => a[k]).map(k => names[k] + (a[k] > 1 ? '×' + a[k] : '')).join('、');
}
function json(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/* 在編輯器裡手動執行，確認推播設定 OK */
function testPush() { push_('測試推播 🚗 飛揚接送預約系統'); }
