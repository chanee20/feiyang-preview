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
 * E. 航班檢查（桃園機場定期航班開放資料）
 *  12. 到 data.gov.tw/dataset/7869「桃園國際機場定期航班」→ 資料資源下載網址的 CSV 按右鍵「複製連結」
 *      貼到下面的 SCHEDULE_URL
 *  13. 編輯器上方選 refreshSchedule → 執行，試算表會多一個「航班表」分頁；執行紀錄會顯示筆數
 *  14. 再執行一次 setupFlightTrigger → 之後每天凌晨 4 點自動更新班表
 *  15. 之後改程式碼要重新部署：部署 → 管理部署作業 → 編輯 → 版本選「新版本」
 * ─────────────────────────────────────────────────────
 */

const SHEET = '訂單';
const SCHEDULE_URL = '';          // ← 桃園機場定期航班 CSV 網址（步驟 12）
const FLIGHT_SHEET = '航班表';
const HEADERS = ['建立時間','訂單編號','服務','日期','時間','機場','航班','方向','地區','地址','目的地','時數',
                 '車型','人數','行李','加購','試算','姓名','電話','LINE ID','備註','狀態','司機','確認金額','航班驗證'];
// 後台用的欄位名稱（順序要跟 HEADERS 一樣）
const KEYS = ['created','oid','service','date','time','airport','flight','dir','region','addr','dest','hours',
              'car','pax','bags','addons','estimate','name','phone','lineid','note','status','driver','price','flightCheck'];
const EDITABLE = {status:'狀態', driver:'司機', price:'確認金額'};

/* 老闆後台讀訂單：GET ?action=list&key=密碼 */
function doGet(e) {
  const p = e.parameter || {};
  if (p.action === 'flight') return json(flightLookup_(p));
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
      addonText_(body.addons), body.estimate, body.name, "'" + body.phone, body.lineid||'', body.note||'', '待確認', '', '', body.flightCheck||'']);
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

/* ================= 航班檢查 ================= */

// 下載桃園機場定期航班，整理成「航班表」分頁：種類(A/D)、班號、表定時間、往來地點、航廈、星期、起日、迄日
function refreshSchedule() {
  if (!SCHEDULE_URL) throw new Error('請先在程式碼上方填 SCHEDULE_URL');
  const res = UrlFetchApp.fetch(SCHEDULE_URL, {muteHttpExceptions: true, followRedirects: true});
  if (res.getResponseCode() !== 200) throw new Error('下載失敗：HTTP ' + res.getResponseCode());
  let txt = res.getContentText('UTF-8');
  if (txt.indexOf('�') >= 0) txt = res.getContentText('Big5');
  const out = [];
  Utilities.parseCsv(txt).forEach(row => { const r = parseScheduleRow_(row); if (r) out.push(r); });
  if (out.length < 100) throw new Error('只解析到 ' + out.length + ' 筆，檔案格式可能變了，先不覆蓋舊班表。前 3 行：\n' + txt.split('\n').slice(0, 3).join('\n'));

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(FLIGHT_SHEET) || ss.insertSheet(FLIGHT_SHEET);
  sh.clear();
  const data = [['種類','班號','表定時間','往來地點','航廈','星期','起日','迄日']].concat(out);
  sh.getRange(1, 1, data.length, 8).setNumberFormat('@').setValues(data);
  sh.setFrozenRows(1);
  const ends = out.map(r => r[7]).filter(Boolean).sort(), starts = out.map(r => r[6]).filter(Boolean).sort();
  PropertiesService.getScriptProperties().setProperties({
    SCHEDULE_FROM: starts[0] || '', SCHEDULE_TO: ends[ends.length - 1] || '', SCHEDULE_UPDATED: new Date().toISOString()
  });
  CacheService.getScriptCache().remove('sched');
  console.log('更新完成：' + out.length + ' 筆，班表涵蓋 ' + starts[0] + ' ~ ' + ends[ends.length - 1]);
}

// 依官方欄位說明（PA/PD、航空公司、班次、時間、地點…航廈、星期、有效起迄日）用比對方式解析，欄位位置小幅變動也能讀
function parseScheduleRow_(row) {
  const c = row.map(v => String(v || '').trim());
  const k = c.findIndex(v => /^(PA|PD)$/i.test(v));
  if (k < 0) return null;
  const type = c[k].toUpperCase() === 'PA' ? 'A' : 'D';
  const no = normFlight_(c[k + 1] + c[k + 2]);
  if (!/^[A-Z0-9]{2}\d{1,4}[A-Z]?$/.test(no)) return null;
  const di = c.findIndex(v => /^\d{4}[\/-]\d{1,2}[\/-]\d{1,2}/.test(v));
  if (di < 0) return null;
  const head = c.slice(k + 3, di);
  const times = head.filter(v => /^\d{1,2}:?\d{2}(:\d{2})?$/.test(v)).map(normTime_);
  let wi = -1; head.forEach((v, i) => { if (/^[0-7]{1,7}$/.test(v)) wi = i; });        // 星期（最後一個 0–7 數字欄）
  let ti = -1; for (let i = wi - 1; i >= 0; i--) if (/^[12]$/.test(head[i])) { ti = i; break; }  // 航廈在星期前面
  const place = head.find(v => /[A-Za-z一-鿿]{3,}/.test(v) && !/^\d/.test(v)) || '';
  const time = type === 'A' ? times[times.length - 1] : times[0];
  if (!time || wi < 0 || ti < 0) return null;
  const terminal = head[ti], weekday = head[wi];
  const dates = c.slice(di).filter(v => /^\d{4}[\/-]\d{1,2}[\/-]\d{1,2}/.test(v)).map(normDate_);
  return [type, no, time, place, terminal, weekday, dates[0] || '', dates[1] || dates[0] || ''];
}

// 預約頁查詢：GET ?action=flight&no=BR198&date=2026-12-12&type=A|D
function flightLookup_(p) {
  const no = normFlight_(p.no), type = p.type === 'A' ? 'A' : 'D', date = String(p.date || '');
  if (!no || !/^\d{4}-\d{2}-\d{2}$/.test(date)) return {ok: true, status: 'unavailable'};
  const props = PropertiesService.getScriptProperties();
  const from = props.getProperty('SCHEDULE_FROM'), to = props.getProperty('SCHEDULE_TO');
  if (!from || date < from || date > to) return {ok: true, status: 'unavailable'};   // 班表沒涵蓋這天（例如換季前）
  const rows = schedule_().filter(r => r[0] === type && r[1] === no);
  const tryDates = type === 'D' ? [date, addDay_(date, 1)] : [date];               // 凌晨班機可能是隔天
  for (const d of tryDates) {
    const wd = String(((new Date(d + 'T00:00:00Z').getUTCDay() + 6) % 7) + 1);   // 1=週一 … 7=週日
    const hit = rows.find(r => String(r[5]).indexOf(wd) >= 0 && (!r[6] || d >= r[6]) && (!r[7] || d <= r[7]));
    if (hit) return {ok: true, status: 'found', date: d, time: hit[2], place: hit[3], terminal: hit[4]};
  }
  return {ok: true, status: 'notfound'};
}
function schedule_() {
  const cache = CacheService.getScriptCache();
  const hit = cache.get('sched');
  if (hit) return JSON.parse(hit);
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(FLIGHT_SHEET);
  if (!sh || sh.getLastRow() < 2) return [];
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 8).getDisplayValues();
  const s = JSON.stringify(rows);
  if (s.length < 95000) cache.put('sched', s, 21600);
  return rows;
}
function setupFlightTrigger() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'refreshSchedule').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('refreshSchedule').timeBased().everyDays(1).atHour(4).create();
  console.log('已設定每天凌晨 4 點更新班表');
}
function normFlight_(v) { return String(v || '').toUpperCase().replace(/[\s-]+/g, '').replace(/^([A-Z0-9]{2})0+(?=\d)/, '$1'); }
function normTime_(v) { const m = /^(\d{1,2}):?(\d{2})/.exec(String(v).trim()); return m ? ('0' + m[1]).slice(-2) + ':' + m[2] : ''; }
function normDate_(v) { const m = /^(\d{4})[\/-](\d{1,2})[\/-](\d{1,2})/.exec(v); return m ? m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2) : ''; }
function addDay_(d, n) { const t = new Date(d + 'T00:00:00Z'); t.setUTCDate(t.getUTCDate() + n); return t.toISOString().slice(0, 10); }

/* 在編輯器手動執行：測試一筆查詢 */
function testLookup() { console.log(JSON.stringify(flightLookup_({no: 'BR198', date: Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd'), type: 'D'}))); }
