/**
 * 見面邀請卡後台（Google Apps Script）
 * 功能：收朋友的回覆 → 寫進試算表 → 寄通知給你 → 後台排日曆 → 一鍵寄確認信
 * 設定步驟請看同資料夾的 README.md
 */

// ★ 1. 把這串改成你自己的密碼（後台網址要帶這串才打得開，請不要太簡單）
const ADMIN_KEY = '請改成你自己的密碼';

const SHEET_REPLY = '回覆';
const SHEET_ROSTER = '名單';
const HEAD = ['ID', '時間', '暱稱', '關係', '城市', '可約時段', '見面方式', '想邀請', 'Email', 'IG',
  '角色', '猜中', '訊息', 'slots', '狀態', '確認日期', '確認時間', 'EventId', '確認城市', '活動', '想去想做', '連結', '最愛角色', '餐廳連結'];
const COL = {}; HEAD.forEach((h, i) => COL[h] = i);
// 飯局（誰跟誰同一桌）。成員＝回覆 ID，用逗號分隔；顯示同桌 0/1；狀態：草稿／已通知
const SHEET_TABLE = '飯局';
const THEAD = ['飯局ID', '日期', '開始', '結束', '城市', '地點', '成員', '顯示同桌', '狀態', 'EventId', '備註'];
const TCOL = {}; THEAD.forEach((h, i) => TCOL[h] = i);
const TABLE_MAX = 6;
const TZ = 'Asia/Kuala_Lumpur';
const MAX_ROWS = 1000;

/* ---------- 工具 ---------- */
function sheet_(name, head) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(name);
  if (!s) {
    s = ss.insertSheet(name);
    if (head) { s.appendRow(head); s.setFrozenRows(1); }
  }
  return s;
}
function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
// 避免試算表把「=開頭」的文字當成公式執行
function safe_(v, max) {
  let t = String(v == null ? '' : v).replace(/\r/g, '').trim().slice(0, max || 200);
  if (/^[=+\-@]/.test(t)) t = "'" + t;
  return t;
}
function safeLink_(v) {
  const t = String(v || '').trim().slice(0, 300);
  return /^https?:\/\/[^\s]+$/i.test(t) ? t : '';
}
function auth_(key) {
  if (key !== ADMIN_KEY || ADMIN_KEY === '請改成你自己的密碼') throw new Error('沒有權限');
}
function adminUrl_() {
  return ScriptApp.getService().getUrl() + '?key=' + encodeURIComponent(ADMIN_KEY);
}
function norm_(n) { return String(n || '').replace(/\s+/g, '').toLowerCase(); }
function isDate_(v) { return Object.prototype.toString.call(v) === '[object Date]'; }
function fmtDate_(v) {
  return isDate_(v) ? Utilities.formatDate(v, TZ, 'yyyy-MM-dd') : String(v || '');
}
function rowObj_(r, rowNo) {
  let slots = [];
  try { slots = JSON.parse(r[COL.slots] || '[]'); } catch (e) {}
  return {
    row: rowNo, id: String(r[COL.ID]),
    time: isDate_(r[COL['時間']]) ? Utilities.formatDate(r[COL['時間']], TZ, 'M/d HH:mm') : String(r[COL['時間']]),
    name: String(r[COL['暱稱']]), relation: String(r[COL['關係']]), city: String(r[COL['城市']]),
    dates: String(r[COL['可約時段']]), format: String(r[COL['見面方式']]), invitees: String(r[COL['想邀請']]),
    email: String(r[COL.Email]), ig: String(r[COL.IG]), role: String(r[COL['角色']]),
    guess: String(r[COL['猜中']]), message: String(r[COL['訊息']]), slots: slots,
    status: String(r[COL['狀態']] || '待安排'),
    confDate: fmtDate_(r[COL['確認日期']]),
    confTime: isDate_(r[COL['確認時間']]) ? Utilities.formatDate(r[COL['確認時間']], TZ, 'HH:mm') : String(r[COL['確認時間']] || ''),
    confCity: String(r[COL['確認城市']] || ''), eventId: String(r[COL.EventId] || ''),
    confUrl: String(r[COL['餐廳連結']] || ''), hero: String(r[COL['最愛角色']] || ''), acts: String(r[COL['活動']] || ''), planText: String(r[COL['想去想做']] || ''), planLink: String(r[COL['連結']] || '')
  };
}
function allRows_() {
  const s = sheet_(SHEET_REPLY, HEAD);
  if (s.getMaxColumns() < HEAD.length) s.insertColumnsAfter(s.getMaxColumns(), HEAD.length - s.getMaxColumns()); // 舊試算表補欄位
  const n = s.getLastRow() - 1;
  if (n < 1) return [];
  return s.getRange(2, 1, n, HEAD.length).getValues().map((r, i) => rowObj_(r, i + 2));
}
function rosterNames_() {
  const s = sheet_(SHEET_ROSTER, ['暱稱（把你要邀請的朋友一個一個填在這一欄）']);
  const n = s.getLastRow() - 1;
  if (n < 1) return [];
  return s.getRange(2, 1, n, 1).getValues().map(r => String(r[0]).trim()).filter(Boolean);
}
function missing_() {
  const done = {};
  allRows_().forEach(r => done[norm_(r.name)] = true);
  return rosterNames_().filter(n => !done[norm_(n)]);
}

/* ---------- 第一次執行：建立分頁並授權 ---------- */
function setup() {
  const rs = sheet_(SHEET_REPLY, HEAD);
  rs.getRange(1, 1, 1, HEAD.length).setValues([HEAD]); // 補上新欄位的標題
  sheet_(SHEET_ROSTER, ['暱稱（把你要邀請的朋友一個一個填在這一欄）']);
  tableSheet_();
  CalendarApp.getDefaultCalendar();
  Logger.log('完成。請繼續照 README 部署成網頁應用程式。');
}

/* ---------- 朋友送出回覆（邀請卡網頁呼叫） ---------- */
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.action) return adminApi_(d);
    const name = safe_(d.name, 40);
    if (!name) return json_({ ok: false, error: 'name' });
    const s = sheet_(SHEET_REPLY, HEAD);
    if (s.getLastRow() > MAX_ROWS) return json_({ ok: false, error: 'full' });
    const email = safe_(d.email, 100);
    if (email && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) return json_({ ok: false, error: 'email' });
    const slots = (Array.isArray(d.slots) ? d.slots : []).slice(0, 40).map(x => ({
      city: String(x.city || '').slice(0, 20), d: String(x.d || '').slice(0, 10),
      to: String(x.to || '').slice(0, 10), note: String(x.note || '').slice(0, 30),
      prop: x.prop ? 1 : 0, place: String(x.place || '').slice(0, 60)
    }));
    const id = Utilities.getUuid().slice(0, 8);
    const row = [
      id, new Date(), name, safe_(d.relation, 60), safe_(d.city, 40),
      safe_((d.dates || []).join ? d.dates.join('\n') : d.dates, 600), safe_(d.format, 60),
      safe_((d.invitees || []).join ? d.invitees.join('、') : d.invitees, 300), email, safe_(d.ig, 60),
      safe_(d.role, 30), safe_(d.guess, 20), safe_(d.message, 2000), JSON.stringify(slots), '待安排', '', '', '', '',
      safe_((d.acts || []).join ? d.acts.slice(0, 4).join('、') : '', 60), safe_(d.planText, 200), safeLink_(d.planLink), safe_(d.hero, 10)
    ];
    s.appendRow(row);
    SpreadsheetApp.flush();
    try { notify_(allRows_().pop()); } catch (err) { console.error(err); }
    return json_({ ok: true });
  } catch (err) {
    console.error(err);
    return json_({ ok: false, error: 'bad' });
  } finally {
    try { lock.releaseLock(); } catch (e2) {}
  }
}

/* ---------- 後台 API（給 GitHub Pages 上的後台網頁用，不依賴 Google 的網頁環境） ---------- */
function adminApi_(d) {
  try {
    try { auth_(d.key); } catch (e) { Utilities.sleep(1000); throw e; }
    let data;
    switch (d.action) {
      case 'adminData': data = adminData(d.key); break;
      case 'saveRoster': data = saveRoster(d.key, d.names || []); break;
      case 'confirmBooking': data = confirmBooking(d.key, d.id, d.o || {}); break;
      case 'cancelBooking': data = cancelBooking(d.key, d.id); break;
      case 'deleteRow': data = deleteRow(d.key, d.id); break;
      case 'listTables': data = listTables(d.key); break;
      case 'saveTable': data = saveTable(d.key, d.t || {}); break;
      case 'deleteTable': data = deleteTable(d.key, d.id); break;
      default: throw new Error('不支援的操作');
    }
    return json_({ ok: true, data: data });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

function notify_(r) {
  const me = Session.getEffectiveUser().getEmail();
  const all = allRows_();
  const miss = missing_();
  const lines = [
    `${r.name} 剛剛填了見面邀請卡！`, '',
    `關係：${r.relation}`, r.hero ? `最喜歡的小王子角色：${r.hero}` : '', `城市：${r.city}`, `可約時段：\n${r.dates}`, `見面方式：${r.format}`,
    r.invitees ? `想邀請：${r.invitees}` : '',
    (r.acts || r.planText) ? `想一起做：${[r.acts, r.planText].filter(Boolean).join('｜')}` : '', r.planLink ? `連結：${r.planLink}` : '', `聯絡：${[r.email, r.ig && 'IG ' + r.ig].filter(Boolean).join(' / ') || '（沒留）'}`,
    '', `目前已填 ${all.length} 人`,
    rosterNames_().length ? (miss.length ? `還沒填（${miss.length}）：${miss.join('、')}` : '名單上的人都填完了 🎉') : '（「名單」分頁還沒填，填了就能看到誰還沒填）',
    '', `到後台排時間：${adminUrl_()}`
  ].filter(x => x !== '');
  MailApp.sendEmail({ to: me, subject: `【見面邀請】${r.name} 填好了（${all.length} 人）`, body: lines.join('\n') });
}

/* ---------- 後台頁面 ---------- */
function doGet(e) {
  if (e && e.parameter && e.parameter.key === ADMIN_KEY && ADMIN_KEY !== '請改成你自己的密碼') {
    const t = HtmlService.createTemplateFromFile('Admin');
    t.key = ADMIN_KEY;
    return t.evaluate().setTitle('見面排程後台')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }
  return ContentService.createTextOutput('OK');
}

function adminData(key) {
  auth_(key);
  return { rows: allRows_(), roster: rosterNames_(), missing: missing_(), tables: allTables_() };
}

function saveRoster(key, names) {
  auth_(key);
  const s = sheet_(SHEET_ROSTER, ['暱稱（把你要邀請的朋友一個一個填在這一欄）']);
  if (s.getLastRow() > 1) s.getRange(2, 1, s.getLastRow() - 1, 1).clearContent();
  const list = names.map(n => safe_(n, 40)).filter(Boolean).slice(0, 300);
  if (list.length) s.getRange(2, 1, list.length, 1).setValues(list.map(n => [n]));
  return { roster: rosterNames_(), missing: missing_() };
}

function findRow_(id) {
  const s = sheet_(SHEET_REPLY, HEAD);
  const n = s.getLastRow() - 1;
  const ids = n > 0 ? s.getRange(2, 1, n, 1).getValues() : [];
  for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return { s: s, no: i + 2 };
  throw new Error('找不到這筆回覆');
}

/** o = {date:'2026-12-11', start:'12:00', end:'14:00', city, force, sendMail, subject, body} */
function confirmBooking(key, id, o) {
  auth_(key);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(o.date) || !/^\d{2}:\d{2}$/.test(o.start) || !/^\d{2}:\d{2}$/.test(o.end))
    throw new Error('日期或時間格式不對');
  const f = findRow_(id);
  const r = rowObj_(f.s.getRange(f.no, 1, 1, HEAD.length).getValues()[0], f.no);
  o.mapUrl = safeLink_(o.mapUrl);
  const start = new Date(o.date + 'T' + o.start + ':00+08:00');
  const end = new Date(o.date + 'T' + o.end + ':00+08:00');
  if (!(end > start)) throw new Error('結束時間要比開始時間晚');
  const cal = CalendarApp.getDefaultCalendar();
  if (!o.force) {
    const clash = cal.getEvents(start, end).filter(ev => ev.getId() !== r.eventId).map(ev => ev.getTitle());
    if (clash.length) return { conflict: clash };
  }
  if (r.eventId) { try { const old = cal.getEventById(r.eventId); if (old) old.deleteEvent(); } catch (e) {} }
  const ev = cal.createEvent('見面：' + r.name, start, end, {
    location: o.city || r.city,
    description: [o.mapUrl && ('餐廳連結：' + o.mapUrl), '關係：' + r.relation, '見面方式：' + r.format, r.invitees && ('想邀請：' + r.invitees),
      r.email && ('Email：' + r.email), r.ig && ('IG：' + r.ig)].filter(Boolean).join('\n')
  });
  f.s.getRange(f.no, COL['狀態'] + 1, 1, 5).setValues([['已確認', o.date, o.start + '–' + o.end, ev.getId(), safe_(o.city, 40)]]);
  f.s.getRange(f.no, COL['餐廳連結'] + 1).setValue(o.mapUrl);
  let mailed = false;
  if (o.sendMail && r.email) {
    sendConfirm_(r, o, start, end, ev.getId());
    mailed = true;
  }
  return { ok: true, mailed: mailed, rows: allRows_() };
}

/* ---------- 確認信：附「加入 Google 日曆」按鈕與 .ics 附件 ---------- */
function utc_(d) { return d.toISOString().replace(/[-:]/g, '').replace(/\.\d{3}/, ''); }
function htmlEsc_(t) { return String(t).replace(/[&<>"']/g, ch => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[ch])); }
function icsEsc_(t) { return String(t || '').replace(/\\/g, '\\\\').replace(/\r?\n/g, '\\n').replace(/([,;])/g, '\\$1'); }
function gcalUrl_(title, start, end, place, detail) {
  return 'https://calendar.google.com/calendar/render?action=TEMPLATE&text=' + encodeURIComponent(title) +
    '&dates=' + utc_(start) + '/' + utc_(end) + '&location=' + encodeURIComponent(place || '') +
    '&details=' + encodeURIComponent(detail || '');
}
function icsBlob_(uid, title, start, end, place, detail) {
  const lines = ['BEGIN:VCALENDAR', 'VERSION:2.0', 'PRODID:-//meeting-invite//ZH', 'CALSCALE:GREGORIAN', 'METHOD:PUBLISH',
    'BEGIN:VEVENT', 'UID:' + uid + '@meeting-invite', 'DTSTAMP:' + utc_(new Date()), 'DTSTART:' + utc_(start), 'DTEND:' + utc_(end),
    'SUMMARY:' + icsEsc_(title), 'LOCATION:' + icsEsc_(place), 'DESCRIPTION:' + icsEsc_(detail), 'END:VEVENT', 'END:VCALENDAR'];
  return Utilities.newBlob(lines.join('\r\n'), 'text/calendar', 'meeting.ics');
}
function sendConfirm_(r, o, start, end, uid) {
  const title = '我們見面！';
  const place = safe_(o.city, 40) || r.city;
  const text = String(o.body || '').slice(0, 3000);
  const link = gcalUrl_(title, start, end, place, text);
  const html = '<div style="font-family:sans-serif;line-height:1.7;color:#3A2A18">' +
    htmlEsc_(text).replace(/\n/g, '<br>') +
    '<p style="margin:20px 0"><a href="' + htmlEsc_(link) + '" style="background:#3A2A18;color:#fff;text-decoration:none;padding:10px 18px;border-radius:8px;display:inline-block">📅 加入我的 Google 行事曆</a></p>' +
    '<p style="font-size:13px;color:#6B5638">用 Apple、Outlook 等其他行事曆的話，請開啟附件 meeting.ics。</p></div>';
  MailApp.sendEmail({
    to: r.email, subject: safe_(o.subject, 100) || '我們確定見面囉！',
    body: text + '\n\n加入 Google 行事曆：' + link,
    htmlBody: html, attachments: [icsBlob_(uid, title, start, end, place, text)]
  });
}

function cancelBooking(key, id) {
  auth_(key);
  const f = findRow_(id);
  const r = rowObj_(f.s.getRange(f.no, 1, 1, HEAD.length).getValues()[0], f.no);
  if (r.eventId) { try { const ev = CalendarApp.getDefaultCalendar().getEventById(r.eventId); if (ev) ev.deleteEvent(); } catch (e) {} }
  f.s.getRange(f.no, COL['狀態'] + 1, 1, 5).setValues([['待安排', '', '', '', '']]);
  f.s.getRange(f.no, COL['餐廳連結'] + 1).setValue('');
  return { rows: allRows_() };
}

/** 刪除一筆回覆（連同日曆上已排的活動） */
function deleteRow(key, id) {
  auth_(key);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const f = findRow_(id);
    const r = rowObj_(f.s.getRange(f.no, 1, 1, HEAD.length).getValues()[0], f.no);
    if (r.eventId) { try { const ev = CalendarApp.getDefaultCalendar().getEventById(r.eventId); if (ev) ev.deleteEvent(); } catch (e) {} }
    f.s.deleteRow(f.no);
    dropMember_(r.id);
    return { rows: allRows_(), roster: rosterNames_(), missing: missing_(), tables: allTables_() };
  } finally {
    try { lock.releaseLock(); } catch (e2) {}
  }
}


/* ---------- 飯局（分桌）：目前只存資料，還不寄信、不建日曆活動 ---------- */
function tableSheet_() {
  const s = sheet_(SHEET_TABLE, THEAD);
  // 日期與時間欄位一律當純文字，避免試算表自動轉成日期格式（只在還沒設定時做一次）
  const c = s.getRange(2, TCOL['日期'] + 1);
  if (c.getNumberFormat() !== '@') {
    s.getRange(1, 1, 1, THEAD.length).setValues([THEAD]);
    s.getRange(2, TCOL['日期'] + 1, MAX_ROWS, 3).setNumberFormat('@');
  }
  return s;
}
function timeStr_(v) {
  return isDate_(v) ? Utilities.formatDate(v, TZ, 'HH:mm') : String(v || '');
}
function tableObj_(r, no) {
  const mem = String(r[TCOL['成員']] || '').split(',').map(x => x.trim()).filter(Boolean);
  return {
    row: no, id: String(r[TCOL['飯局ID']]), date: fmtDate_(r[TCOL['日期']]),
    start: timeStr_(r[TCOL['開始']]), end: timeStr_(r[TCOL['結束']]),
    city: String(r[TCOL['城市']] || ''), place: String(r[TCOL['地點']] || ''),
    members: mem, showMates: Number(r[TCOL['顯示同桌']]) === 1 ? 1 : 0,
    status: String(r[TCOL['狀態']] || '草稿'), eventId: String(r[TCOL['EventId']] || ''),
    note: String(r[TCOL['備註']] || '')
  };
}
function allTables_() {
  const s = tableSheet_();
  const n = s.getLastRow() - 1;
  if (n < 1) return [];
  return s.getRange(2, 1, n, THEAD.length).getValues().map((r, i) => tableObj_(r, i + 2)).filter(t => t.id);
}
function listTables(key) {
  auth_(key);
  return { tables: allTables_() };
}
function toMin_(t) { const m = /^(\d{2}):(\d{2})$/.exec(t); return m ? Number(m[1]) * 60 + Number(m[2]) : -1; }

/** t = {id?, date, start, end, city, place, members:[回覆ID], showMates, note}；沒有 id 就是新增 */
function saveTable(key, t) {
  auth_(key);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(t.date || '') || !/^\d{2}:\d{2}$/.test(t.start || '') || !/^\d{2}:\d{2}$/.test(t.end || ''))
    throw new Error('日期或時間格式不對');
  if (toMin_(t.end) <= toMin_(t.start)) throw new Error('結束時間要比開始時間晚');
  const ids = {}; allRows_().forEach(r => ids[r.id] = r.name);
  const seen = {}; const members = [];
  (Array.isArray(t.members) ? t.members : []).forEach(m => { m = String(m); if (ids[m] && !seen[m]) { seen[m] = 1; members.push(m); } });
  if (members.length > TABLE_MAX) throw new Error('同一桌最多 ' + TABLE_MAX + ' 位');
  const others = allTables_().filter(x => x.id !== t.id && x.date === t.date && toMin_(x.start) < toMin_(t.end) && toMin_(t.start) < toMin_(x.end));
  const clash = [];
  others.forEach(x => x.members.forEach(m => { if (seen[m] && clash.indexOf(ids[m]) < 0) clash.push(ids[m]); }));
  if (clash.length) throw new Error(clash.join('、') + ' 已經被排進同時段的另一桌了');
  const s = tableSheet_();
  const old = t.id ? allTables_().filter(x => x.id === t.id)[0] : null;
  if (t.id && !old) throw new Error('找不到這個飯局');
  const row = [
    old ? old.id : Utilities.getUuid().slice(0, 8), t.date, t.start, t.end,
    safe_(t.city, 40), safe_(t.place, 80), members.join(','), t.showMates ? 1 : 0,
    old ? old.status : '草稿', old ? old.eventId : '', safe_(t.note, 300)
  ];
  if (old) s.getRange(old.row, 1, 1, THEAD.length).setValues([row]);
  else s.appendRow(row);
  return { tables: allTables_() };
}
function deleteTable(key, id) {
  auth_(key);
  const t = allTables_().filter(x => x.id === String(id))[0];
  if (!t) throw new Error('找不到這個飯局');
  if (t.eventId) { try { const ev = CalendarApp.getDefaultCalendar().getEventById(t.eventId); if (ev) ev.deleteEvent(); } catch (e) {} }
  tableSheet_().deleteRow(t.row);
  return { tables: allTables_() };
}
// 刪掉某人的回覆時，一併把他從各桌拿掉
function dropMember_(rid) {
  const s = tableSheet_();
  allTables_().forEach(t => {
    if (t.members.indexOf(rid) < 0) return;
    s.getRange(t.row, TCOL['成員'] + 1).setValue(t.members.filter(m => m !== rid).join(','));
  });
}
