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
  '角色', '猜中', '訊息', 'slots', '狀態', '確認日期', '確認時間', 'EventId', '確認城市', '活動', '想去想做', '連結', '最愛角色', '餐廳連結', '確認備註', '同行者', '編輯碼', '填寫快照', '更新時間'];
const COL = {}; HEAD.forEach((h, i) => COL[h] = i);
// 飯局（誰跟誰同一桌）。成員＝回覆 ID，用逗號分隔；顯示同桌 0/1；狀態：草稿／已通知
const SHEET_TABLE = '飯局';
const THEAD = ['飯局ID', '日期', '開始', '結束', '城市', '地點', '成員', '顯示同桌', '狀態', 'EventId', '備註', '地圖連結', '同行者', '連結碼', '出席', '已提醒'];
const TCOL = {}; THEAD.forEach((h, i) => TCOL[h] = i);
const TABLE_MAX = 6;
// 我的行程：一列＝某城市的一段可約日期（邀請卡會讀取這張表）
const SHEET_TRIP = '行程';
const TRHEAD = ['城市', '起', '迄', '時段', '幣別', '類型', '星期'];
const TRIP_MAX = 300;
// 設定分頁（簡單 key/value）：目前只有「開放天數」＝朋友只能預約未來幾天內的日期
const SHEET_SET = '設定';
const SET_OPEN_DAYS = '開放天數';
const OPEN_DAYS_DEFAULT = 60, OPEN_DAYS_MIN = 7, OPEN_DAYS_MAX = 400;
// 遊戲場次（首頁小遊戲玩完後送來的結果，後台「遊戲場次」分頁讀取）
const SHEET_GAME = '遊戲場次';
const GHEAD = ['場次ID', '時間', '活動', '玩法', '玩家1', '玩家2', '默契分', '同意展出', '同意研究', '回饋', '反應', 'CSV資料'];
const GAME_MAX = 2000;
// 生日（玩家勾選同意才送來；只有後台看得到，不進 CSV、不給對方看）
const SHEET_BDAY = '生日';
const BHEAD = ['暱稱', '生日', '太陽星座', '場次ID', '座位', '時間'];
const BDAY_MAX = 3000;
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
    confUrl: String(r[COL['餐廳連結']] || ''), confNote: String(r[COL['確認備註']] || ''), confComp: String(r[COL['同行者']] || ''),
    updatedAt: isDate_(r[COL['更新時間']]) ? Utilities.formatDate(r[COL['更新時間']], TZ, 'M/d HH:mm') : String(r[COL['更新時間']] || ''), hero: String(r[COL['最愛角色']] || ''), acts: String(r[COL['活動']] || ''), planText: String(r[COL['想去想做']] || ''), planLink: String(r[COL['連結']] || '')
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
  tripSheet_();
  settingsSheet_();
  sheet_(SHEET_GAME, GHEAD);
  sheet_(SHEET_BDAY, BHEAD);
  CalendarApp.getDefaultCalendar();
  Logger.log('完成。請繼續照 README 部署成網頁應用程式。');
}

/** 朋友送出（新增或更新）時，檢查並整理欄位。回傳 {error} 或 {v: 欄位物件} */
function cleanReply_(d) {
  const name = safe_(d.name, 40);
  if (!name) return { error: 'name' };
  const email = safe_(d.email, 100);
  if (email && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) return { error: 'email' };
  const slots = (Array.isArray(d.slots) ? d.slots : []).slice(0, 40).map(x => ({
    city: String(x.city || '').slice(0, 20), d: String(x.d || '').slice(0, 10),
    to: String(x.to || '').slice(0, 10), note: String(x.note || '').slice(0, 30),
    prop: x.prop ? 1 : 0, place: String(x.place || '').slice(0, 60)
  }));
  return { v: {
    '暱稱': name, '關係': safe_(d.relation, 60), '城市': safe_(d.city, 40),
    '可約時段': safe_((d.dates || []).join ? d.dates.join('\n') : d.dates, 600), '見面方式': safe_(d.format, 60),
    '想邀請': safe_((d.invitees || []).join ? d.invitees.join('、') : d.invitees, 300), 'Email': email, 'IG': safe_(d.ig, 60),
    '角色': safe_(d.role, 30), '猜中': safe_(d.guess, 20), '訊息': safe_(d.message, 2000), 'slots': JSON.stringify(slots),
    '活動': safe_((d.acts || []).join ? d.acts.slice(0, 4).join('、') : '', 60), '想去想做': safe_(d.planText, 200),
    '連結': safeLink_(d.planLink), '最愛角色': safe_(d.hero, 10), '填寫快照': safe_(d.snapshot, 20000)
  } };
}
const EDIT_BASE = 'https://imjingnee.github.io/realfriendzz/invite/?edit=';
function newEditCode_() { return Utilities.getUuid().replace(/-/g, '').slice(0, 16); }
/** 用編輯碼找到那一列；找不到就回 null（並稍微等一下，避免被亂猜） */
function findByToken_(token) {
  token = String(token || '');
  if (token.length >= 8) {
    const s = sheet_(SHEET_REPLY, HEAD);
    if (s.getMaxColumns() < HEAD.length) s.insertColumnsAfter(s.getMaxColumns(), HEAD.length - s.getMaxColumns());
    const n = s.getLastRow() - 1;
    if (n > 0) {
      const col = s.getRange(2, COL['編輯碼'] + 1, n, 1).getValues();
      for (let i = 0; i < col.length; i++) if (String(col[i][0]) === token) return { s: s, no: i + 2 };
    }
  }
  Utilities.sleep(500);
  return null;
}
function getMine_(d) {
  const f = findByToken_(d.token);
  if (!f) return { ok: false, error: 'notfound' };
  const row = f.s.getRange(f.no, 1, 1, HEAD.length).getValues()[0];
  return { ok: true, snapshot: String(row[COL['填寫快照']] || ''), name: String(row[COL['暱稱']]) };
}
function updateMine_(d) {
  const f = findByToken_(d.token);
  if (!f) return { ok: false, error: 'notfound' };
  const c = cleanReply_(d);
  if (c.error) return { ok: false, error: c.error };
  Object.keys(c.v).forEach(k => f.s.getRange(f.no, COL[k] + 1).setValue(c.v[k]));
  f.s.getRange(f.no, COL['更新時間'] + 1).setValue(new Date());
  SpreadsheetApp.flush();
  try { notify_(rowObj_(f.s.getRange(f.no, 1, 1, HEAD.length).getValues()[0], f.no), true); } catch (err) { console.error(err); }
  return { ok: true };
}

/* ---------- 朋友送出回覆（邀請卡網頁呼叫） ---------- */
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.action === 'rsvp') return json_(rsvp_(d));
    if (d.action === 'getMine') return json_(getMine_(d));
    if (d.action === 'updateMine') return json_(updateMine_(d));
    if (d.action === 'saveGame') return json_(saveGame_(d));
    if (d.action === 'saveBirthday') return json_(saveBirthday_(d));
    if (d.action === 'gameExtra') return json_(gameExtra_(d));
    if (d.action) return adminApi_(d);
    const s = sheet_(SHEET_REPLY, HEAD);
    if (s.getLastRow() > MAX_ROWS) return json_({ ok: false, error: 'full' });
    const c = cleanReply_(d);
    if (c.error) return json_({ ok: false, error: c.error });
    const v = c.v, id = Utilities.getUuid().slice(0, 8), token = newEditCode_();
    const row = [
      id, new Date(), v['暱稱'], v['關係'], v['城市'], v['可約時段'], v['見面方式'], v['想邀請'], v['Email'], v['IG'],
      v['角色'], v['猜中'], v['訊息'], v['slots'], '待安排', '', '', '', '', v['活動'], v['想去想做'], v['連結'], v['最愛角色'],
      '', '', '', token, v['填寫快照'], ''
    ];
    s.appendRow(row);
    SpreadsheetApp.flush();
    try { notify_(allRows_().pop(), false); } catch (err) { console.error(err); }
    if (v['Email']) {
      try {
        MailApp.sendEmail({
          to: v['Email'], subject: '謝謝你的回覆！',
          body: '嗨 ' + v['暱稱'] + '，謝謝你的回覆！\n\n之後想修改時間或資料，點這裡就好（不用重填，也不會多一筆）：\n' + EDIT_BASE + token + '\n\n這個連結只有你有，請不要轉給別人。'
        });
      } catch (err) { console.error(err); }
    }
    return json_({ ok: true, token: token });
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
      case 'notifyTable': data = notifyTable(d.key, d.id, d.o || {}); break;
      case 'cancelBooking': data = cancelBooking(d.key, d.id); break;
      case 'deleteRow': data = deleteRow(d.key, d.id); break;
      case 'listTables': data = listTables(d.key); break;
      case 'listTrips': data = listTrips(d.key); break;
      case 'saveTrips': data = saveTrips(d.key, d.rows); break;
      case 'previewTrips': data = previewTrips(d.key, d.rows, d.openDays); break;
      case 'getSettings': data = getSettings(d.key); break;
      case 'saveSettings': data = saveSettings(d.key, d.openDays); break;
      case 'saveTable': data = saveTable(d.key, d.t || {}); break;
      case 'deleteTable': data = deleteTable(d.key, d.id); break;
      case 'listGames': data = listGames_(); break;
      case 'deleteGame': data = deleteGame_(d.id); break;
      case 'listBirthdays': data = listBirthdays_(); break;
      case 'deleteBirthday': data = deleteBirthday_(d.sid, d.seat); break;
      default: throw new Error('不支援的操作');
    }
    return json_({ ok: true, data: data });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

function tablesOf_(rid) { try { return allTables_().filter(t => t.members.indexOf(rid) >= 0); } catch (e) { return []; } }
function notify_(r, isUpdate) {
  const me = Session.getEffectiveUser().getEmail();
  const all = allRows_();
  const miss = missing_();
  const lines = [
    isUpdate ? `${r.name} 剛剛更新了回覆！` : `${r.name} 剛剛填了見面邀請卡！`,
    isUpdate && (r.status === '已確認' || tablesOf_(r.id).length) ? `⚠ 注意：他${r.status === '已確認' ? '已經確認了行程' : ''}${tablesOf_(r.id).length ? '，也已經排進飯局' : ''}，請看看要不要調整。` : '', '',
    `關係：${r.relation}`, r.hero ? `最喜歡的小王子角色：${r.hero}` : '', `城市：${r.city}`, `可約時段：\n${r.dates}`, `見面方式：${r.format}`,
    r.invitees ? `想邀請：${r.invitees}` : '',
    (r.acts || r.planText) ? `想一起做：${[r.acts, r.planText].filter(Boolean).join('｜')}` : '', r.planLink ? `連結：${r.planLink}` : '', `聯絡：${[r.email, r.ig && 'IG ' + r.ig].filter(Boolean).join(' / ') || '（沒留）'}`,
    '', `目前已填 ${all.length} 人`,
    rosterNames_().length ? (miss.length ? `還沒填（${miss.length}）：${miss.join('、')}` : '名單上的人都填完了 🎉') : '（「名單」分頁還沒填，填了就能看到誰還沒填）',
    '', `到後台排時間：${adminUrl_()}`
  ].filter(x => x !== '');
  MailApp.sendEmail({ to: me, subject: isUpdate ? `【見面邀請（更新）】${r.name} 更新了回覆` : `【見面邀請】${r.name} 填好了（${all.length} 人）`, body: lines.join('\n') });
}

/* ---------- 後台頁面 ---------- */
function doGet(e) {
  if (e && e.parameter && e.parameter.trips) return json_(publicTrips_());
  if (e && e.parameter && e.parameter.t) return json_(publicTable_(e.parameter.t));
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

/** o = {date:'2026-12-11', start:'12:00', end:'14:00', place, mapUrl, note, force}  地點必填；信件用固定格式 */
const WD_ = ['日', '一', '二', '三', '四', '五', '六'];
function dayLabel_(ds) {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(ds);
  if (!m) return ds;
  const d = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  return Number(m[2]) + '/' + Number(m[3]) + '（' + WD_[d.getDay()] + '）';
}
function confirmText_(o, extra) {
  const lines = ['【見面確認】', '日期：' + dayLabel_(o.date), '時間：' + o.start + '–' + o.end, '地點：' + o.place];
  if (o.mapUrl) lines.push('地圖：' + o.mapUrl);
  if (extra) lines.push(extra);
  if (o.note) lines.push('備註：' + o.note);
  return lines.join('\n');
}
function cleanConfirm_(o) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(o.date) || !/^\d{2}:\d{2}$/.test(o.start) || !/^\d{2}:\d{2}$/.test(o.end))
    throw new Error('日期或時間格式不對');
  const c = { date: o.date, start: o.start, end: o.end, place: safe_(o.place, 80), mapUrl: safeLink_(o.mapUrl), note: safe_(o.note, 100), comp: safe_(o.companions, 100) };
  if (!c.place) throw new Error('請填地點');
  if (String(o.mapUrl || '').trim() && !c.mapUrl) throw new Error('地圖連結要是 http 或 https 開頭的網址');
  c.s = new Date(c.date + 'T' + c.start + ':00+08:00');
  c.e = new Date(c.date + 'T' + c.end + ':00+08:00');
  if (!(c.e > c.s)) throw new Error('結束時間要比開始時間晚');
  return c;
}
function calDesc_(c, more) {
  return [c.note && ('備註：' + c.note), c.mapUrl && ('地圖：' + c.mapUrl)].concat(more || []).filter(Boolean).join('\n');
}
function confirmBooking(key, id, o) {
  auth_(key);
  const c = cleanConfirm_(o);
  const f = findRow_(id);
  const r = rowObj_(f.s.getRange(f.no, 1, 1, HEAD.length).getValues()[0], f.no);
  const cal = CalendarApp.getDefaultCalendar();
  if (!o.force) {
    const clash = cal.getEvents(c.s, c.e).filter(ev => ev.getId() !== r.eventId).map(ev => ev.getTitle());
    if (clash.length) return { conflict: clash };
  }
  if (r.eventId) { try { const old = cal.getEventById(r.eventId); if (old) old.deleteEvent(); } catch (e) {} }
  const ev = cal.createEvent('見面：' + r.name, c.s, c.e, {
    location: c.place,
    description: calDesc_(c, ['關係：' + r.relation, r.email && ('Email：' + r.email), r.ig && ('IG：' + r.ig)])
  });
  f.s.getRange(f.no, COL['狀態'] + 1, 1, 5).setValues([['已確認', c.date, c.start + '–' + c.end, ev.getId(), c.place]]);
  f.s.getRange(f.no, COL['餐廳連結'] + 1, 1, 3).setValues([[c.mapUrl, c.note, c.comp]]);
  const text = confirmText_(c, c.comp ? '同行者：' + c.comp : '');
  let mailed = false;
  if (r.email) { sendConfirm_(r.email, c, text, ev.getId()); mailed = true; }
  return { ok: true, mailed: mailed, text: text, rows: allRows_() };
}

/** 飯局一次通知：每桌建一個日曆活動，有 Email 的人各寄一封，沒有的回傳文字讓你自己傳 */
function sameTime_(t, c) { return t.date === c.date && t.start === c.start && t.end === c.end; }
function notifyTable(key, id, o) {
  auth_(key);
  const c = cleanConfirm_(o);
  const t = allTables_().filter(x => x.id === String(id))[0];
  if (!t) throw new Error('找不到這個飯局');
  if (!t.members.length) throw new Error('這桌還沒有人');
  const rows = {}; allRows_().forEach(r => rows[r.id] = r);
  const mem = t.members.map(m => rows[m]).filter(Boolean);
  if (!mem.length) throw new Error('這桌的人都已被刪除');
  const clash = allTables_().filter(x => x.id !== t.id && x.date === c.date && toMin_(x.start) < toMin_(c.end) && toMin_(c.start) < toMin_(x.end) && x.members.some(m => t.members.indexOf(m) >= 0));
  if (clash.length) throw new Error('有人已經被排進同時段的另一桌了');
  const cal = CalendarApp.getDefaultCalendar();
  if (!o.force) {
    const cl = cal.getEvents(c.s, c.e).filter(ev => ev.getId() !== t.eventId).map(ev => ev.getTitle());
    if (cl.length) return { conflict: cl };
  }
  if (t.eventId) { try { const old = cal.getEventById(t.eventId); if (old) old.deleteEvent(); } catch (e) {} }
  const ev = cal.createEvent('見面：飯局（' + mem.length + ' 位）', c.s, c.e, {
    location: c.place, description: calDesc_(c, ['成員：' + mem.map(r => r.name).join('、')])
  });
  const show = o.showMates ? 1 : 0;
  const extraNames = c.comp.split(/[、,，]/).map(x => x.trim()).filter(Boolean);
  let mailed = 0; const manual = [];
  mem.forEach(r => {
    const others = mem.filter(x => x.id !== r.id).map(x => x.name).concat(extraNames);
    const extra = show ? (others.length ? '同行者：' + others.join('、') : '') : '共 ' + (mem.length + extraNames.length) + ' 位朋友';
    const text = confirmText_(c, extra);
    if (r.email) { sendConfirm_(r.email, c, text, ev.getId()); mailed++; }
    else manual.push({ name: r.name, ig: r.ig, text: text });
  });
  const s = tableSheet_();
  s.getRange(t.row, 1, 1, THEAD.length).setValues([[t.id, c.date, c.start, c.end, t.city, c.place, t.members.join(','), show, '已通知', ev.getId(), c.note, c.mapUrl, c.comp, t.token || newToken_(), JSON.stringify(sameTime_(t, c) ? t.rsvp : {}), t.reminded]]);
  return { ok: true, mailed: mailed, manual: manual, tables: allTables_() };
}

/* ---------- 活動前一天自動提醒 ----------
 * 每天早上由「時間觸發器」執行 sendReminders：找出「明天」的已通知飯局，
 * 有 Email 的人各寄一封提醒（說明是自動寄出的），已回「臨時不行」的人不寄。
 * 沒有 Email 的人寄不到，會列在寄給你自己的摘要信裡，請你自己傳。
 * 「已提醒」欄記錄這桌提醒過哪個日期＋開始時間，同一場不會重複寄；改了時間會重新提醒。
 * 第一次請在編輯器手動執行一次 installReminderTrigger（只需要一次）；想先看會寄給誰，執行 previewReminders（只看紀錄、不寄信）。 */
const REMIND_HOUR = 9;
function tomorrow_() { return Utilities.formatDate(new Date(Date.now() + 86400000), TZ, 'yyyy-MM-dd'); }
function remindKey_(t) { return t.date + ' ' + t.start; }
function remindPlan_(day) {
  const rows = {}; allRows_().forEach(r => rows[r.id] = r);
  return allTables_().filter(t => t.status === '已通知' && t.date === day && t.reminded !== remindKey_(t)).map(t => {
    const mem = t.members.map(m => rows[m]).filter(Boolean);
    const out = mem.filter(r => t.rsvp[r.id] && t.rsvp[r.id].a === 'no');
    const go = mem.filter(r => out.indexOf(r) < 0);
    return { t: t, mem: mem, send: go.filter(r => r.email), manual: go.filter(r => !r.email), out: out };
  });
}
function remindText_(t, mem, r) {
  const extra = t.comp.split(/[、,，]/).map(x => x.trim()).filter(Boolean);
  const others = mem.filter(x => x.id !== r.id).map(x => x.name).concat(extra);
  const lines = ['【明天見面提醒】', '日期：' + dayLabel_(t.date), '時間：' + t.start + '–' + t.end, '地點：' + t.place];
  if (t.mapUrl) lines.push('地圖：' + t.mapUrl);
  if (t.showMates && others.length) lines.push('同行者：' + others.join('、'));
  if (t.note) lines.push('備註：' + t.note);
  lines.push('', '（這是系統依你之前確認的行程自動寄出的提醒。如果臨時不能來，請直接跟我說一聲。）');
  return lines.join('\n');
}
function sendReminders() {
  const plan = remindPlan_(tomorrow_());
  if (!plan.length) return;
  const report = [], htmlParts = [], todo = [];
  plan.forEach(p => {
    const failed = [];
    p.send.forEach(r => {
      try {
        const text = remindText_(p.t, p.mem, r);
        MailApp.sendEmail({ to: r.email, subject: '【明天見面提醒】' + dayLabel_(p.t.date) + ' ' + p.t.start, body: text, htmlBody: '<div style="font-family:sans-serif;line-height:1.7;color:#3A2A18">' + htmlEsc_(text).replace(/\n/g, '<br>') + '</div>' });
      } catch (e) { failed.push(r.name); console.error(e); }
    });
    // 一律標記已提醒（隔天就不是「明天」了，不會重試）；寄失敗的人會列在摘要信，請你自己傳
    tableSheet_().getRange(p.t.row, TCOL['已提醒'] + 1).setValue(remindKey_(p.t));
    p.manual.concat(p.send.filter(r => failed.indexOf(r.name) >= 0)).forEach(r => todo.push({ r: r, text: remindText_(p.t, p.mem, r) }));
    report.push(dayLabel_(p.t.date) + ' ' + p.t.start + ' ' + p.t.place + '\n  已寄：' + (p.send.length - failed.length) + ' 封' +
      (failed.length ? '\n  寄失敗（請你自己傳）：' + failed.join('、') : '') +
      (p.manual.length ? '\n  沒有 Email，請你自己傳：' + p.manual.map(r => r.name + (r.ig ? '（IG ' + r.ig + '）' : '')).join('、') : '') +
      (p.out.length ? '\n  已回不來，沒寄：' + p.out.map(r => r.name).join('、') : ''));
  });
  const me = Session.getEffectiveUser().getEmail();
  const plain = report.join('\n\n') + (todo.length ? '\n\n===== 請你自己傳給這些人 =====\n' + todo.map(x => '\n【' + x.r.name + (x.r.ig ? '｜IG ' + x.r.ig : '') + '】\n' + x.text).join('\n') : '') + '\n\n後台：' + adminUrl_();
  const html = '<div style="font-family:sans-serif;line-height:1.7;color:#3A2A18">' + htmlEsc_(report.join('\n\n')).replace(/\n/g, '<br>') +
    (todo.length ? '<h3>請你自己傳給這些人（點一下訊息框、全選後複製貼上）</h3>' + todo.map(x =>
      '<p style="margin:14px 0 4px"><b>' + htmlEsc_(x.r.name) + '</b>' + (x.r.ig ? '　<a href="https://www.instagram.com/' + encodeURIComponent(x.r.ig.replace(/^@/, '')) + '/">開 IG</a>' : '') + '</p>' +
      '<div style="background:#FFF6E5;border:1px solid #E2CFA8;border-radius:8px;padding:12px;white-space:pre-wrap;-webkit-user-select:all;user-select:all">' + htmlEsc_(x.text) + '</div>').join('') : '') +
    '<p><a href="' + htmlEsc_(adminUrl_()) + '">開啟後台</a></p></div>';
  MailApp.sendEmail({ to: me, subject: '【飯局】明天見面提醒已處理' + (todo.length ? '（有 ' + todo.length + ' 位要你自己傳）' : ''), body: plain, htmlBody: html });
}
/** 只在紀錄裡列出明天會提醒誰，不寄任何信 */
function previewReminders() {
  remindPlan_(tomorrow_()).forEach(p => Logger.log(p.t.date + ' ' + p.t.start + ' ' + p.t.place + ' → 寄：' + p.send.map(r => r.name).join('、') + '｜手動：' + p.manual.map(r => r.name).join('、') + '｜不寄（臨時不行）：' + p.out.map(r => r.name).join('、')));
  Logger.log('預覽完成（沒有寄信）');
}
function installReminderTrigger() {
  ScriptApp.getProjectTriggers().filter(x => x.getHandlerFunction() === 'sendReminders').forEach(x => ScriptApp.deleteTrigger(x));
  ScriptApp.newTrigger('sendReminders').timeBased().everyDays(1).atHour(REMIND_HOUR).inTimezone(TZ).create();
  Logger.log('已設定：每天 ' + REMIND_HOUR + ' 點左右自動檢查，有「明天」的飯局就寄提醒。');
}

/* ---------- 確認信：固定格式，附「加入 Google 日曆」按鈕與 .ics 附件 ---------- */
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
function sendConfirm_(to, c, text, uid) {
  const title = '我們見面！';
  const detail = calDesc_(c);
  const link = gcalUrl_(title, c.s, c.e, c.place, detail);
  const html = '<div style="font-family:sans-serif;line-height:1.7;color:#3A2A18">' +
    htmlEsc_(text).replace(/\n/g, '<br>') +
    '<p style="margin:20px 0"><a href="' + htmlEsc_(link) + '" style="background:#3A2A18;color:#fff;text-decoration:none;padding:10px 18px;border-radius:8px;display:inline-block">📅 加入我的 Google 行事曆</a></p>' +
    '<p style="font-size:13px;color:#6B5638">用 Apple、Outlook 等其他行事曆的話，請開啟附件 meeting.ics。</p></div>';
  MailApp.sendEmail({
    to: to, subject: '【見面確認】' + dayLabel_(c.date),
    body: text + '\n\n加入 Google 日曆：' + link,
    htmlBody: html, attachments: [icsBlob_(uid, title, c.s, c.e, c.place, detail)]
  });
}

function cancelBooking(key, id) {
  auth_(key);
  const f = findRow_(id);
  const r = rowObj_(f.s.getRange(f.no, 1, 1, HEAD.length).getValues()[0], f.no);
  if (r.eventId) { try { const ev = CalendarApp.getDefaultCalendar().getEventById(r.eventId); if (ev) ev.deleteEvent(); } catch (e) {} }
  f.s.getRange(f.no, COL['狀態'] + 1, 1, 5).setValues([['待安排', '', '', '', '']]);
  f.s.getRange(f.no, COL['餐廳連結'] + 1, 1, 3).setValues([['', '', '']]);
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
  if (s.getMaxColumns() < THEAD.length) s.insertColumnsAfter(s.getMaxColumns(), THEAD.length - s.getMaxColumns()); // 舊試算表補欄位
  if (s.getRange(1, THEAD.length).getValue() !== THEAD[THEAD.length - 1]) s.getRange(1, 1, 1, THEAD.length).setValues([THEAD]);
  if (s.getRange(2, TCOL['日期'] + 1).getNumberFormat() !== '@') s.getRange(2, TCOL['日期'] + 1, MAX_ROWS, 3).setNumberFormat('@');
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
    note: String(r[TCOL['備註']] || ''), mapUrl: String(r[TCOL['地圖連結']] || ''), comp: String(r[TCOL['同行者']] || ''), token: String(r[TCOL['連結碼']] || ''), rsvp: parseJson_(r[TCOL['出席']]), reminded: String(r[TCOL['已提醒']] || '')
  };
}
function parseJson_(v) {
  try { const o = JSON.parse(String(v || '{}')); return (o && typeof o === 'object') ? o : {}; } catch (e) { return {}; }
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
    old ? old.status : '草稿', old ? old.eventId : '', safe_(t.note, 300), safeLink_(t.mapUrl), old ? old.comp : '', (old && old.token) || newToken_(),
    JSON.stringify(old && old.date === t.date && old.start === t.start && old.end === t.end ? old.rsvp : {}) // 改了日期時間就清掉大家的回覆
  ];
  if (old) s.getRange(old.row, 1, 1, THEAD.length).setValues([row]);
  else s.appendRow(row);
  return { tables: allTables_() };
}
// 專屬連結碼：32 位隨機字串，連結本身就是憑證（猜不到）
function newToken_() {
  return (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '').slice(0, 40);
}
/** 朋友打開專屬連結時看到的資料：只有日期時間地點，預設不含任何人的名字 */
function publicTable_(token) {
  token = String(token || '');
  if (token.length < 30) return { ok: false, error: 'notfound' };
  const t = allTables_().filter(x => x.token === token)[0];
  if (!t) return { ok: false, error: 'notfound' };
  const rows = {}; allRows_().forEach(r => rows[r.id] = r.name);
  const names = t.members.map(m => rows[m]).filter(Boolean);
  const extra = t.comp.split(/[、,，]/).map(x => x.trim()).filter(Boolean);
  return { ok: true, data: {
    date: t.date, start: t.start, end: t.end, place: t.place, city: t.city, mapUrl: t.mapUrl, note: t.note,
    ready: !!(t.date && t.start && t.end && t.place),
    count: names.length + extra.length,
    mates: t.showMates ? names.concat(extra) : null
  } };
}
/** 朋友在專屬連結頁按「我會到／我臨時不行」。靠暱稱對到這桌的成員；只回傳成功與否，不透露其他人 */
function rsvp_(d) {
  const token = String(d.t || '');
  if (token.length < 30) return { ok: false, error: 'notfound' };
  const ans = d.answer === 'yes' ? 'yes' : d.answer === 'no' ? 'no' : '';
  if (!ans) return { ok: false, error: 'bad' };
  const nm = norm_(safe_(d.name, 40));
  if (!nm) return { ok: false, error: 'noname' };
  const t = allTables_().filter(x => x.token === token)[0];
  if (!t) return { ok: false, error: 'notfound' };
  const rows = {}; allRows_().forEach(r => rows[r.id] = r.name);
  const hit = t.members.filter(m => rows[m] && norm_(rows[m]) === nm);
  if (hit.length !== 1) return { ok: false, error: 'nomatch' };
  t.rsvp[hit[0]] = { a: ans, at: Date.now() };
  tableSheet_().getRange(t.row, TCOL['出席'] + 1).setValue(JSON.stringify(t.rsvp));
  if (ans === 'no') {
    try {
      MailApp.sendEmail(Session.getEffectiveUser().getEmail(), '【飯局】' + rows[hit[0]] + ' 臨時不行',
        rows[hit[0]] + ' 在專屬連結回覆「我臨時不行」。\n飯局：' + dayLabel_(t.date) + ' ' + t.start + '–' + t.end + ' ' + t.place + '\n\n後台：' + adminUrl_());
    } catch (e) { console.error(e); }
  }
  return { ok: true, answer: ans };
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


/* ---------- 我的行程：後台維護，邀請卡公開讀取（只輸出這一張表）----------
 * 三種列：區間（類型空或「區間」）／每週（固定星期）／不開放（扣掉某些日子或時段）。
 * 對外輸出格式不變，由 expandTrips_ 在伺服器端把規則展開成「城市×日期→時段」。 */
const DAYS_ = ['日', '一', '二', '三', '四', '五', '六'];
const TYPE_LABEL = { range: '', weekly: '每週', block: '不開放' };
const TRIP_RUN_MAX = 60;    // 合併連續日期時，一段最多 60 天（邀請卡一段最多讀 62 天）
function tripSheet_() {
  const s = sheet_(SHEET_TRIP, TRHEAD);
  if (s.getMaxColumns() < TRHEAD.length) s.insertColumnsAfter(s.getMaxColumns(), TRHEAD.length - s.getMaxColumns()); // 舊試算表補欄位
  if (s.getRange(1, TRHEAD.length).getValue() !== TRHEAD[TRHEAD.length - 1]) s.getRange(1, 1, 1, TRHEAD.length).setValues([TRHEAD]);
  // 日期欄一律當純文字，避免被轉成日期格式
  if (s.getRange(2, 2).getNumberFormat() !== '@') s.getRange(2, 2, TRIP_MAX + 20, 2).setNumberFormat('@');
  return s;
}
function daysArr_(v) {
  const t = Array.isArray(v) ? v.join('') : String(v || '');
  return DAYS_.filter(d => t.indexOf(d) >= 0);
}
function typeOf_(label) {
  label = String(label || '').trim();
  return label === '每週' ? 'weekly' : label === '不開放' ? 'block' : 'range';
}
function tripRows_() {
  const s = tripSheet_();
  const n = s.getLastRow() - 1;
  if (n < 1) return [];
  return s.getRange(2, 1, n, TRHEAD.length).getValues().map((r, i) => ({
    n: i + 2, city: String(r[0] || '').trim(), from: fmtDate_(r[1]), to: fmtDate_(r[2]),
    note: String(r[3] || '').trim(), cur: String(r[4] || '').trim(),
    type: typeOf_(r[5]), days: daysArr_(r[6])
  })).filter(r => r.type === 'block' ? r.from : r.type === 'weekly' ? (r.city && r.days.length) : (r.city && r.from));
}
function listTrips(key) {
  auth_(key);
  return { rows: tripRows_() };
}
/** 檢查並整理後台送來的列；任何一列有問題就整批丟錯（不寫入） */
function normTrips_(rows) {
  if (!Array.isArray(rows)) throw new Error('資料格式不對');
  if (rows.length > TRIP_MAX) throw new Error('最多 ' + TRIP_MAX + ' 列');
  const re = /^\d{4}-\d{2}-\d{2}$/;
  return rows.map((r, i) => {
    const at = '第 ' + (i + 1) + ' 列';
    const type = ['range', 'weekly', 'block'].indexOf(r.type) >= 0 ? r.type : 'range';
    const city = safe_(r.city, 20), from = String(r.from || ''), to = String(r.to || ''), cur = String(r.cur || '');
    const days = daysArr_(r.days);
    if (type !== 'block' && !city) throw new Error(at + '沒有城市');
    if (type === 'weekly' && !days.length) throw new Error(at + '請至少選一個星期');
    if (type !== 'weekly' && !re.test(from)) throw new Error(at + (type === 'block' ? '要填「起」的日期' : '的起始日期格式不對'));
    if (type === 'weekly' && from && !re.test(from)) throw new Error(at + '的起始日期格式不對');
    if (to && (!re.test(to) || (from && to < from))) throw new Error(at + '的結束日期不對');
    if (['', 'MY', 'TW', 'SG'].indexOf(cur) < 0) throw new Error(at + '的幣別不對');
    return { type: type, city: city, from: from, to: to, note: safe_(r.note, 30), cur: type === 'block' ? '' : cur, days: type === 'weekly' ? days : [] };
  });
}
/** rows = [{type, city, from, to, note, cur, days}]，整張覆蓋 */
function saveTrips(key, rows) {
  auth_(key);
  const out = normTrips_(rows).map(r => [r.city, r.from, r.to, r.note, r.cur, TYPE_LABEL[r.type], r.days.join('、')]);
  const s = tripSheet_();
  const n = s.getLastRow() - 1;
  if (n > 0) s.getRange(2, 1, n, TRHEAD.length).clearContent();
  if (out.length) s.getRange(2, 1, out.length, TRHEAD.length).setValues(out);
  SpreadsheetApp.flush();
  return { rows: tripRows_() };
}
/** 預覽：用還沒儲存的列，算出邀請卡「實際會看到」的行程（跟公開輸出用同一段程式） */
function previewTrips(key, rows, openDays) {
  auth_(key);
  const days = (openDays === undefined || openDays === null || openDays === '') ? undefined : checkOpenDays_(openDays);
  return { trips: expandTrips_(normTrips_(rows), undefined, days) };
}
/* ---------- 設定：朋友只能預約未來幾天（每天自動往後滾動）---------- */
function settingsSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(SHEET_SET);
  if (!s) {
    s = ss.insertSheet(SHEET_SET);
    s.getRange(1, 1, 1, 2).setValues([['項目', '值']]);
    s.getRange(2, 1, 1, 2).setValues([[SET_OPEN_DAYS, OPEN_DAYS_DEFAULT]]);
  }
  return s;
}
/** 讀取開放天數：沒有設定分頁、空、不是數字、小於 7（含 0）→ 預設 60；大於 400 → 400 */
function getOpenDays_() {
  const s = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_SET);
  if (!s) return OPEN_DAYS_DEFAULT;
  const n = s.getLastRow() - 1;
  if (n < 1) return OPEN_DAYS_DEFAULT;
  const rows = s.getRange(2, 1, n, 2).getValues();
  for (let i = 0; i < rows.length; i++) {
    if (String(rows[i][0]).trim() !== SET_OPEN_DAYS) continue;
    const v = Number(String(rows[i][1]).trim());
    if (!isFinite(v) || String(rows[i][1]).trim() === '' || v < OPEN_DAYS_MIN) return OPEN_DAYS_DEFAULT;
    return Math.min(OPEN_DAYS_MAX, Math.floor(v));
  }
  return OPEN_DAYS_DEFAULT;
}
function checkOpenDays_(v) {
  const n = Number(v);
  if (!isFinite(n) || n !== Math.floor(n) || n < OPEN_DAYS_MIN || n > OPEN_DAYS_MAX)
    throw new Error('開放天數請填 ' + OPEN_DAYS_MIN + ' 到 ' + OPEN_DAYS_MAX + ' 之間的整數（想盡量多開放就填 ' + OPEN_DAYS_MAX + '）');
  return n;
}
function getSettings(key) {
  auth_(key);
  return { openDays: getOpenDays_() };
}
function saveSettings(key, openDays) {
  auth_(key);
  const n = checkOpenDays_(openDays);   // 不合法就丟錯，不會動到舊值
  const s = settingsSheet_();
  const last = s.getLastRow();
  const rows = last > 1 ? s.getRange(2, 1, last - 1, 2).getValues() : [];
  let at = 0;
  for (let i = 0; i < rows.length; i++) if (String(rows[i][0]).trim() === SET_OPEN_DAYS) { at = i + 2; break; }
  if (at) s.getRange(at, 2).setValue(n); else s.appendRow([SET_OPEN_DAYS, n]);
  SpreadsheetApp.flush();
  return { openDays: getOpenDays_() };
}
function dateAdd_(ds, n) {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(ds);
  const d = new Date(Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3]) + n));
  return d.getUTCFullYear() + '-' + ('0' + (d.getUTCMonth() + 1)).slice(-2) + '-' + ('0' + d.getUTCDate()).slice(-2);
}
function dow_(ds) {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(ds);
  return new Date(Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3]))).getUTCDay();
}
/** 時段字串 → 三個時段的集合（規則同邀請卡：含「早」「午」「晚」字樣；都沒有＝全天） */
function periods_(note) {
  const n = String(note || ''), o = [];
  if (/早/.test(n)) o.push('早');
  if (/午/.test(n)) o.push('午');
  if (/晚/.test(n)) o.push('晚');
  return o.length ? o : ['早', '午', '晚'];
}
function eachDate_(from, to, lo, hi) {
  const a = from > lo ? from : lo;
  let b = to || from; if (b > hi) b = hi;
  const out = [];
  for (let d = a, k = 0; d <= b && k < 500; d = dateAdd_(d, 1), k++) out.push(d);
  return out;
}
/** 規則 → [{city, cur, when:[{d,to?,note}]}]；只展開「今天起 N 天」（N＝設定的開放天數，每天重算＝自動滾動），過期不輸出 */
function expandTrips_(rows, today, openDays) {
  today = today || Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  const horizon = dateAdd_(today, (openDays || getOpenDays_()) - 1);
  const cities = [], curOf = {};
  rows.forEach(r => {
    if (r.type === 'block' || !r.city) return;
    if (cities.indexOf(r.city) < 0) cities.push(r.city);
    if (r.cur && !curOf[r.city]) curOf[r.city] = r.cur;
  });
  const blocks = rows.filter(r => r.type === 'block');
  const out = [];
  cities.forEach(city => {
    const open = {};   // 日期 → {早:1,午:1,晚:1}
    rows.forEach(r => {
      if (r.city !== city || r.type === 'block') return;
      if (r.type === 'weekly') {
        const start = r.from || today;
        const end = r.to || horizon;
        eachDate_(start, end, today, horizon).forEach(d => {
          if (r.days.indexOf(DAYS_[dow_(d)]) < 0) return;
          const o = open[d] = open[d] || {};
          periods_(r.note).forEach(p => o[p] = 1);
        });
      } else {
        eachDate_(r.from, r.to, today, horizon).forEach(d => {
          const o = open[d] = open[d] || {};
          periods_(r.note).forEach(p => o[p] = 1);
        });
      }
    });
    blocks.forEach(b => {
      if (b.city && b.city !== city) return;
      eachDate_(b.from, b.to, today, horizon).forEach(d => {
        if (!open[d]) return;
        periods_(b.note).forEach(p => delete open[d][p]);
      });
    });
    const days = Object.keys(open).sort().map(d => ({ d: d, note: ['早', '午', '晚'].filter(p => open[d][p]).join('、') })).filter(x => x.note);
    const when = [];
    days.forEach(x => {
      const note = x.note === '早、午、晚' ? '' : x.note;
      const last = when[when.length - 1];
      const lastEnd = last && (last.to || last.d);
      const len = last ? (Date.parse(x.d) - Date.parse(last.d)) / 86400000 + 1 : 0;
      if (last && last.note === note && dateAdd_(lastEnd, 1) === x.d && len <= TRIP_RUN_MAX) last.to = x.d;
      else when.push({ d: x.d, note: note });
    });
    if (when.length) out.push({ city: city, cur: curOf[city] || '', when: when });
  });
  return out;
}
/** 邀請卡讀取：格式不變，只含這張表的資料 */
function publicTrips_() {
  return { ok: true, trips: expandTrips_(tripRows_()) };
}


/* ---------- 遊戲場次（小遊戲玩完送來；公開寫入、後台才能讀） ---------- */
function gameSheet_() { return sheet_(SHEET_GAME, GHEAD); }
function gameRowNo_(s, sid) {
  const n = s.getLastRow();
  if (n < 2) return 0;
  const ids = s.getRange(2, 1, n - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === sid) return i + 2;
  return 0;
}
function saveGame_(d) {
  const sid = safe_(d.sid, 40);
  if (!/^\d{5}-\d+$/.test(sid)) return { ok: false, error: 'bad' };
  const csv = JSON.stringify({ h: d.csv && d.csv.h, r: d.csv && d.csv.rows });
  if (csv.length > 40000) return { ok: false, error: 'big' };
  const s = gameSheet_();
  const names = (d.names || []).map(function (x) { return safe_(x, 40); });
  const yn = function (a) { return (a || []).map(function (x) { return x ? '是' : '否'; }).join('／'); };
  const row = [sid, new Date(Number(d.ts) || Date.now()), safe_(d.event, 60), d.mode === 'online' ? '線上' : '線下',
    names[0] || '', names[1] || '', Number(d.score) || 0, yn(d.consent), yn(d.research), '', '', csv];
  const no = gameRowNo_(s, sid);
  if (no) {
    // 重複送出（兩位玩家各送一次）：只更新結果，保留已收到的回饋與反應
    s.getRange(no, 2, 1, 8).setValues([row.slice(1, 9)]);
    s.getRange(no, 12).setValue(csv);
  } else {
    if (s.getLastRow() > GAME_MAX) return { ok: false, error: 'full' };
    s.appendRow(row);
  }
  return { ok: true };
}
function gameExtra_(d) {
  const sid = safe_(d.sid, 40), seat = Number(d.seat) === 1 ? '1' : '0';
  const s = gameSheet_(), no = gameRowNo_(s, sid);
  if (!no) return { ok: false, error: 'none' };
  let col, val;
  if (d.kind === 'fb') {
    col = 10; val = { len: safe_(d.data && d.data.len, 20), fun: safe_(d.data && d.data.fun, 20) };
  } else if (d.kind === 'rx') {
    col = 11; val = {};
    const src = d.data || {};
    Object.keys(src).slice(0, 40).forEach(function (k) {
      const v = src[k] || {};
      val[safe_(k, 20)] = { e: safe_(v.e, 8), t: safe_(v.t, 80) };
    });
  } else return { ok: false, error: 'bad' };
  const cell = s.getRange(no, col);
  let cur = {};
  try { cur = JSON.parse(cell.getValue() || '{}') || {}; } catch (e) { cur = {}; }
  cur[seat] = val;
  cell.setValue(JSON.stringify(cur));
  return { ok: true };
}
function listGames_() {
  const s = gameSheet_(), n = s.getLastRow();
  if (n < 2) return { rows: [] };
  const vals = s.getRange(2, 1, n - 1, GHEAD.length).getValues();
  const j = function (t) { try { return JSON.parse(t || '{}') || {}; } catch (e) { return {}; } };
  return {
    rows: vals.map(function (r) {
      const c = j(r[11]);
      return { id: String(r[0]), ts: r[1] instanceof Date ? r[1].getTime() : 0, event: r[2], mode: r[3], a: r[4], b: r[5],
        score: r[6], consent: r[7], research: r[8], fb: j(r[9]), rx: j(r[10]), h: c.h || [], r: c.r || [] };
    }).reverse()
  };
}
function deleteGame_(id) {
  const s = gameSheet_(), no = gameRowNo_(s, safe_(id, 40));
  if (no) s.deleteRow(no);
  return listGames_();
}

/* ---------- 生日（玩家勾選同意才送來；公開寫入、後台才能讀） ---------- */
function bdaySheet_() { return sheet_(SHEET_BDAY, BHEAD); }
function bdayRowNo_(s, sid, seat) {
  const n = s.getLastRow();
  if (n < 2) return 0;
  const v = s.getRange(2, 4, n - 1, 2).getValues();
  for (let i = 0; i < v.length; i++) if (String(v[i][0]) === sid && String(v[i][1]) === seat) return i + 2;
  return 0;
}
function saveBirthday_(d) {
  const sid = safe_(d.sid, 40);
  if (!/^\d{5}-\d+$/.test(sid)) return { ok: false, error: 'bad' };
  const bd = String(d.birthday || '');
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(bd);
  if (!m || Number(m[1]) < 1900 || Number(m[1]) > new Date().getFullYear() || Number(m[2]) < 1 || Number(m[2]) > 12 || Number(m[3]) < 1 || Number(m[3]) > 31) return { ok: false, error: 'bad' };
  const seat = Number(d.seat) === 1 ? '1' : '0';
  const s = bdaySheet_();
  // 存成文字，避免試算表把它變成日期格式而位移
  const row = [safe_(d.name, 40), "'" + bd, safe_(d.sign, 20), sid, seat, new Date()];
  const no = bdayRowNo_(s, sid, seat);
  if (no) {
    s.getRange(no, 1, 1, 6).setValues([row]);
  } else {
    if (s.getLastRow() > BDAY_MAX) return { ok: false, error: 'full' };
    s.appendRow(row);
  }
  return { ok: true };
}
function listBirthdays_() {
  const s = bdaySheet_(), n = s.getLastRow();
  if (n < 2) return { rows: [] };
  const vals = s.getRange(2, 1, n - 1, BHEAD.length).getValues();
  return {
    rows: vals.map(function (r) {
      return { name: String(r[0]), birthday: String(r[1]).replace(/^'/, ''), sign: String(r[2]), sid: String(r[3]), seat: String(r[4]) };
    }).filter(function (x) { return /^\d{4}-\d{2}-\d{2}$/.test(x.birthday); })
  };
}
function deleteBirthday_(sid, seat) {
  const s = bdaySheet_(), no = bdayRowNo_(s, safe_(sid, 40), Number(seat) === 1 ? '1' : '0');
  if (no) s.deleteRow(no);
  return listBirthdays_();
}
