/* =========================================================
   AGAVE Bar · ระบบเก็บออเดอร์ผ่าน Google Sheets
   วางโค้ดนี้ใน Extensions → Apps Script ของ Google Sheet
   แล้ว Deploy เป็น Web App (ดูขั้นตอนใน README.md)
   ========================================================= */

// รหัสร้าน: ใช้ตอนกดปุ่มฝั่งร้าน (รับออเดอร์ / เรียกลูกค้า / ลบ / ล้างข้อมูล)
// เปลี่ยนเป็นรหัสของคุณเองก่อน Deploy
const SHOP_PIN = '1212';

// Web Push: Project ID ของ Firebase (Project settings > General) · เว้นว่าง = ไม่ส่งแจ้งเตือน
const FIREBASE_PROJECT_ID = 'agave-bar-push';
const SITE_URL = 'https://kittanasan.github.io/agave-bar/';

const TZ = 'Asia/Bangkok';
const ORDER_SHEET = 'Orders';
const CALL_SHEET = 'Calls';
const ORDER_COLS = ['id', 'code', 'queue', 'name', 'note', 'itemsText', 'status',
  'createdTime', 'createdAt', 'startedAt', 'readyAt', 'servedAt', 'calledAt', 'items'];
const CALL_COLS = ['id', 'orderId', 'name', 'code', 'at', 'time'];
const PUSH_SHEET = 'Push';
const PUSH_COLS = ['orderId', 'token', 'time', 'lastResult'];
const STATUSES = ['new', 'making', 'ready', 'served'];
const TIME_FIELDS = ['startedAt', 'readyAt', 'servedAt', 'calledAt'];
const SHOP_ACTIONS = ['update', 'call', 'delete', 'clearCalls', 'reset'];

/* เปิด URL ของ Web App ในเบราว์เซอร์เพื่อเช็กว่าใช้งานได้ */
function doGet() {
  return out(Object.assign({ ok: true }, snapshot()));
}

function doPost(e) {
  let req;
  try {
    req = JSON.parse(e.postData.contents);
  } catch (err) {
    return out({ ok: false, error: 'bad_request' });
  }
  if (SHOP_ACTIONS.indexOf(req.action) >= 0 && String(req.pin || '') !== SHOP_PIN) {
    return out({ ok: false, error: 'bad_pin' });
  }

  const lock = LockService.getScriptLock();
  try {
    if (req.action !== 'list') lock.waitLock(15000);
    const result = handle(req) || {};
    return out(Object.assign({ ok: true }, result, snapshot()));
  } catch (err) {
    return out({ ok: false, error: String((err && err.message) || err) });
  } finally {
    lock.releaseLock();
  }
}

function handle(req) {
  switch (req.action) {
    case 'list': return {};
    case 'create': return createOrder(req.order || {});
    case 'update': updateOrder(req.id, req.fields || {}); return {};
    case 'call': return callOrder(req.id, req.fields || {});
    case 'delete': deleteOrder(req.id); return {};
    case 'clearCalls': clearRows(sheet(CALL_SHEET, CALL_COLS)); return {};
    case 'subscribe': return subscribePush(req.token, req.orderIds);
    case 'reset':
      clearRows(sheet(ORDER_SHEET, ORDER_COLS));
      clearRows(sheet(CALL_SHEET, CALL_COLS));
      clearRows(sheet(PUSH_SHEET, PUSH_COLS));
      return {};
    default: throw new Error('unknown_action');
  }
}

/* ---------- orders ---------- */
function createOrder(o) {
  const id = String(o.id || '').slice(0, 60);
  if (!id) throw new Error('missing_id');
  const orders = readOrders();
  const existing = orders.find(x => x.id === id);
  if (existing) return { order: existing };  // ส่งซ้ำ (เน็ตหลุดแล้วกดใหม่) ไม่สร้างออเดอร์ซ้ำ

  const name = cleanText(o.name, 24);
  if (!name) throw new Error('missing_name');
  const items = (Array.isArray(o.items) ? o.items : []).slice(0, 10).map(it => ({
    id: cleanText(it.id, 10),
    name: cleanText(it.name, 40),
    th: cleanText(it.th, 40),
    qty: Math.max(1, Math.min(20, Math.floor(Number(it.qty) || 1)))
  })).filter(it => it.id && it.name);
  if (!items.length) throw new Error('empty_order');

  const createdAt = Date.now();
  const today = dayKey(createdAt);
  const queue = orders
    .filter(x => dayKey(x.createdAt) === today)
    .reduce((max, x) => Math.max(max, Number(x.queue) || 0), 0) + 1;

  const order = {
    id: id,
    code: 'A' + (queue < 10 ? '0' : '') + queue,
    queue: queue,
    name: name,
    note: cleanText(o.note, 80),
    items: items,
    status: 'new',
    createdAt: createdAt,
    startedAt: null, readyAt: null, servedAt: null, calledAt: null
  };
  sheet(ORDER_SHEET, ORDER_COLS).appendRow(orderToRow(order));
  return { order: order };
}

function updateOrder(id, fields) {
  const sh = sheet(ORDER_SHEET, ORDER_COLS);
  const found = findOrderRow(sh, id);
  if (!found) throw new Error('not_found');
  const o = found.order;
  if (fields.status !== undefined) {
    if (STATUSES.indexOf(fields.status) < 0) throw new Error('bad_status');
    o.status = fields.status;
  }
  TIME_FIELDS.forEach(f => {
    if (fields[f] !== undefined) o[f] = toTime(fields[f]);
  });
  sh.getRange(found.row, 1, 1, ORDER_COLS.length).setValues([orderToRow(o)]);
  return o;
}

function callOrder(id, fields) {
  const o = updateOrder(id, fields);
  const at = o.calledAt || Date.now();
  sheet(CALL_SHEET, CALL_COLS).appendRow([o.id + '_' + at, o.id, safeCell(o.name), o.code, at, fmtTime(at)]);
  return { push: sendPushForOrder(o) };
}

/* ---------- Web Push (Firebase Cloud Messaging) ---------- */
function subscribePush(token, orderIds) {
  token = String(token || '');
  if (!/^[\w\-:.]{20,4096}$/.test(token)) throw new Error('bad_token');
  const known = readOrders().map(o => o.id);
  const ids = (Array.isArray(orderIds) ? orderIds : []).map(String).filter(id => known.indexOf(id) >= 0).slice(0, 10);
  const sh = sheet(PUSH_SHEET, PUSH_COLS);
  const rows = dataRows(sh, PUSH_COLS.length);
  ids.forEach(id => {
    const dup = rows.some(r => String(r[0]) === id && String(r[1]) === token);
    if (!dup) sh.appendRow([id, token, fmtTime(Date.now()), '']);
  });
  return { subscribed: ids.length };
}

function sendPushForOrder(o) {
  if (!FIREBASE_PROJECT_ID) return 'off';
  const sh = sheet(PUSH_SHEET, PUSH_COLS);
  const rows = dataRows(sh, PUSH_COLS.length);
  let sent = 0;
  const dead = [];
  rows.forEach((r, i) => {
    if (String(r[0]) !== o.id) return;
    const res = sendFcm(String(r[1]), o);
    sh.getRange(i + 2, 4).setValue(res.code + ' ' + fmtTime(Date.now()));
    if (res.code === 200) sent++;
    else if (res.code === 404 || res.code === 410 || /UNREGISTERED|INVALID_ARGUMENT/.test(res.body)) dead.push(i + 2);
  });
  dead.reverse().forEach(row => sh.deleteRow(row));   // token ที่ใช้ไม่ได้แล้ว
  return sent;
}

function sendFcm(token, o) {
  const items = o.items.map(it => it.name + ' ×' + it.qty).join(', ');
  const message = {
    message: {
      token: token,
      webpush: {
        headers: { Urgency: 'high', TTL: '900' },
        notification: {
          title: '🔔 ถึงคิว ' + o.code + ' แล้ว!',
          body: o.name + ' · ค็อกเทลพร้อมแล้ว เชิญรับที่บาร์ได้เลย\n' + items,
          icon: SITE_URL + 'assets/icon-192.png',
          badge: SITE_URL + 'assets/icon-192.png',
          tag: o.id,
          renotify: true,
          requireInteraction: true,
          vibrate: [500, 200, 500, 200, 800]
        },
        fcm_options: { link: SITE_URL }
      }
    }
  };
  try {
    const resp = UrlFetchApp.fetch('https://fcm.googleapis.com/v1/projects/' + FIREBASE_PROJECT_ID + '/messages:send', {
      method: 'post',
      contentType: 'application/json',
      headers: {
        Authorization: 'Bearer ' + ScriptApp.getOAuthToken(),
        'x-goog-user-project': FIREBASE_PROJECT_ID
      },
      payload: JSON.stringify(message),
      muteHttpExceptions: true
    });
    return { code: resp.getResponseCode(), body: resp.getContentText().slice(0, 500) };
  } catch (err) {
    return { code: 0, body: String(err) };
  }
}

/* รันฟังก์ชันนี้ใน Apps Script editor เพื่อทดสอบส่งแจ้งเตือนไปที่ token ล่าสุดในแท็บ Push */
function testPush() {
  const rows = dataRows(sheet(PUSH_SHEET, PUSH_COLS), PUSH_COLS.length);
  if (!rows.length) { console.log('ยังไม่มี token ในแท็บ Push'); return; }
  const r = rows[rows.length - 1];
  const res = sendFcm(String(r[1]), { id: 'test', code: 'A00', name: 'ทดสอบ', items: [{ name: 'Margarita', qty: 1 }] });
  console.log(res.code + ' ' + res.body);
}

function deleteOrder(id) {
  const sh = sheet(ORDER_SHEET, ORDER_COLS);
  const found = findOrderRow(sh, id);
  if (found) sh.deleteRow(found.row);
}

function findOrderRow(sh, id) {
  const rows = dataRows(sh, ORDER_COLS.length);
  for (let i = 0; i < rows.length; i++) {
    if (String(rows[i][0]) === String(id)) return { row: i + 2, order: rowToOrder(rows[i]) };
  }
  return null;
}

function readOrders() {
  return dataRows(sheet(ORDER_SHEET, ORDER_COLS), ORDER_COLS.length)
    .filter(r => r[0] !== '')
    .map(rowToOrder);
}

function readCalls() {
  return dataRows(sheet(CALL_SHEET, CALL_COLS), CALL_COLS.length)
    .filter(r => r[0] !== '')
    .map(r => ({ id: String(r[0]), name: String(r[2]), code: String(r[3]), at: toTime(r[4]) }))
    .sort((a, b) => b.at - a.at)
    .slice(0, 10);
}

function snapshot() {
  return { orders: readOrders(), calls: readCalls(), serverTime: Date.now() };
}

function orderToRow(o) {
  const itemsText = o.items.map(it => it.name + ' ×' + it.qty).join(', ');
  return [o.id, o.code, o.queue, safeCell(o.name), safeCell(o.note), safeCell(itemsText), o.status,
    fmtTime(o.createdAt), o.createdAt,
    o.startedAt || '', o.readyAt || '', o.servedAt || '', o.calledAt || '',
    JSON.stringify(o.items)];
}

function rowToOrder(r) {
  const c = {};
  ORDER_COLS.forEach((k, i) => { c[k] = r[i]; });
  let items = [];
  try { items = JSON.parse(c.items); } catch (err) { items = []; }
  return {
    id: String(c.id), code: String(c.code), queue: Number(c.queue) || 0,
    name: String(c.name), note: String(c.note), items: items,
    status: STATUSES.indexOf(c.status) >= 0 ? c.status : 'new',
    createdAt: toTime(c.createdAt) || 0,
    startedAt: toTime(c.startedAt), readyAt: toTime(c.readyAt),
    servedAt: toTime(c.servedAt), calledAt: toTime(c.calledAt)
  };
}

/* ---------- sheet helpers ---------- */
function sheet(name, cols) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, cols.length).setValues([cols]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function dataRows(sh, width) {
  const n = sh.getLastRow() - 1;
  return n > 0 ? sh.getRange(2, 1, n, width).getValues() : [];
}

function clearRows(sh) {
  const n = sh.getLastRow() - 1;
  if (n > 0) sh.deleteRows(2, n);
}

/* ---------- value helpers ---------- */
function cleanText(v, max) {
  return String(v == null ? '' : v).replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, max);
}

// กันข้อความที่ขึ้นต้นด้วย = + - @ ไม่ให้ชีตตีความเป็นสูตร
function safeCell(v) {
  const s = String(v == null ? '' : v);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function toTime(v) {
  if (v === '' || v == null) return null;
  const n = Number(v);
  return isFinite(n) && n > 0 ? n : null;
}

function dayKey(ts) {
  return Utilities.formatDate(new Date(Number(ts) || 0), TZ, 'yyyyMMdd');
}

function fmtTime(ts) {
  return Utilities.formatDate(new Date(ts), TZ, 'dd/MM/yyyy HH:mm:ss');
}

function out(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
