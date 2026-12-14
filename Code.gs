/**
 * Dabai Pani Moktan Homestay - Booking + Billing backend (Google Sheet)
 * Paste this whole file into Extensions > Apps Script (replace ALL old code).
 * Then: Deploy > Manage deployments > pencil icon > Version: New version > Deploy
 * (the Web app URL stays the same).
 *
 * BEFORE DEPLOYING change ADMIN_PASSWORD and TOKEN_SECRET below.
 */
const ADMIN_PASSWORD = 'change-this-admin-password';   // admin login password
const TOKEN_SECRET   = 'change-this-to-long-random-text-1234567890'; // any long random text, keep private
const ROOMS = ['Room 1', 'Room 2', 'Room 3'];          // room names (shown to everyone)
const ROOM_CAP = 4;                                    // guests each room can hold
const TOKEN_DAYS = 30;                                 // stay logged in for this many days

// Printed on every bill
const HOMESTAY = {
  name: 'Dabai Pani Moktan Homestay',
  address: 'Bhutiya Busty, Dawaipani, Darjeeling (WB)',
  phone: '9330699413',
  cc: '91',                                // WhatsApp country code
  cur: '₹',
  rate: 1100,                              // default rate per night
  plan: 'Room Accommodation(AP Plan)'      // default description on bill
};

const BOOK_SHEET = 'Bookings';
const USER_SHEET = 'Agents';
const BHEAD = ['ID', 'Name', 'Phone', 'CheckIn', 'CheckOut', 'Rooms', 'Guests', 'Total', 'Advance', 'Status', 'Notes',
  'CreatedAt', 'AgentID', 'AgentName', 'BillNo', 'BillDate', 'Adults', 'Kids', 'Address', 'Rate', 'Basis', 'PaxBilled',
  'Plan', 'Mode', 'Remarks', 'Extras', 'Discount', 'Payments'];
const UHEAD = ['ID', 'Name', 'Phone', 'Salt', 'Hash', 'Status', 'CreatedAt'];

/* ---------------- sheets ---------------- */
function bookSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(BOOK_SHEET);
  if (!sh) {
    sh = ss.insertSheet(BOOK_SHEET);
    sh.appendRow(BHEAD);
    sh.setFrozenRows(1);
  }
  const cur = sh.getRange(1, 1, 1, BHEAD.length).getValues()[0];
  if (cur.join('|') !== BHEAD.join('|')) {
    sh.getRange(1, 1, 1, BHEAD.length).setValues([BHEAD]).setFontWeight('bold');
  }
  sh.getRange('C:E').setNumberFormat('@');   // phone + dates as plain text
  sh.getRange('P:P').setNumberFormat('@');   // bill date
  return sh;
}
function userSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(USER_SHEET);
  if (!sh) {
    sh = ss.insertSheet(USER_SHEET);
    sh.appendRow(UHEAD);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, UHEAD.length).setFontWeight('bold');
    sh.getRange('C:C').setNumberFormat('@');
  }
  return sh;
}
function dateStr_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return String(v || '');
}
function parseJson_(v) {
  try { const a = JSON.parse(v); return Array.isArray(a) ? a : []; } catch (e) { return []; }
}
function readBookings_() {
  const rows = bookSheet_().getDataRange().getValues();
  const out = [];
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    if (!r[0]) continue;
    const adults = Number(r[16]) || Number(r[6]) || 1, kids = Number(r[17]) || 0;
    out.push({
      id: String(r[0]), name: String(r[1]), phone: String(r[2]),
      checkIn: dateStr_(r[3]), checkOut: dateStr_(r[4]),
      rooms: String(r[5]).split(',').map(s => s.trim()).filter(Boolean),
      guests: adults + kids, status: String(r[9] || 'confirmed'), notes: String(r[10] || ''), createdAt: String(r[11] || ''),
      agentId: String(r[12] || ''), agentName: String(r[13] || ''),
      no: Number(r[14]) || 0, billDate: dateStr_(r[15]), adults: adults, kids: kids, address: String(r[18] || ''),
      rate: Number(r[19]) || 0, basis: String(r[20]) === 'room' ? 'room' : 'pp',
      paxBilled: Number(r[21]) || (adults + kids), plan: String(r[22] || HOMESTAY.plan),
      mode: String(r[23] || ''), remarks: String(r[24] || ''),
      extras: parseJson_(r[25]), discount: Number(r[26]) || 0, payments: parseJson_(r[27])
    });
  }
  return out;
}
function readUsers_() {
  const rows = userSheet_().getDataRange().getValues();
  const out = [];
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    if (!r[0]) continue;
    out.push({ row: i + 1, id: String(r[0]), name: String(r[1]), phone: String(r[2]), salt: String(r[3]),
      hash: String(r[4]), status: String(r[5]), createdAt: String(r[6]) });
  }
  return out;
}

/* ---------------- bill maths + numbering ---------------- */
function calc_(b) {
  const n = Math.max(0, Math.round((Date.parse(b.checkOut) - Date.parse(b.checkIn)) / 86400000));
  const units = b.basis === 'room' ? b.rooms.length : b.paxBilled;
  const roomAmt = n * units * b.rate;
  const ex = b.extras.reduce((s, e) => s + e.a, 0);
  const total = Math.max(0, roomAmt + ex - b.discount);
  const paid = b.payments.reduce((s, p) => s + p.a, 0);
  return { n: n, units: units, roomAmt: roomAmt, total: total, paid: paid, due: total - paid };
}
function maxNo_() { return readBookings_().reduce((m, b) => Math.max(m, b.no), 0); }
function peekNo_() {
  const inv = Number(PropertiesService.getScriptProperties().getProperty('INV') || 0);
  return Math.max(inv, maxNo_()) + 1;
}
function takeNo_() {
  const n = peekNo_();
  PropertiesService.getScriptProperties().setProperty('INV', String(n));
  return n;
}
function setNext_(n) {
  n = Math.max(1, Math.round(Number(n)) || 1);
  PropertiesService.getScriptProperties().setProperty('INV', String(Math.max(maxNo_(), n - 1)));
  return { ok: true, nextNo: peekNo_() };
}

/* ---------------- security helpers ---------------- */
function hash_(salt, pw) {
  let h = salt + pw;
  for (let i = 0; i < 200; i++) {
    h = Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, h + salt));
  }
  return h;
}
function sign_(s) {
  return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(s, TOKEN_SECRET));
}
function makeToken_(role, id, name) {
  const payload = Utilities.base64EncodeWebSafe(JSON.stringify(
    { r: role, i: id, n: name, e: Date.now() + TOKEN_DAYS * 86400000 }));
  return payload + '.' + sign_(payload);
}
function verifyToken_(token) {
  if (!token || token.indexOf('.') < 0) return null;
  const parts = token.split('.');
  if (sign_(parts[0]) !== parts[1]) return null;
  let p;
  try { p = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(parts[0])).getDataAsString()); } catch (e) { return null; }
  if (!p || p.e < Date.now()) return null;
  if (p.r === 'admin') return { role: 'admin', id: 'admin', name: 'Admin' };
  const u = readUsers_().find(x => x.id === p.i);
  if (!u || u.status !== 'active') return null; // blocked/deleted agents are logged out at once
  return { role: 'agent', id: u.id, name: u.name };
}
function failCount_(key) { return Number(CacheService.getScriptCache().get(key) || 0); }
function addFail_(key) { CacheService.getScriptCache().put(key, String(failCount_(key) + 1), 600); }
function clearFail_(key) { CacheService.getScriptCache().remove(key); }
function digits_(p) { return String(p || '').replace(/\D/g, ''); }

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
const fail_ = code => ({ ok: false, error: code });

/* ---------------- entry points ---------------- */
function doGet() { return json_({ ok: true, service: 'homestay-booking' }); }

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const req = JSON.parse(e.postData.contents);
    switch (req.action) {
      case 'login':  return json_(login_(req));
      case 'signup': return json_(signup_(req));
    }
    const user = verifyToken_(req.token);
    if (!user) return json_(fail_('auth'));
    switch (req.action) {
      case 'list':   return json_(list_(user));
      case 'save':   return json_(saveBooking_(user, req.booking || {}, req.today));
      case 'delete': return json_(user.role === 'admin' ? deleteBooking_(req.id) : fail_('forbidden'));
    }
    if (user.role !== 'admin') return json_(fail_('forbidden'));
    switch (req.action) {
      case 'users':         return json_(usersList_());
      case 'setStatus':     return json_(setStatus_(req.id, req.status));
      case 'resetPassword': return json_(resetPassword_(req.id, req.password));
      case 'deleteUser':    return json_(deleteUser_(req.id));
      case 'setNext':       return json_(setNext_(req.nextNo));
    }
    return json_(fail_('unknown_action'));
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

/* ---------------- accounts ---------------- */
function login_(req) {
  const key = 'f_' + (req.role === 'admin' ? 'admin' : digits_(req.id));
  if (failCount_(key) >= 5) return fail_('locked');
  if (req.role === 'admin') {
    if (String(req.password) !== ADMIN_PASSWORD) { addFail_(key); return fail_('bad_login'); }
    clearFail_(key);
    return { ok: true, token: makeToken_('admin', 'admin', 'Admin'), user: { role: 'admin', id: 'admin', name: 'Admin' } };
  }
  const u = readUsers_().find(x => digits_(x.phone) === digits_(req.id));
  if (!u || hash_(u.salt, String(req.password)) !== u.hash) { addFail_(key); return fail_('bad_login'); }
  if (u.status === 'pending') return fail_('pending');
  if (u.status !== 'active') return fail_('blocked');
  clearFail_(key);
  return { ok: true, token: makeToken_('agent', u.id, u.name), user: { role: 'agent', id: u.id, name: u.name } };
}

function signup_(req) {
  const name = String(req.name || '').trim(), phone = digits_(req.phone), pw = String(req.password || '');
  if (!name || phone.length < 8) return fail_('invalid');
  if (pw.length < 6) return fail_('weak');
  if (readUsers_().some(u => digits_(u.phone) === phone)) return fail_('exists');
  const salt = Utilities.getUuid();
  const sh = userSheet_();
  const row = sh.getLastRow() + 1;
  sh.getRange(row, 1, 1, 7).setValues([['U' + new Date().getTime(), name, phone, salt, hash_(salt, pw), 'pending', new Date().toISOString()]]);
  return { ok: true, pending: true };
}

function usersList_() {
  return { ok: true, users: readUsers_().map(u => ({ id: u.id, name: u.name, phone: u.phone, status: u.status, createdAt: u.createdAt })) };
}
function setStatus_(id, status) {
  if (['active', 'blocked', 'pending'].indexOf(status) < 0) return fail_('invalid');
  const u = readUsers_().find(x => x.id === id);
  if (!u) return fail_('notfound');
  userSheet_().getRange(u.row, 6).setValue(status);
  return { ok: true };
}
function resetPassword_(id, pw) {
  if (String(pw || '').length < 6) return fail_('weak');
  const u = readUsers_().find(x => x.id === id);
  if (!u) return fail_('notfound');
  const salt = Utilities.getUuid();
  userSheet_().getRange(u.row, 4, 1, 2).setValues([[salt, hash_(salt, String(pw))]]);
  return { ok: true };
}
function deleteUser_(id) {
  const u = readUsers_().find(x => x.id === id);
  if (!u) return fail_('notfound');
  userSheet_().deleteRow(u.row);
  return { ok: true };
}

/* ---------------- bookings ---------------- */
function list_(user) {
  const all = readBookings_();
  const blank = { no: 0, billDate: '', rate: 0, basis: 'pp', paxBilled: 0, plan: '', mode: '', remarks: '', extras: [], discount: 0, payments: [] };
  const bookings = user.role === 'admin' ? all : all.map(b => {
    // agents never see money or bill numbers
    if (b.agentId === user.id) return Object.assign({}, b, blank);
    // other people's bookings: only dates + rooms (so availability is correct), no guest details
    return Object.assign({ id: b.id, name: '', phone: '', address: '', checkIn: b.checkIn, checkOut: b.checkOut,
      rooms: b.rooms, guests: 0, adults: 0, kids: 0, status: b.status, notes: '', createdAt: '',
      agentId: '', agentName: '', hidden: true }, blank);
  });
  const out = { ok: true, rooms: ROOMS, roomCap: ROOM_CAP, user: user, bookings: bookings,
    homestay: user.role === 'admin' ? HOMESTAY : { name: HOMESTAY.name } };
  if (user.role === 'admin') out.nextNo = peekNo_();
  return out;
}

function cleanList_(arr) {
  return (Array.isArray(arr) ? arr : []).map(x => ({ d: String(x.d || '').trim().slice(0, 80), a: Number(x.a) || 0 }))
    .filter(x => x.a > 0 && x.d !== '');
}

function saveBooking_(user, b, today) {
  const re = /^\d{4}-\d{2}-\d{2}$/;
  b.name = String(b.name || '').trim();
  b.phone = String(b.phone || '').trim();
  b.address = String(b.address || '').trim();
  b.notes = String(b.notes || '').trim();
  b.rooms = (b.rooms || []).filter(r => ROOMS.indexOf(r) > -1);
  b.adults = Math.max(1, Math.round(Number(b.adults)) || 1);
  b.kids = Math.max(0, Math.round(Number(b.kids)) || 0);
  if (!b.name || !re.test(b.checkIn) || !re.test(b.checkOut) || b.checkOut <= b.checkIn || !b.rooms.length) return fail_('invalid');
  if (b.adults + b.kids > ROOM_CAP * b.rooms.length) return fail_('capacity');

  const all = readBookings_();
  let existing = null;
  if (b.id) {
    existing = all.find(o => o.id === b.id);
    if (!existing) return fail_('notfound');
  }

  if (user.role === 'agent') {
    if (existing && (existing.agentId !== user.id || existing.status === 'confirmed')) return fail_('forbidden');
    b.status = b.status === 'cancelled' ? 'cancelled' : 'tentative'; // admin confirms
    b.agentId = user.id; b.agentName = user.name;
    // billing stays untouched (agents cannot set prices)
    b.rate = existing ? existing.rate : HOMESTAY.rate;
    b.basis = existing ? existing.basis : 'pp';
    b.paxBilled = existing ? existing.paxBilled : b.adults + b.kids;
    b.plan = existing ? existing.plan : HOMESTAY.plan;
    b.mode = existing ? existing.mode : '';
    b.remarks = existing ? existing.remarks : '';
    b.extras = existing ? existing.extras : [];
    b.discount = existing ? existing.discount : 0;
    b.payments = existing ? existing.payments : [];
  } else {
    if (['confirmed', 'tentative', 'cancelled'].indexOf(b.status) < 0) b.status = 'confirmed';
    b.agentId = existing ? existing.agentId : '';
    b.agentName = existing ? existing.agentName : '';
    b.rate = Math.max(0, Number(b.rate) || 0);
    b.basis = b.basis === 'room' ? 'room' : 'pp';
    b.paxBilled = Math.max(1, Math.round(Number(b.paxBilled)) || b.adults + b.kids);
    b.plan = String(b.plan || '').trim() || HOMESTAY.plan;
    b.mode = String(b.mode || '').trim();
    b.remarks = String(b.remarks || '').trim();
    b.extras = cleanList_(b.extras);
    b.discount = Math.max(0, Number(b.discount) || 0);
    b.payments = cleanList_(b.payments);
  }
  b.guests = b.adults + b.kids;

  if (b.status !== 'cancelled') {
    const clash = all.find(o => o.id !== b.id && o.status !== 'cancelled' &&
      o.checkIn < b.checkOut && o.checkOut > b.checkIn && o.rooms.some(r => b.rooms.indexOf(r) > -1));
    if (clash) return { ok: false, error: 'conflict' };
  }

  // bill number is given once, when the admin confirms the booking (no gaps, no duplicates)
  let no = existing ? existing.no : 0, billDate = existing ? existing.billDate : '';
  if (user.role === 'admin' && b.status === 'confirmed' && !no) {
    no = takeNo_();
    billDate = re.test(String(today || '')) ? today : Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  b.no = no; b.billDate = billDate;

  const isNew = !existing;
  if (isNew) b.id = 'B' + new Date().getTime();
  b.createdAt = existing ? existing.createdAt : new Date().toISOString();

  const c = calc_(b);
  const sh = bookSheet_();
  const row = [b.id, b.name, b.phone, b.checkIn, b.checkOut, b.rooms.join(', '), b.guests, c.total, c.paid,
    b.status, b.notes, b.createdAt, b.agentId, b.agentName, b.no || '', b.billDate, b.adults, b.kids, b.address,
    b.rate, b.basis, b.paxBilled, b.plan, b.mode, b.remarks, JSON.stringify(b.extras), b.discount, JSON.stringify(b.payments)];
  let target = -1;
  if (!isNew) {
    const rows = sh.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) { if (String(rows[i][0]) === b.id) { target = i + 1; break; } }
  }
  if (target === -1) target = sh.getLastRow() + 1;
  sh.getRange(target, 1, 1, row.length).setValues([row]);
  return { ok: true, booking: b };
}

function deleteBooking_(id) {
  const sh = bookSheet_();
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === id) { sh.deleteRow(i + 1); break; }
  }
  return { ok: true };
}
