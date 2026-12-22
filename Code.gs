/**
 * Rose Printing x Nail It - shop statistics
 * Lives inside a Google Sheet (Extensions > Apps Script).
 *
 * 1. Change DASHBOARD_CODE below to your own code (at least 8 characters).
 * 2. Run the function "setup" once and allow access.
 * 3. Deploy > New deployment > Web app. Execute as: Me. Who has access: Anyone.
 */
const DASHBOARD_CODE = 'CHANGE-ME';

const TZ = 'Africa/Johannesburg';
const DAILY = 'Daily counts';
const ORDERS = 'Orders';
const DAILY_HEAD = ['Date', 'Product ID', 'Product', 'Shop', 'Views', 'Clicks', 'Added to bag'];
const ORDER_HEAD = ['Order ref', 'Date', 'Time', 'Status', 'Sent to', 'Courier', 'Items', 'Products total (R)', 'Custom item', 'Custom amount (R)', 'Item data (do not edit)'];
const STATUSES = ['New', 'Confirmed', 'Cancelled'];

function setup() {
  sheet_(DAILY, DAILY_HEAD);
  sheet_(ORDERS, ORDER_HEAD);
}

function sheet_(name, head) {
  const book = SpreadsheetApp.getActiveSpreadsheet();
  let sh = book.getSheetByName(name);
  if (!sh) {
    sh = book.insertSheet(name);
    // Dates, times and references stay as plain text so Sheets does not reformat them.
    sh.getRange(1, 1, sh.getMaxRows(), name === DAILY ? 4 : 3).setNumberFormat('@');
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
    sh.setFrozenRows(1);
    if (name === ORDERS) {
      const rule = SpreadsheetApp.newDataValidation().requireValueInList(STATUSES, true).build();
      sh.getRange(2, 4, sh.getMaxRows() - 1, 1).setDataValidation(rule);
    }
  }
  return sh;
}

function doGet() { return out_({ ok: true, service: 'rose-stats' }); }

function doPost(e) {
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.action === 'track') return out_(locked_(function () { return track_(d.items); }));
    if (d.action === 'order') return out_(locked_(function () { return order_(d.order); }));
    if (d.action === 'stats' || d.action === 'status') {
      if (DASHBOARD_CODE === 'CHANGE-ME' || DASHBOARD_CODE.length < 8) return out_({ error: 'setup_code' });
      if (d.code !== DASHBOARD_CODE) { Utilities.sleep(1000); return out_({ error: 'wrong_code' }); }
      if (d.action === 'stats') return out_(stats_(d.from, d.to));
      return out_(locked_(function () { return status_(d); }));
    }
    return out_({ error: 'unknown_action' });
  } catch (err) {
    return out_({ error: String(err && err.message || err) });
  }
}

function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function locked_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try { const r = fn(); SpreadsheetApp.flush(); return r; } finally { lock.releaseLock(); }
}
// Anyone can send to this address, so clean everything before it reaches the Sheet.
function text_(v, max) { const s = String(v == null ? '' : v).replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, max); return /^[=+\-@']/.test(s) ? "'" + s : s; }
function int_(v, max) { const n = Math.floor(Number(v)); return n > 0 ? Math.min(n, max) : 0; }
function money_(v) { const n = Number(v); return isFinite(n) && n > 0 ? Math.round(Math.min(n, 999999) * 100) / 100 : 0; }
function id_(v) { return typeof v === 'string' && /^[A-Za-z0-9_-]{1,120}$/.test(v) ? v : ''; }
function shop_(v) { return v === 'nail-it' ? 'Nail It' : 'Rose Printing'; }

function track_(items) {
  if (!Array.isArray(items) || !items.length) return { ok: true };
  const today = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  const sh = sheet_(DAILY, DAILY_HEAD);
  // Today's rows are always the newest, so only the end of the sheet is read.
  const last = sh.getLastRow(), first = Math.max(2, last - 1500);
  const rows = last >= 2 ? sh.getRange(first, 1, last - first + 1, 7).getValues() : [];
  const where = {};
  rows.forEach(function (r, i) { if (day_(r[0]) === today) where[r[1]] = i; });
  const added = [], addedAt = {};
  items.slice(0, 200).forEach(function (it) {
    const id = id_(it && it.id); if (!id) return;
    const n = [int_(it.v, 5), int_(it.c, 30), int_(it.b, 200)];
    if (!n[0] && !n[1] && !n[2]) return;
    if (Object.prototype.hasOwnProperty.call(where, id)) {
      const r = rows[where[id]];
      for (let k = 0; k < 3; k++) r[4 + k] = Number(r[4 + k] || 0) + n[k];
      sh.getRange(first + where[id], 5, 1, 3).setValues([[r[4], r[5], r[6]]]);
    } else if (Object.prototype.hasOwnProperty.call(addedAt, id)) {
      for (let k = 0; k < 3; k++) added[addedAt[id]][4 + k] += n[k];
    } else {
      addedAt[id] = added.length;
      added.push([today, id, text_(it.n, 120), shop_(it.s), n[0], n[1], n[2]]);
    }
  });
  if (added.length) sh.getRange(last + 1, 1, added.length, 7).setValues(added);
  return { ok: true };
}

function order_(o) {
  if (!o || !/^RP-[A-Z0-9]{6}$/.test(o.ref) || !Array.isArray(o.items)) return { error: 'bad_order' };
  const items = o.items.slice(0, 100).map(function (x) {
    return { id: id_(x.id), n: text_(x.n, 120), v: text_(x.v, 80), s: x.s === 'nail-it' ? 'nail-it' : 'printing', q: int_(x.q, 999), p: money_(x.p) };
  }).filter(function (x) { return x.id && x.q; });
  const custom = text_(o.custom, 200);
  if (!items.length && !custom) return { error: 'bad_order' };
  const total = Math.round(items.reduce(function (t, x) { return t + x.q * x.p; }, 0) * 100) / 100;
  const words = items.map(function (x) { return x.q + ' x ' + x.n + (x.v ? ' (' + x.v + ')' : ''); });
  if (custom) words.push('Custom: ' + custom);
  const sh = sheet_(ORDERS, ORDER_HEAD), now = new Date(), last = sh.getLastRow();
  const known = last >= 2 ? sh.getRange(2, 1, last - 1, 4).getValues() : [];
  let ref = o.ref, row = 0;
  for (let i = known.length - 1; i >= 0; i--) if (String(known[i][0]).split('/')[0] === o.ref) {
    // The same customer pressed Send again: update the request, unless it was already dealt with.
    if (known[i][3] === 'New') { row = i + 2; ref = known[i][0]; }
    else if (sh.getRange(i + 2, 11).getValue() === JSON.stringify(items)) return { ok: true };
    else ref = o.ref + '/' + (known.filter(function (k) { return String(k[0]).split('/')[0] === o.ref; }).length + 1);
    break;
  }
  const values = [ref, Utilities.formatDate(now, TZ, 'yyyy-MM-dd'), Utilities.formatDate(now, TZ, 'HH:mm'), 'New',
    o.to === 'Rochelle' ? 'Rochelle' : 'Rose', o.courier === 'Locker' ? 'Locker' : 'Door delivery',
    text_(words.join(', '), 5000), total, custom, row ? sh.getRange(row, 10).getValue() : '', JSON.stringify(items)];
  sh.getRange(row || last + 1, 1, 1, values.length).setValues([values]);
  return { ok: true };
}

function status_(d) {
  const sh = sheet_(ORDERS, ORDER_HEAD), last = sh.getLastRow();
  if (last < 2) return { error: 'not_found' };
  const refs = sh.getRange(2, 1, last - 1, 1).getValues();
  for (let i = 0; i < refs.length; i++) if (String(refs[i][0]) === String(d.ref)) {
    if (d.status !== undefined) {
      if (STATUSES.indexOf(d.status) < 0) return { error: 'bad_status' };
      sh.getRange(i + 2, 4).setValue(d.status);
    }
    if (d.customAmount !== undefined) sh.getRange(i + 2, 10).setValue(money_(d.customAmount) || '');
    return { ok: true };
  }
  return { error: 'not_found' };
}

function day_(v) { return v instanceof Date ? Utilities.formatDate(v, TZ, 'yyyy-MM-dd') : String(v); }

function stats_(from, to) {
  const inside = function (v) { const x = day_(v); return (!from || x >= from) && (!to || x <= to); };
  const read = function (sh, width) { const n = sh.getLastRow(); return n < 2 ? [] : sh.getRange(2, 1, n - 1, width).getValues(); };
  const daily = read(sheet_(DAILY, DAILY_HEAD), 7).filter(function (r) { return r[1] && inside(r[0]); }).map(function (r) {
    return { d: day_(r[0]), id: String(r[1]), n: String(r[2]), s: r[3] === 'Nail It' ? 'nail-it' : 'printing', v: Number(r[4]) || 0, c: Number(r[5]) || 0, b: Number(r[6]) || 0 };
  });
  const orders = read(sheet_(ORDERS, ORDER_HEAD), 11).filter(function (r) { return r[0] && inside(r[1]); }).map(function (r) {
    let items = []; try { items = JSON.parse(r[10]); } catch (err) {}
    return { ref: String(r[0]), d: day_(r[1]), t: r[2] instanceof Date ? Utilities.formatDate(r[2], TZ, 'HH:mm') : String(r[2]), status: STATUSES.indexOf(r[3]) < 0 ? 'New' : r[3], to: r[4], courier: r[5], custom: String(r[8] || ''), customAmount: Number(r[9]) || 0, items: items };
  });
  return { ok: true, daily: daily, orders: orders };
}
