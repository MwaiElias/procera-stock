/**
 * Nairobi Distillers Stock Hub - Google Sheets backend (Google Apps Script)
 * Paste into Extensions > Apps Script of your Google Sheet, run setup() once,
 * then Deploy > New deployment > Web app (Execute as: Me, Access: Anyone).
 */
const STOCK_HEAD = ['ID', 'Date', 'Item', 'Received', 'Damaged', 'Returned', 'Transferred to Production', 'Closing Stock', 'Comment'];
const TABS = { main: 'Inventory', green: 'GreenDot', red: 'RedDot' };
const SESSION_DAYS = 14;

function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }

function setup() {
  const mk = (name, head) => {
    let s = ss_().getSheetByName(name) || ss_().insertSheet(name);
    if (s.getLastRow() === 0) s.appendRow(head);
    s.getRange(1, 1, 1, head.length).setFontWeight('bold').setBackground('#dbe5ff');
    s.setFrozenRows(1);
    return s;
  };
  Object.values(TABS).forEach(n => mk(n, STOCK_HEAD));
  mk('Overtime', ['ID', 'Username', 'Date', 'Hours', 'Note']);
  mk('Users', ['Username', 'Full Name', 'Salt', 'Password Hash', 'Created']);
  mk('Sessions', ['Token', 'Username', 'Created']);
  mk('History', HIST_HEAD);
  Logger.log('Setup complete. Now deploy as a Web app.');
}

function doGet() { return out_({ ok: true, msg: 'Stock Hub API is running' }); }

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const r = JSON.parse(e.postData.contents);
    return out_(route_(r));
  } catch (err) {
    return out_({ ok: false, error: String(err.message || err) });
  } finally { lock.releaseLock(); }
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function hash_(pw, salt) {
  let h = salt + pw;
  for (let i = 0; i < 20; i++) h = bytes_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, h + salt));
  return h;
}
function bytes_(b) { return b.map(x => ('0' + (x & 0xff).toString(16)).slice(-2)).join(''); }
function rows_(name) { const s = ss_().getSheetByName(name); const v = s.getDataRange().getValues(); v.shift(); return { s, v }; }

function userFrom_(token) {
  if (!token) throw new Error('Please sign in again.');
  const { v } = rows_('Sessions');
  const row = v.find(r => r[0] === token);
  if (!row || (Date.now() - new Date(row[2]).getTime()) > SESSION_DAYS * 864e5) throw new Error('Session expired. Please sign in again.');
  return row[1];
}

function route_(r) {
  const a = r.action;
  if (a === 'register') return register_(r);
  if (a === 'login') return login_(r);
  const user = userFrom_(r.token);
  if (a === 'logout') { const { s, v } = rows_('Sessions'); v.forEach((x, i) => { if (x[0] === r.token) s.deleteRow(i + 2); }); return { ok: true }; }
  if (a === 'summary') return summary_();
  if (a === 'list') return { ok: true, rows: list_(r.project) };
  if (a === 'add') return add_(r, user);
  if (a === 'adjust') return adjust_(r, user);
  if (a === 'history') return history_(r.project || 'all');
  if (a === 'update') return update_(r, user);
  if (a === 'delete') return del_(r, user);
  if (a === 'otList') return otList_(user);
  if (a === 'otAdd') { ss_().getSheetByName('Overtime').appendRow([Utilities.getUuid(), user, r.date, Number(r.hours) || 0, r.note || '']); return { ok: true }; }
  if (a === 'otDelete') return otDelete_(user, r.id);
  throw new Error('Unknown action');
}

function register_(r) {
  const u = String(r.username || '').trim().toLowerCase();
  if (!/^[a-z0-9._-]{3,30}$/.test(u)) throw new Error('Username must be 3-30 letters, numbers or . _ -');
  if (String(r.password || '').length < 6) throw new Error('Password must be at least 6 characters.');
  const { s, v } = rows_('Users');
  if (v.some(x => x[0] === u)) throw new Error('That username is taken.');
  const salt = Utilities.getUuid();
  s.appendRow([u, r.name || u, salt, hash_(r.password, salt), new Date()]);
  return session_(u, r.name || u);
}

function login_(r) {
  const u = String(r.username || '').trim().toLowerCase();
  const row = rows_('Users').v.find(x => x[0] === u);
  if (!row || hash_(String(r.password || ''), row[2]) !== row[3]) throw new Error('Wrong username or password.');
  return session_(u, row[1]);
}

function session_(u, name) {
  const token = Utilities.getUuid() + Utilities.getUuid();
  ss_().getSheetByName('Sessions').appendRow([token, u, new Date()]);
  return { ok: true, token, name };
}

function sheetFor_(p) { const n = TABS[p]; if (!n) throw new Error('Unknown project'); return ss_().getSheetByName(n); }
function closing_(x) { return (Number(x.received) || 0) - (Number(x.damaged) || 0) + (Number(x.returned) || 0) - (Number(x.transferred) || 0); }
function dstr_(d) { return d instanceof Date ? Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd') : String(d); }

function list_(p) {
  const v = sheetFor_(p).getDataRange().getValues(); v.shift();
  return v.filter(x => x[0]).map(x => ({ id: x[0], date: dstr_(x[1]), item: x[2], received: x[3], damaged: x[4], returned: x[5], transferred: x[6], closing: x[7], comment: x[8] }));
}

function summary_() {
  const o = {};
  Object.keys(TABS).forEach(p => { const l = list_(p); o[p] = { items: l.length, closing: l.reduce((t, x) => t + (Number(x.closing) || 0), 0) }; });
  return { ok: true, summary: o };
}

const HIST_HEAD = ['ID', 'Entry Date', 'Logged At', 'User', 'Section', 'Item', 'Type', 'Quantity', 'Closing After', 'Comment'];
const LABEL = { main: 'Inventory', green: 'Green Dot', red: 'Red Dot' };
const FIELD_COL = { received: 4, damaged: 5, returned: 6, transferred: 7 };
const FIELD_LABEL = { received: 'Received', damaged: 'Damaged', returned: 'Returned', transferred: 'Transferred to production' };

function log_(user, p, date, item, type, qty, closing, note) {
  let s = ss_().getSheetByName('History');
  if (!s) { s = ss_().insertSheet('History'); s.appendRow(HIST_HEAD); s.getRange(1, 1, 1, HIST_HEAD.length).setFontWeight('bold').setBackground('#dbe5ff'); s.setFrozenRows(1); }
  s.appendRow([Utilities.getUuid(), date || dstr_(new Date()), new Date(), user, LABEL[p], item, type, qty, closing, note || '']);
}

// One row per item. Adding an existing item tops up its Received total.
function add_(r, user) {
  const s = sheetFor_(r.project), v = s.getDataRange().getValues();
  const name = String(r.item || '').trim();
  if (!name) throw new Error('Enter an item name.');
  const qty = Number(r.received) || 0, date = r.date || dstr_(new Date());
  for (let i = 1; i < v.length; i++) {
    if (String(v[i][2]).trim().toLowerCase() === name.toLowerCase()) {
      const rec = (Number(v[i][3]) || 0) + qty;
      const cl = closing_({ received: rec, damaged: v[i][4], returned: v[i][5], transferred: v[i][6] });
      s.getRange(i + 1, 4).setValue(rec);
      s.getRange(i + 1, 8).setValue(cl);
      if (r.comment) s.getRange(i + 1, 9).setValue(r.comment);
      log_(user, r.project, date, v[i][2], 'Received', qty, cl, r.comment);
      return { ok: true, merged: true, item: v[i][2], total: rec };
    }
  }
  s.appendRow([Utilities.getUuid(), date, name, qty, 0, 0, 0, qty, r.comment || '']);
  log_(user, r.project, date, name, 'Received (new item)', qty, qty, r.comment);
  return { ok: true, merged: false, item: name, total: qty };
}

// Adds (or subtracts, if negative) a quantity to Received / Damaged / Returned / Transferred.
function adjust_(r, user) {
  const col = FIELD_COL[r.field];
  if (!col) throw new Error('Bad field');
  const q = Number(r.qty);
  if (!q) throw new Error('Enter a quantity.');
  const s = sheetFor_(r.project), v = s.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) {
    if (v[i][0] === r.id) {
      const row = v[i].slice();
      const nt = (Number(row[col - 1]) || 0) + q;
      if (nt < 0) throw new Error('A total cannot go below 0.');
      row[col - 1] = nt;
      const cl = closing_({ received: row[3], damaged: row[4], returned: row[5], transferred: row[6] });
      s.getRange(i + 1, col).setValue(nt);
      s.getRange(i + 1, 8).setValue(cl);
      log_(user, r.project, r.date, row[2], FIELD_LABEL[r.field], q, cl, '');
      return { ok: true };
    }
  }
  throw new Error('Row not found');
}

function update_(r, user) {
  if (r.field !== 'comment') throw new Error('Bad field');
  const s = sheetFor_(r.project), v = s.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) {
    if (v[i][0] === r.id) {
      s.getRange(i + 1, 9).setValue(String(r.value));
      log_(user, r.project, null, v[i][2], 'Comment edited', 0, v[i][7], String(r.value));
      return { ok: true };
    }
  }
  throw new Error('Row not found');
}

function del_(r, user) {
  const s = sheetFor_(r.project), v = s.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) {
    if (v[i][0] === r.id) {
      log_(user, r.project, null, v[i][2], 'Item deleted', 0, v[i][7], '');
      s.deleteRow(i + 1);
      return { ok: true };
    }
  }
  throw new Error('Row not found');
}

function history_(p) {
  const s = ss_().getSheetByName('History');
  if (!s) return { ok: true, rows: [] };
  const v = s.getDataRange().getValues(); v.shift();
  const tz = Session.getScriptTimeZone();
  const rows = v.filter(x => x[0] && (p === 'all' || x[4] === LABEL[p])).reverse().slice(0, 500).map(x => ({
    date: dstr_(x[1]), at: x[2] instanceof Date ? Utilities.formatDate(x[2], tz, 'yyyy-MM-dd HH:mm') : String(x[2]),
    user: x[3], project: x[4], item: x[5], type: x[6], qty: x[7], closing: x[8], note: x[9]
  }));
  return { ok: true, rows };
}

function otList_(user) {
  const { v } = rows_('Overtime');
  return { ok: true, rows: v.filter(x => x[1] === user).map(x => ({ id: x[0], date: dstr_(x[2]), hours: Number(x[3]) || 0, note: x[4] })) };
}

function otDelete_(user, id) {
  const { s, v } = rows_('Overtime');
  for (let i = 0; i < v.length; i++) if (v[i][0] === id && v[i][1] === user) { s.deleteRow(i + 2); return { ok: true }; }
  throw new Error('Row not found');
}
