/**
 * YUKTI login demo backend (Google Apps Script + Google Sheet).
 * Deploy as Web App: Execute as "Me", access "Anyone".
 * The browser never touches the Sheet. It only calls this script.
 *
 * Script Properties (Project Settings > Script properties):
 *   SHEET_ID         id of the Google Sheet (required)
 *   PEPPER           long random string, extra secret added to every password hash (required)
 *   RZP_KEY_ID       Razorpay TEST key id (optional, rzp_test_...)
 *   RZP_KEY_SECRET   Razorpay TEST key secret (optional)
 */
var SESSION_HOURS = 12;
var MAX_FAILS = 5;
var FAIL_WINDOW_SEC = 900;
var HASH_ROUNDS = 300;

function doGet() {
  return json_({ ok: true, service: 'yukti-login-demo' });
}

function doPost(e) {
  var body;
  try { body = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: 'Bad request' }); }
  var action = String(body.action || '');
  try {
    switch (action) {
      case 'signup': return json_(signup_(body));
      case 'login': return json_(login_(body));
      case 'me': return json_(me_(body));
      case 'logout': return json_(logout_(body));
      case 'register': return json_(register_(body));
      case 'myRegistrations': return json_(myRegs_(body));
      case 'adminData': return json_(adminData_(body));
      case 'createOrder': return json_(createOrder_(body));
      case 'verifyPayment': return json_(verifyPayment_(body));
      default: return json_({ ok: false, error: 'Unknown action' });
    }
  } catch (err) {
    log_('error', action, String(err));
    return json_({ ok: false, error: 'Server error' });
  }
}

/* ---------- helpers ---------- */
function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function props_() { return PropertiesService.getScriptProperties(); }
var SS_ = null;
function ss_() { if (!SS_) SS_ = SpreadsheetApp.openById(props_().getProperty('SHEET_ID')); return SS_; }
function sheet_(name) {
  var ss = ss_();
  var sh = ss.getSheetByName(name);
  if (!sh) {
    var heads = {
      Users: ['user_id', 'name', 'email', 'phone', 'college', 'salt', 'pass_hash', 'created_at', 'last_login', 'role'],
      Sessions: ['token_hash', 'user_id', 'created_at', 'expires_at'],
      Registrations: ['reg_id', 'user_id', 'event', 'team_members', 'amount_inr', 'status', 'order_id', 'payment_id', 'delegate_id', 'created_at', 'paid_at'],
      Log: ['time', 'level', 'action', 'detail']
    };
    sh = ss.insertSheet(name);
    sh.appendRow(heads[name]);
    sh.setFrozenRows(1);
  }
  return sh;
}
function hex_(bytes) {
  return bytes.map(function (b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join('');
}
function sha256_(s) {
  return hex_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8));
}
function hashPw_(salt, pw) {
  var pepper = props_().getProperty('PEPPER') || '';
  var key = salt + pepper;
  var h = pw;
  for (var i = 0; i < HASH_ROUNDS; i++) {
    h = hex_(Utilities.computeHmacSha256Signature(h, key));
  }
  return h;
}
function safeEq_(a, b) {
  if (a.length !== b.length) return false;
  var r = 0;
  for (var i = 0; i < a.length; i++) r |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return r === 0;
}
function log_(level, action, detail) {
  try { sheet_('Log').appendRow([new Date(), level, action, String(detail).slice(0, 300)]); } catch (e) {}
}
function findRow_(sh, col, value) {
  var last = sh.getLastRow();
  if (last < 2) return 0;
  var vals = sh.getRange(2, col, last - 1, 1).getValues();
  for (var i = 0; i < vals.length; i++) if (String(vals[i][0]) === String(value)) return i + 2;
  return 0;
}
function withLock_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try { return fn(); } finally { lock.releaseLock(); }
}
function newSession_(userId) {
  var token = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  var now = new Date();
  var exp = new Date(now.getTime() + SESSION_HOURS * 3600 * 1000);
  sheet_('Sessions').appendRow([sha256_(token), userId, now, exp]);
  return token;
}
function userFromToken_(token) {
  if (!token) return null;
  var sh = sheet_('Sessions');
  var row = findRow_(sh, 1, sha256_(String(token)));
  if (!row) return null;
  var r = sh.getRange(row, 1, 1, 4).getValues()[0];
  if (new Date(r[3]).getTime() < Date.now()) return null;
  var us = sheet_('Users');
  var urow = findRow_(us, 1, r[1]);
  if (!urow) return null;
  var u = us.getRange(urow, 1, 1, 10).getValues()[0];
  return { user_id: u[0], name: u[1], email: u[2], phone: u[3], college: u[4], role: String(u[9] || 'user') };
}
function clean_(s, max) { return String(s || '').replace(/[\r\n\t]+/g, ' ').trim().slice(0, max || 100); }
function safeCell_(s) { return /^[=+\-@]/.test(s) ? "'" + s : s; } // block spreadsheet formula injection

/* ---------- auth ---------- */
function signup_(b) {
  var name = clean_(b.name, 80), email = clean_(b.email, 120).toLowerCase();
  var phone = clean_(b.phone, 15), college = clean_(b.college, 100), pw = String(b.password || '');
  if (!name || !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) return { ok: false, error: 'Enter a valid name and email' };
  if (pw.length < 8) return { ok: false, error: 'Password must be at least 8 characters' };
  return withLock_(function () {
    var us = sheet_('Users');
    if (findRow_(us, 3, email)) return { ok: false, error: 'Email already registered' };
    var uid = 'U' + ('00000' + (us.getLastRow())).slice(-5);
    var salt = Utilities.getUuid();
    us.appendRow([uid, safeCell_(name), email, safeCell_(phone), safeCell_(college), salt, hashPw_(salt, pw), new Date(), new Date(), 'user']);
    var token = newSession_(uid);
    log_('info', 'signup', uid);
    return { ok: true, token: token, user: { user_id: uid, name: name, email: email, role: 'user' } };
  });
}

function login_(b) {
  var email = clean_(b.email, 120).toLowerCase(), pw = String(b.password || '');
  var cache = CacheService.getScriptCache();
  var key = 'f_' + sha256_(email);
  var fails = Number(cache.get(key) || 0);
  if (fails >= MAX_FAILS) return { ok: false, error: 'Too many attempts. Try again in 15 minutes.' };
  var us = sheet_('Users');
  var row = findRow_(us, 3, email);
  var ok = false, u;
  if (row) {
    u = us.getRange(row, 1, 1, 10).getValues()[0];
    ok = safeEq_(hashPw_(String(u[5]), pw), String(u[6]));
  }
  var role = ok ? String(u[9] || 'user') : '';
  var mode = String(b.mode || 'user');
  if (ok && mode === 'admin' && role !== 'admin') ok = false;   // not an admin: same generic error
  if (ok && mode !== 'admin' && role === 'admin') {
    return { ok: false, error: 'Admin accounts must use the Admin login page.' };
  }
  if (!ok) {
    cache.put(key, String(fails + 1), FAIL_WINDOW_SEC);
    return { ok: false, error: 'Wrong email or password' };
  }
  cache.remove(key);
  return withLock_(function () {
    us.getRange(row, 9).setValue(new Date());
    var token = newSession_(u[0]);
    log_('info', 'login', u[0]);
    return { ok: true, token: token, user: { user_id: u[0], name: u[1], email: u[2], phone: u[3], college: u[4], role: role } };
  });
}

function me_(b) {
  var u = userFromToken_(b.token);
  return u ? { ok: true, user: u } : { ok: false, error: 'Session expired', expired: true };
}

function logout_(b) {
  return withLock_(function () {
    var sh = sheet_('Sessions');
    var row = findRow_(sh, 1, sha256_(String(b.token || '')));
    if (row) sh.deleteRow(row);
    return { ok: true };
  });
}

/* ---------- registrations ---------- */
var EVENTS = { 'Management Arena': 200, 'Cultural Arena': 150, 'Hackathon': 300 }; // demo prices in INR

function register_(b) {
  var u = userFromToken_(b.token);
  if (!u) return { ok: false, error: 'Session expired', expired: true };
  var ev = clean_(b.event, 60);
  if (!EVENTS.hasOwnProperty(ev)) return { ok: false, error: 'Unknown event' };
  var team = clean_(b.team_members, 300);
  return withLock_(function () {
    var sh = sheet_('Registrations');
    var rid = 'R' + ('00000' + sh.getLastRow()).slice(-5);
    sh.appendRow([rid, u.user_id, ev, safeCell_(team), EVENTS[ev], 'PENDING', '', '', '', new Date(), '']);
    log_('info', 'register', rid);
    return { ok: true, reg_id: rid, amount_inr: EVENTS[ev], status: 'PENDING' };
  });
}

function myRegs_(b) {
  var u = userFromToken_(b.token);
  if (!u) return { ok: false, error: 'Session expired', expired: true };
  var sh = sheet_('Registrations');
  var last = sh.getLastRow(), out = [];
  if (last >= 2) {
    sh.getRange(2, 1, last - 1, 11).getValues().forEach(function (r) {
      if (r[1] === u.user_id) out.push({ reg_id: r[0], event: r[2], team_members: r[3], amount_inr: r[4], status: r[5], delegate_id: r[8] });
    });
  }
  var hasKey = !!props_().getProperty('RZP_KEY_ID');
  return { ok: true, registrations: out, razorpay_ready: hasKey, razorpay_key_id: hasKey ? props_().getProperty('RZP_KEY_ID') : '' };
}

/* ---------- Razorpay (use TEST keys) ---------- */
function createOrder_(b) {
  var u = userFromToken_(b.token);
  if (!u) return { ok: false, error: 'Session expired', expired: true };
  var keyId = props_().getProperty('RZP_KEY_ID'), secret = props_().getProperty('RZP_KEY_SECRET');
  if (!keyId || !secret) return { ok: false, error: 'Razorpay test keys are not set yet' };
  var sh = sheet_('Registrations');
  var row = findRow_(sh, 1, clean_(b.reg_id, 20));
  if (!row) return { ok: false, error: 'Registration not found' };
  var r = sh.getRange(row, 1, 1, 11).getValues()[0];
  if (r[1] !== u.user_id) return { ok: false, error: 'Not your registration' };
  if (r[5] === 'PAID') return { ok: false, error: 'Already paid' };
  // amount always comes from the server, never from the browser
  var res = UrlFetchApp.fetch('https://api.razorpay.com/v1/orders', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { Authorization: 'Basic ' + Utilities.base64Encode(keyId + ':' + secret) },
    payload: JSON.stringify({ amount: Number(r[4]) * 100, currency: 'INR', receipt: r[0] })
  });
  var o = JSON.parse(res.getContentText());
  if (!o.id) { log_('error', 'createOrder', res.getContentText()); return { ok: false, error: 'Could not create order' }; }
  withLock_(function () { sh.getRange(row, 7).setValue(o.id); });
  return { ok: true, order_id: o.id, amount: o.amount, currency: o.currency, key_id: keyId };
}

function verifyPayment_(b) {
  var u = userFromToken_(b.token);
  if (!u) return { ok: false, error: 'Session expired', expired: true };
  var keyId = props_().getProperty('RZP_KEY_ID'), secret = props_().getProperty('RZP_KEY_SECRET');
  var orderId = clean_(b.razorpay_order_id, 60), payId = clean_(b.razorpay_payment_id, 60), sig = clean_(b.razorpay_signature, 128);
  var expected = hex_(Utilities.computeHmacSha256Signature(orderId + '|' + payId, secret));
  if (!safeEq_(expected, sig)) { log_('warn', 'verifyPayment', 'bad signature ' + orderId); return { ok: false, error: 'Signature check failed' }; }
  // second check: ask Razorpay directly that the payment is captured
  var pr = UrlFetchApp.fetch('https://api.razorpay.com/v1/payments/' + encodeURIComponent(payId), {
    muteHttpExceptions: true, headers: { Authorization: 'Basic ' + Utilities.base64Encode(keyId + ':' + secret) }
  });
  var p = JSON.parse(pr.getContentText());
  if (p.order_id !== orderId || (p.status !== 'captured' && p.status !== 'authorized')) return { ok: false, error: 'Payment not confirmed by Razorpay' };
  return withLock_(function () {
    var sh = sheet_('Registrations');
    var row = findRow_(sh, 7, orderId);
    if (!row) return { ok: false, error: 'Order not found' };
    var r = sh.getRange(row, 1, 1, 11).getValues()[0];
    if (r[1] !== u.user_id) return { ok: false, error: 'Not your registration' };
    if (r[5] === 'PAID') return { ok: true, delegate_id: r[8] };
    if (Number(p.amount) !== Number(r[4]) * 100) return { ok: false, error: 'Amount mismatch' };
    var n = Number(props_().getProperty('DELEGATE_SEQ') || 0) + 1;
    props_().setProperty('DELEGATE_SEQ', String(n));
    var did = 'Y27-ON-' + ('0000' + n).slice(-4); // delegate ID only after verified payment
    sh.getRange(row, 6, 1, 6).setValues([['PAID', orderId, payId, did, r[9], new Date()]]);
    log_('info', 'paid', r[0] + ' ' + did);
    return { ok: true, delegate_id: did };
  });
}

/* ---------- admin ---------- */
// Admin is decided only by the "role" column in the Users sheet (only the sheet owner can edit it).
function adminData_(b) {
  var u = userFromToken_(b.token);
  if (!u) return { ok: false, error: 'Session expired', expired: true };
  if (u.role !== 'admin') { log_('warn', 'adminData', 'denied ' + u.user_id); return { ok: false, error: 'Admin only' }; }
  var us = sheet_('Users'), rs = sheet_('Registrations');
  var users = [], regs = [], paid = 0, revenue = 0;
  if (us.getLastRow() >= 2) us.getRange(2, 1, us.getLastRow() - 1, 10).getValues().forEach(function (r) {
    users.push({ user_id: r[0], name: r[1], email: r[2], college: r[4], created_at: r[7], last_login: r[8], role: r[9] || 'user' });
  });
  if (rs.getLastRow() >= 2) rs.getRange(2, 1, rs.getLastRow() - 1, 11).getValues().forEach(function (r) {
    regs.push({ reg_id: r[0], user_id: r[1], event: r[2], amount_inr: r[4], status: r[5], delegate_id: r[8], created_at: r[9] });
    if (r[5] === 'PAID') { paid++; revenue += Number(r[4]); }
  });
  return { ok: true, stats: { users: users.length, registrations: regs.length, paid: paid, revenue_inr: revenue }, users: users, registrations: regs };
}
