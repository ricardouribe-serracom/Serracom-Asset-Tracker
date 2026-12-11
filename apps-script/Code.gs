/**
 * Serracom Inventory Tracker — radio inventory, installs and red tags.
 *
 * Setup (once): make a NEW blank Google Sheet for the app (your shared sheet stays
 * untouched). Paste this file as Code.gs and the page as Index.html, save, then run
 * setupTabs (pick it next to the Run button). Add everyone to the Team tab, then
 * Deploy → New deployment → Web app (Execute as: Me, Who has access: Anyone).
 *
 * Script properties (Project Settings → Script properties):
 *   DATA_SHEET_ID – the ID (or full link) of the sheet the app reads and writes.
 *                   Unset: the sheet this script is attached to.
 *
 * Sign-in: people enter their email, get a 6-digit code by email, and stay signed in
 * on that phone. Only emails on the Team tab can sign in. Removing someone from the
 * Team tab signs them out everywhere. Role "Manager" can mark orders submitted and
 * move any radio anywhere.
 */

var MARKETS = {
  AU: { name: 'AU', tags: 'AU Virtual Red Tag', bad: 'AU Bad Radios - VRT', inv: 'AU Inventory', moves: 'AU Inventory Tracker', store: 'AU WAREHOUSE', cons: 'AU Consumables', stock: 'AU Consumables Stock' },
  HN: { name: 'HN', tags: 'HN Virtual Red Tag', bad: 'HN Bad Radios - VRT', inv: 'HN Inventory', moves: 'HN Inventory Tracker', store: 'HN WAREHOUSE', cons: 'HN Consumables', stock: 'HN Consumables Stock' }
};
var TEAM_TAB = 'Team';
var TEAM_HEADERS = ['EMAIL', 'NAME', 'MARKET', 'TRUCK', 'ROLE'];
var PHOTO_FOLDER = 'Serracom Inventory Tracker Photos';
var INV_HEADERS = ['STATUS', 'RADIO', 'NOTES', 'LOCATION', 'SERIAL NUMBER', 'SCANNED SN', 'ASSET NUMBER', 'SCANNED ASSET', 'DATE OF SCAN', 'PRODUCT CODE', 'LAST MOVED BY', 'LAST MOVED'];
var MOVE_HEADERS = ['Timestamp', 'Transfer Location', 'Serial Number', 'Serial Number Picture', 'Asset Number', 'Asset Number Picture', 'Notes', 'Site ID if Installed', 'Radio Name', 'RADIO', 'MOVED BY'];
var SESSION_DAYS = 120;
var APP_VERSION = '2026-12-07';
var SETTINGS_TAB = 'Settings';
var SITES_TAB = 'Sites';
var SITE_AREAS = { AU: 'Austin', CC: 'Corpus', SA: 'San Antonio', TK: 'Waco', WA: 'Waco', DA: 'Dallas' };

/* ---------- page ---------- */
function doGet(e) {
  if (e && e.parameter && e.parameter.ping) {   // setup check: open …/exec?ping=1 in a browser
    var info = { ok: true, app: 'Serracom Inventory Tracker', sheet: '' };
    info.version = APP_VERSION;
    try { var bk = book_(), st = bk.getSheetByName(SITES_TAB), tm = bk.getSheetByName(TEAM_TAB);
      info.sheet = bk.getName(); info.sites = st ? Math.max(0, st.getLastRow() - 1) : 'no Sites tab (run setupTabs)'; info.team = tm ? Math.max(0, tm.getLastRow() - 1) : 0;
    } catch (err) { info.ok = false; info.error = String(err.message || err); }
    return ContentService.createTextOutput(JSON.stringify(info)).setMimeType(ContentService.MimeType.JSON);
  }
  var out = HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Serracom Inventory Tracker')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover');
  var icon = prop_('ICON_URL');
  if (icon) { try { out.setFaviconUrl(icon); } catch (e) { /* the page still works without an icon */ } }
  return out;
}

/* ---------- API for the home-screen app ---------- */
// The app sends {fn, args, id} and gets {ok, val} or {ok:false, error} back.
// GitHub Pages posts it as plain text (no CORS preflight); the Google-hosted page calls api() directly.
// id: saves made offline are retried; the same id is never applied twice.
var API_FNS = {
  getData: function (a) { return getData(a[0], a[1]); },
  requestCode: function (a) { return requestCode(a[0]); },
  verifyCode: function (a) { return verifyCode(a[0], a[1]); },
  signOut: function (a) { return signOut(a[0]); },
  submitRedTag: function (a) { return submitRedTag(a[0], a[1]); },
  setOrdered: function (a) { return setOrdered(a[0], a[1], a[2], a[3], a[4]); },
  deleteRedTag: function (a) { return deleteRedTag(a[0], a[1], a[2], a[3]); },
  deleteConsumable: function (a) { return deleteConsumable(a[0], a[1], a[2], a[3]); },
  undoInstall: function (a) { return undoInstall(a[0], a[1], a[2], a[3]); },
  editInstallSite: function (a) { return editInstallSite(a[0], a[1], a[2], a[3], a[4]); },
  editRedTag: function (a) { return editRedTag(a[0], a[1], a[2], a[3], a[4], a[5]); },
  receiveOrder: function (a) { return receiveOrder(a[0], a[1], a[2], a[3], a[4]); },
  transferRadio: function (a) { return transferRadio(a[0], a[1], a[2]); },
  installRadio: function (a) { return installRadio(a[0], a[1], a[2]); },
  markBad: function (a) { return markBad(a[0], a[1], a[2], a[3], a[4]); },
  moveRadio: function (a) { return moveRadio(a[0], a[1], a[2], a[3], a[4], a[5], a[6]); },
  moveMarket: function (a) { return moveMarket(a[0], a[1], a[2]); },
  submitConsumable: function (a) { return submitConsumable(a[0], a[1]); },
  moveConsumable: function (a) { return moveConsumable(a[0], a[1]); },
  returnAll: function (a) { return returnAll(a[0], a[1]); },
  setConsOrdered: function (a) { return setConsOrdered(a[0], a[1], a[2], a[3]); },
  closeOut: function (a) { return closeOut(a[0], a[1], a[2], a[3], a[4], a[5], a[6]); },
  closeChatOrder: function (a) { return closeChatOrder(a[0], a[1], a[2], a[3], a[4], a[5]); },
  ingestMail: function (a) { return ingestMail(a[0], a[1]); }
};
/* Where the phone was when the lead saved (if they allowed location). Set per request by api(). */
var GPS_ = null;
function gpsFrom_(args) {
  for (var i = 0; i < args.length; i++) { var g = args[i] && args[i].gps;
    if (g && isFinite(g.lat) && isFinite(g.lng)) return { link: 'https://maps.google.com/?q=' + Number(g.lat).toFixed(6) + ',' + Number(g.lng).toFixed(6), acc: Math.round(Number(g.acc) || 0) }; }
  return null;
}
/** Writes stock-log rows at the bottom, with GPS when the phone sent one. */
function writeRowsGps_(st, h, rows) {
  rows.forEach(function (rw) { putGps_(st, h, rw); });
  var w = Math.max.apply(null, rows.map(function (rw) { return rw.length; }));
  rows.forEach(function (rw) { while (rw.length < w) rw.push(''); });
  st.getRange(nextRow_(st, 1), 1, rows.length, w).setValues(rows);
}
/** Adds GPS and GPS ACCURACY (m) to a row being written, if the phone sent a location. */
function putGps_(sh, h, row) {
  if (!GPS_) return h;
  ensureCol_(sh, 'GPS'); ensureCol_(sh, 'GPS ACCURACY (M)'); var h2 = headers_(sh);
  while (row.length < h2.length) row.push('');
  row[findCol_(h2, ['GPS'])] = GPS_.link; row[findCol_(h2, ['GPS ACCURACY (M)'])] = GPS_.acc || '';
  return h2;
}
function api(body) {
  var out, req, cache, key;
  try {
    req = typeof body === 'string' ? JSON.parse(body) : body;
    var fn = API_FNS.hasOwnProperty(req.fn) ? API_FNS[req.fn] : null;
    if (!fn) throw new Error('BAD_FN');
    if (req.id) {
      cache = CacheService.getScriptCache(); key = 'req_' + String(req.id).replace(/[^\w-]/g, '').slice(0, 60);
      var seen = cache.get(key);
      if (seen) return seen;
    }
    GPS_ = gpsFrom_(req.args || []);
    marketGate_(req.args || []);
    out = JSON.stringify({ ok: true, val: fn(req.args || []) });
    if (key) cache.put(key, out, 21600);
  } catch (err) {
    out = JSON.stringify({ ok: false, error: String(err && err.message || err) });
  }
  return out;
}
/** Leads set up for one market (AU or HN on the Team tab) can only save in that market. Managers and "Both" can use either. */
function marketGate_(args) {
  var a1 = args[1], m = typeof a1 === 'string' && MARKETS[a1] ? a1 : (a1 && typeof a1 === 'object' && MARKETS[a1.market] ? a1.market : '');
  if (!m || typeof args[0] !== 'string' || args[0].length < 16) return;
  var u; try { u = who_(book_(), args[0]); } catch (e) { return; }   // the function itself reports sign-in problems
  var home = String(u.market || '').toUpperCase();
  if (u.role !== 'MANAGER' && MARKETS[home] && home !== m) throw new Error('MARKET_LOCKED:' + home);
}
function doPost(e) {
  return ContentService.createTextOutput(api(e.postData.contents)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------- sign-in ---------- */
/** Emails a 6-digit code to someone on the Team tab. */
function requestCode(email) {
  email = String(email || '').trim().toLowerCase();
  if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) throw new Error('BAD_EMAIL');
  var member = teamMember_(book_(), email);
  if (!member) throw new Error('NOT_ON_TEAM');
  var cache = CacheService.getScriptCache();
  if (cache.get('wait_' + email)) throw new Error('WAIT');
  var code = String(parseInt(Utilities.getUuid().replace(/-/g, '').slice(0, 12), 16) % 1000000);
  while (code.length < 6) code = '0' + code;
  cache.put('code_' + email, JSON.stringify({ code: code, tries: 0 }), 600);
  cache.put('wait_' + email, '1', 45);
  MailApp.sendEmail({
    to: email,
    subject: 'Serracom Inventory Tracker sign-in code: ' + code,
    name: 'Serracom Inventory Tracker',
    body: 'Hi ' + member.name + ',\n\nYour sign-in code is ' + code + '. It expires in 10 minutes.\n\nIf you didn\'t ask for this, you can ignore this email.'
  });
  return JSON.stringify({ ok: true });
}

/** Checks the code and returns a session token that keeps this phone signed in. */
function verifyCode(email, code) {
  email = String(email || '').trim().toLowerCase();
  code = String(code || '').replace(/\D/g, '');
  var cache = CacheService.getScriptCache(), raw = cache.get('code_' + email);
  if (!raw) throw new Error('CODE_EXPIRED');
  var c = JSON.parse(raw);
  if (c.code !== code) {
    c.tries++;
    if (c.tries >= 5) { cache.remove('code_' + email); throw new Error('TOO_MANY'); }
    cache.put('code_' + email, JSON.stringify(c), 600);
    throw new Error('BAD_CODE');
  }
  cache.remove('code_' + email);
  var member = teamMember_(book_(), email);
  if (!member) throw new Error('NOT_ON_TEAM');
  var props = PropertiesService.getScriptProperties(), now = Date.now();
  var all = props.getProperties();
  Object.keys(all).forEach(function (k) {   // tidy up expired sessions
    if (k.indexOf('tok_') !== 0) return;
    try { if (JSON.parse(all[k]).exp < now) props.deleteProperty(k); } catch (e) { props.deleteProperty(k); }
  });
  var token = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
  props.setProperty('tok_' + token, JSON.stringify({ email: email, exp: now + SESSION_DAYS * 864e5 }));
  return JSON.stringify({ token: token, user: member });
}

function signOut(token) {
  if (token) PropertiesService.getScriptProperties().deleteProperty('tok_' + token);
  return JSON.stringify({ ok: true });
}

/** The signed-in team member for a token, or an AUTH error. */
function who_(ss, token) {
  var raw = token ? prop_('tok_' + token) : null;
  if (!raw) throw new Error('AUTH');
  var s = JSON.parse(raw);
  if (s.exp < Date.now()) { PropertiesService.getScriptProperties().deleteProperty('tok_' + token); throw new Error('AUTH'); }
  var m = teamMember_(ss, s.email);
  if (!m) throw new Error('AUTH');
  return m;
}
/** Managers helping a lead: act with that lead's truck; the manager is still the one recorded. */
function actAs_(ss, user, asEmail) {
  if (!asEmail || user.role !== 'MANAGER') return user;
  var m = teamMember_(ss, asEmail);
  if (!m || m.email === user.email) return user;
  return { email: user.email, name: user.name, market: m.market, truck: m.truck, role: 'LEAD', forName: m.name, forEmail: m.email };
}
function byLine_(user) { return user.email + (user.forName ? ' (for ' + user.forName + ')' : ''); }
function requireManager_(m) { if (m.role !== 'MANAGER') throw new Error('MANAGERS_ONLY'); }

function readTeam_(ss) {
  var sh = ss.getSheetByName(TEAM_TAB);
  if (!sh || sh.getLastRow() < 2) return [];
  var h = headers_(sh), rows = sh.getRange(2, 1, sh.getLastRow() - 1, h.length).getValues();
  var col = function (n) { return h.indexOf(n); };
  return rows.map(function (r) {
    var email = String(r[col('EMAIL')] || '').trim().toLowerCase();
    if (!email) return null;
    var name = String(r[col('NAME')] || '').trim() || email.split('@')[0];
    var market = String(r[col('MARKET')] || '').trim().toUpperCase();
    var truck = String(r[col('TRUCK')] || '').trim().toUpperCase();
    var role = String(r[col('ROLE')] || '').trim().toUpperCase() === 'MANAGER' ? 'MANAGER' : 'LEAD';
    var noAlerts = col('ALERTS') >= 0 && /^(NO|N|FALSE|OFF)$/i.test(String(r[col('ALERTS')]).trim());
    return { email: email, name: name, market: MARKETS[market] ? market : 'BOTH', truck: truck, role: role, noAlerts: noAlerts };
  }).filter(Boolean);
}
function teamMember_(ss, email) {
  email = String(email || '').toLowerCase();
  return readTeam_(ss).filter(function (m) { return m.email === email; })[0] || null;
}

/* ---------- reads ---------- */
function getData(token, sitesKey) {
  var ss = book_(), user = who_(ss, token), sk = sitesKey_(ss);
  addNewModels_(ss);
  migrateAntennas_(ss);
  try { processTellworksChecks_(ss); } catch (e) { console.log('Tellworks check: ' + e); }
  var out = { user: user, team: readTeam_(ss).map(function (m) { return { email: m.email, name: m.name, truck: m.truck, market: m.market, role: m.role }; }),
    lookup: readTab_(ss, 'Lookup'), consList: readTab_(ss, CONS_LIST_TAB), extraPhotos: true, leadTruck: true, boxPhoto: true, consStoreOnly: true, alarms: readTab_(ss, ALARMS_TAB), chatParts: readTab_(ss, CHAT_PARTS_TAB), chatSettings: readTab_(ss, CHAT_SETTINGS_TAB), chatOrders: readTab_(ss, CHAT_ORDERS_TAB), settings: readTab_(ss, SETTINGS_TAB), sites: sitesKey && sitesKey === sk ? null : readTab_(ss, SITES_TAB), sitesKey: sk, markets: {}, locations: {}, models: [], tz: ss.getSpreadsheetTimeZone(), book: ss.getName() };
  Object.keys(MARKETS).forEach(function (m) {
    var c = MARKETS[m];
    out.markets[m] = { tags: readTab_(ss, c.tags), bad: readTab_(ss, c.bad), inv: readTab_(ss, c.inv), cons: readTab_(ss, c.cons), stock: readTab_(ss, c.stock) };
    out.locations[m] = listFromValidation_(ss, c.inv, 'D2');
  });
  out.models = listFromValidation_(ss, MARKETS.AU.inv, 'B3');
  return JSON.stringify(out);
}

/** Changes when the Sites tab changes, so phones only download the (long) site list when they need to. */
function sitesKey_(ss) {
  var sh = ss.getSheetByName(SITES_TAB);
  if (!sh) return '';
  var n = sh.getLastRow();
  return n + ':' + (n > 1 ? String(sh.getRange(n, 1).getValue()) : '');
}
function readTab_(ss, name) {
  var sh = ss.getSheetByName(name);
  if (!sh) return null;
  var last = sh.getLastRow(), cols = sh.getLastColumn();
  if (last < 1 || cols < 1) return [];
  var values = sh.getRange(1, 1, last, cols).getValues();
  var end = values.length;   // drop trailing rows that hold nothing but unticked boxes
  while (end > 1 && values[end - 1].every(function (v) { return v === '' || v === false || v === null; })) end--;
  return values.slice(0, end).map(function (r) {
    return r.map(function (v) { return v instanceof Date ? v.toISOString() : v; });
  });
}

function listFromValidation_(ss, tab, a1) {
  var sh = ss.getSheetByName(tab);
  if (!sh) return [];
  var dv = sh.getRange(a1).getDataValidation();
  if (!dv || dv.getCriteriaType() !== SpreadsheetApp.DataValidationCriteria.VALUE_IN_LIST) return [];
  return (dv.getCriteriaValues()[0] || []).map(String);
}

/* ---------- red tags ---------- */
/** Logs a red tag and moves the pulled radio to the lead's truck (or the shop) as bad. */
/** Emails every manager on the Team tab when a red tag is made (put NO in an ALERTS column to opt out).
    Multi-part red tags send one email, with the last part. */
function redTagAlert_(ss, user, f, kind) {
  try {
    if (f.group && !f.alert) return;
    var to = readTeam_(ss).filter(function (m) { return m.role === 'MANAGER' && !m.noAlerts; }).map(function (m) { return m.email; });
    if (!to.length) return;
    var lines = (f.alert && f.alert.length ? f.alert : [kind === 'cons' ? f.qty + ' x ' + f.item : (f.model + ' ' + f.badSn)]).map(function (l) { return '  - ' + String(l).slice(0, 120); });
    var who = user.forName ? user.name + ' for ' + user.forName : user.name;
    var shortTxt = f.group ? (CacheService.getScriptCache().get('short_' + f.group) || '') : (f.short || '');
    MailApp.sendEmail({
      to: to.join(','),
      subject: 'Red tag ' + f.market + ' ' + f.site + ' ' + f.ticket + ' (' + lines.length + (lines.length > 1 ? ' parts' : kind === 'cons' ? ' consumable' : ' part') + ')',
      name: 'Serracom Inventory Tracker',
      body: who + ' made a red tag.\n\nSite: ' + f.site + '\nTicket: ' + f.ticket + '\n\n' + lines.join('\n') +
        (shortTxt ? '\n\nHeads up, warehouse count was short:\n  - ' + shortTxt.split('\n').join('\n  - ') : '') + '\n\nOpen the app to mark the order submitted.'
    });
  } catch (e) { console.log('alert failed: ' + e); }
}

/* Alarms tab: leads pick the alarm and the failure reason comes from it (Dec 10, not turned on in the app yet).
   Columns: ALARM | FAILURE REASON | APPLIES TO | NOTES. The tab is the source of truth, so the reason is set here, not trusted from the phone. */
var ALARMS_TAB = 'Alarms';
function alarmReason_(ss, alarm) {
  var t = readTab_(ss, ALARMS_TAB), want = String(alarm || '').trim().toUpperCase(), hit = '';
  if (!t || !t.length) return '';
  var h = t[0].map(function (x) { return String(x).trim().toUpperCase(); }), ai = h.indexOf('ALARM'), ri = h.indexOf('FAILURE REASON');
  t.slice(1).forEach(function (r) { if (!hit && String(r[ai]).trim().toUpperCase() === want) hit = String(r[ri] || '').trim(); });
  return hit;
}
/** f.alarm (picked from the list) → f.reason from the Alarms tab, and the alarm leads the ALARM NOTES. "OTHER" keeps the lead's own reason. */
function applyAlarm_(ss, f) {
  var alarm = String(f.alarm || '').trim().toUpperCase();
  if (!alarm) return;
  if (alarm !== 'OTHER') { var r = alarmReason_(ss, alarm); if (r) f.reason = r; }
  var extra = String(f.notes || '').trim();
  f.notes = alarm === 'OTHER' ? extra : alarm + (extra ? ' · ' + extra : '');
}
function submitRedTag(token, f) {
  var ss = book_(), user = actAs_(ss, who_(ss, token), f.as), c = market_(f.market);
  applyAlarm_(ss, f);
  if (user.forName) f.notes = (f.notes ? f.notes + ' · ' : '') + 'Logged by ' + user.name + ' for ' + user.forName;
  ['site', 'ticket', 'model', 'badSn', 'reason', 'notes'].forEach(function (k) {
    if (!String(f[k] || '').trim()) throw new Error('MISSING:' + k);
  });
  var photoBad = f.photoBad ? savePhoto_(f.photoBad, f.site + ' ' + f.badSn + ' pulled') : '';
  var extra = (f.extra || []).slice(0, 6).map(function (p, n) { return savePhoto_(p, f.site + ' ' + f.badSn + ' extra ' + (n + 1)); }).filter(String).join(' ');
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = ss.getSheetByName(c.tags);
    if (!sh) throw new Error('NO_TAB:' + c.tags);
    var dup = recentTag_(ss, f.badSn, 30);
    if (dup) throw new Error('DUP_TAG:' + dup.site + '|' + Utilities.formatDate(dup.date, 'America/Chicago', 'MMM d') + '|');
    if (extra) ensureCol_(sh, 'EXTRA PHOTOS');
    if (f.group) ensureCol_(sh, 'GROUP ID');
    if (f.sector) ensureCol_(sh, 'SECTOR');
    var h = headers_(sh), row = blankRow_(h.length);
    var put = function (names, value) { var i = findCol_(h, names); if (i >= 0) row[i] = value; };
    var notesCol = h.findIndex(function (x) { return x.indexOf('ALARM NOTES') === 0; });
    put(['TIMESTAMP'], new Date());
    put(['RADIO'], f.model);
    put(['SITE ID'], f.site);
    put(['INC #', 'INC # / TT NUMBER'], f.ticket);
    put(['SERIAL NUMBER OR ASSET IF NO SN', 'SERIAL NUMBER'], f.badSn);
    put(['FAILURE REASON'], notesCol < 0 && f.notes ? f.reason + ' · ' + f.notes : f.reason);
    put(['ASSET NUMBER'], f.asset || '');
    put(['SECTOR'], String(f.sector || '').toUpperCase());
    if (f.market === 'HN') put(['STATUS'], 'Bad');
    put(['SERIAL NUMBER PICTURE OR ASSET IF NO SN', 'SERIAL NUMBER PICTURE'], photoBad);
    put(['EMAIL ADDRESS'], user.email);
    put(['GROUP ID'], f.group || '');
    put(['EXTRA PHOTOS'], extra);
    if (notesCol >= 0) row[notesCol] = f.notes || '';
    putGps_(sh, h, row);
    var r = nextRow_(sh, 1);
    sh.getRange(r, 1, 1, row.length).setValues([row]);
    // the pulled radio leaves the site: it's now bad and riding with whoever pulled it
    var box = !!f.box || /BAD OUT THE BOX/i.test(String(f.reason));
    addSite_(ss, f.site, f.market, user);
    var inv = pullToInventory_(ss, user, c, { sn: f.badSn, model: f.model, asset: f.asset, site: f.site, status: box ? 'BAD OUT THE BOX' : 'BAD' });
    if (String(f.model).toUpperCase() === 'AOSD')
      f.short = installFromTruck_(ss, c, user, 'AOSD', 1, f.site, 'Red tag ' + f.ticket + ' (replaces ' + f.badSn + ')', '', f.group);
    redTagAlert_(ss, user, f, 'asset');
    return JSON.stringify({ ok: true, row: r, inv: inv });
  } finally {
    lock.releaseLock();
  }
}
/** A red tag for this serial (either market) in the last `days` days, or null. The same radio can come back from Tellworks months later. */
function recentTag_(ss, sn, days) {
  var want = String(sn || '').toUpperCase().replace(/\s+/g, ''), since = Date.now() - days * 864e5, hit = null;
  if (!want) return null;
  Object.keys(MARKETS).forEach(function (m) {
    var sh = ss.getSheetByName(MARKETS[m].tags);
    if (hit || !sh || sh.getLastRow() < 2) return;
    var v = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues(), h = v[0].map(function (x) { return String(x).trim().toUpperCase(); });
    var ts = findCol_(h, ['TIMESTAMP']), sc = findCol_(h, ['SERIAL NUMBER OR ASSET IF NO SN', 'SERIAL NUMBER']), st = findCol_(h, ['SITE ID']);
    if (ts < 0 || sc < 0) return;
    for (var i = v.length - 1; i >= 1; i--) {
      var d = v[i][ts];
      if (String(v[i][sc]).toUpperCase().replace(/\s+/g, '') !== want || !(d instanceof Date) || d.getTime() < since) continue;
      hit = { site: st >= 0 ? String(v[i][st]) : '', date: d, market: m };
      break;
    }
  });
  return hit;
}
/**
 * One time: FFVV and HBXX antennas aren't serialized by T-Mobile, so they're consumables now.
 * Each serialized row becomes +1 on the Consumables Stock tab at its location (good spares only), is copied to the
 * "Removed Antenna SNs" tab as a backup, then deleted from the inventory tab. Resting stock moves to the Consumables List.
 */
function migrateAntennas_(ss) {
  var props = PropertiesService.getScriptProperties();
  if (props.getProperty('ANTENNA_MOVE') === '1') return;
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return;
  try {
    if (props.getProperty('ANTENNA_MOVE') === '1') return;
    var NAMES = ['FFVV', 'HBXX'], now = new Date(), backup = ss.getSheetByName('Removed Antenna SNs');
    Object.keys(MARKETS).forEach(function (m) {
      var c = MARKETS[m], sh = ss.getSheetByName(c.inv), st = ss.getSheetByName(c.stock);
      if (!sh || !st || sh.getLastRow() < 2) return;
      var h = headers_(sh), last = sh.getLastRow(), vals = sh.getRange(1, 1, last, h.length).getValues();
      var ri = findCol_(h, ['RADIO']), si = findCol_(h, ['STATUS']), li = findCol_(h, ['LOCATION']), ni = findCol_(h, ['SERIAL NUMBER']);
      var sth = headers_(st);
      for (var r = last; r >= 2; r--) {
        var row = vals[r - 1], model = String(row[ri]).trim().toUpperCase();
        if (NAMES.indexOf(model) < 0) continue;
        var loc = String(row[li]).trim().toUpperCase(), good = /^GOOD/i.test(String(row[si]).trim());
        if (good && loc && loc !== 'SITE' && loc !== 'TELLWORKS') {
          var lr = blankRow_(sth.length), put = function (n, v) { var i = findCol_(sth, [n]); if (i >= 0) lr[i] = v; };
          put('TIMESTAMP', now); put('CONSUMABLE', model); put('QTY', 1); put('FROM', 'NEW STOCK'); put('TO', loc); put('ACTION', 'NEW');
          put('NOTES', 'Moved from serialized inventory (SN ' + row[ni] + ')'); put('BY', 'app'); put('ENTRY ID', 'antenna');
          st.getRange(nextRow_(st, 1), 1, 1, lr.length).setValues([lr]);
        }
        if (!backup) { backup = ss.insertSheet('Removed Antenna SNs'); backup.getRange(1, 1, 1, h.length + 2).setValues([['MARKET', 'REMOVED ON'].concat(h)]).setFontWeight('bold'); }
        backup.appendRow([m, now].concat(row));
        sh.deleteRow(r);
      }
    });
    // resting stock for the antennas moves to the Consumables List (only where that list is still blank)
    var set = ss.getSheetByName(SETTINGS_TAB), cl = ss.getSheetByName(CONS_LIST_TAB);
    if (set && cl && set.getLastRow() > 1 && cl.getLastRow() > 1) {
      var sh2 = headers_(set), smi = findCol_(sh2, ['MODEL']), sa = findCol_(sh2, ['AU RESTING STOCK']), sn = findCol_(sh2, ['HN RESTING STOCK']);
      var rest = {}; set.getRange(2, 1, set.getLastRow() - 1, sh2.length).getValues().forEach(function (x) { rest[String(x[smi]).trim().toUpperCase()] = [sa >= 0 ? x[sa] : '', sn >= 0 ? x[sn] : '']; });
      var ch = headers_(cl), cn = findCol_(ch, ['NAME']), ca = findCol_(ch, ['AU RESTING STOCK']), chn = findCol_(ch, ['HN RESTING STOCK']);
      cl.getRange(2, 1, cl.getLastRow() - 1, ch.length).getValues().forEach(function (x, i) {
        var k = rest[String(x[cn]).trim().toUpperCase()];
        if (!k || NAMES.indexOf(String(x[cn]).trim().toUpperCase()) < 0) return;
        if (ca >= 0 && x[ca] === '' && k[0] !== '') cl.getRange(i + 2, ca + 1).setValue(k[0]);
        if (chn >= 0 && x[chn] === '' && k[1] !== '') cl.getRange(i + 2, chn + 1).setValue(k[1]);
      });
      // they no longer count toward radio spares
      set.getRange(2, 1, set.getLastRow() - 1, sh2.length).getValues().forEach(function (x, i) {
        if (NAMES.indexOf(String(x[smi]).trim().toUpperCase()) < 0) return;
        if (sa >= 0) set.getRange(i + 2, sa + 1).setValue(0);
        if (sn >= 0) set.getRange(i + 2, sn + 1).setValue(0);
      });
    }
    props.setProperty('ANTENNA_MOVE', '1');
  } finally {
    lock.releaseLock();
  }
}

/** A consumable used on a swap (jumper, fiber, SFP). No serial; it's ordered on CHAT like a red tag. */
/** Count of each consumable at one location, from the stock log (a COUNT resets the total). */
function stockAt_(st, loc) {
  var h = headers_(st), out = {}, ix = function (n) { return findCol_(h, [n]); };
  if (st.getLastRow() < 2) return out;
  loc = String(loc).trim().toUpperCase();
  st.getRange(2, 1, st.getLastRow() - 1, h.length).getValues().forEach(function (r) {
    var it = String(r[ix('CONSUMABLE')]).trim().toUpperCase(), q = Number(r[ix('QTY')]) || 0, a = String(r[ix('ACTION')]).toUpperCase();
    var fr = String(r[ix('FROM')]).trim().toUpperCase(), to = String(r[ix('TO')]).trim().toUpperCase();
    if (!it) return;
    if (a === 'COUNT') { if (to === loc) out[it] = q; return; }
    if (fr === loc) out[it] = (out[it] || 0) - q;
    if (to === loc) out[it] = (out[it] || 0) + q;
  });
  return out;
}
/** A red tag put consumables up at a site. Consumables are kept in the warehouse only (Dec 10), so they come off the warehouse count.
    If the warehouse count was short, the manager is told in the red tag email. Returns that note, or ''. */
function installFromTruck_(ss, c, user, item, qty, site, note, entry, group) {
  var st = ss.getSheetByName(c.stock); if (!st) return '';
  var store = String(c.store).toUpperCase(), have = Math.max(0, stockAt_(st, store)[String(item).toUpperCase()] || 0);
  var h = headers_(st), r = blankRow_(h.length), put = function (k, v) { var i = findCol_(h, [k]); if (i >= 0) r[i] = v; };
  put('TIMESTAMP', new Date()); put('CONSUMABLE', item); put('QTY', qty); put('FROM', store); put('TO', 'SITE'); put('ACTION', 'INSTALL');
  put('SITE ID', site); put('NOTES', note + (have < qty ? ' · warehouse count was ' + have : '')); put('BY', user.email); put('ENTRY ID', entry || '');
  writeRowsGps_(st, h, [r]);
  if (have < qty) {   // tell the manager in the red tag email
    var msg = qty + ' x ' + item + ' used, but the warehouse count was ' + have + '. Recount it with Set a count.';
    if (group) { var ca = CacheService.getScriptCache(), k = 'short_' + group; ca.put(k, ((ca.get(k) || '') + '\n' + msg).trim(), 3600); }
    return msg;
  }
  return '';
}
/** One time (Dec 10): consumables are warehouse only. Whatever is still counted on trucks goes back to the warehouse count. */
function consStoreOnly_(ss, props) {
  if (props.getProperty('CONS_STORE_ONLY') === '1') return;
  Object.keys(MARKETS).forEach(function (m) {
    var c = MARKETS[m], st = ss.getSheetByName(c.stock); if (!st || st.getLastRow() < 2) return;
    var h = headers_(st), store = String(c.store).toUpperCase(), locs = {}, fi = findCol_(h, ['FROM']), ti = findCol_(h, ['TO']);
    st.getRange(2, 1, st.getLastRow() - 1, h.length).getValues().forEach(function (r) { [r[fi], r[ti]].forEach(function (l) { l = String(l).trim().toUpperCase(); if (l) locs[l] = 1; }); });
    var rows = [], now = new Date();
    Object.keys(locs).filter(function (l) { return l !== store && l !== 'SITE' && l !== 'NEW STOCK'; }).forEach(function (loc) {
      var have = stockAt_(st, loc);
      Object.keys(have).forEach(function (it) {
        var q = have[it]; if (!q) return;
        var r = blankRow_(h.length), put = function (k, v) { var i = findCol_(h, [k]); if (i >= 0) r[i] = v; };
        put('TIMESTAMP', now); put('CONSUMABLE', it); put('BY', 'app');
        if (q > 0) { put('QTY', q); put('FROM', loc); put('TO', store); put('ACTION', 'MOVE'); put('NOTES', 'Consumables are warehouse only now: moved back from ' + loc); }
        else { put('QTY', 0); put('TO', loc); put('ACTION', 'COUNT'); put('NOTES', 'Consumables are warehouse only now: ' + loc + ' was ' + q + ', set to 0'); }
        rows.push(r);
      });
    });
    if (rows.length) st.getRange(st.getLastRow() + 1, 1, rows.length, h.length).setValues(rows);
  });
  props.setProperty('CONS_STORE_ONLY', '1');
}
function submitConsumable(token, f) {
  var ss = book_(), user = actAs_(ss, who_(ss, token), f.as), c = market_(f.market);
  applyAlarm_(ss, f);
  if (user.forName) f.notes = (f.notes ? f.notes + ' · ' : '') + 'Logged by ' + user.name + ' for ' + user.forName;
  ['site', 'ticket', 'item', 'reason', 'sector', 'notes'].forEach(function (k) {
    if (!String(f[k] || '').trim()) throw new Error('MISSING:' + k);
  });
  var qty = Math.floor(Number(f.qty));
  if (!(qty >= 1 && qty <= 50)) throw new Error('BAD_QTY');
  var photo = f.photo && f.photo.data ? savePhoto_(f.photo, f.site + ' ' + f.item + ' consumable') : '';
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = ss.getSheetByName(c.cons);
    if (!sh) throw new Error('NO_TAB:' + c.cons);
    ensureCol_(sh, 'ENTRY ID'); if (f.group) ensureCol_(sh, 'GROUP ID');
    var h = headers_(sh), row = blankRow_(h.length), now = new Date(), entry = Utilities.getUuid().slice(0, 8);
    var put = function (name, value) { var i = findCol_(h, [name]); if (i >= 0) row[i] = value; };
    put('TIMESTAMP', now); put('SITE ID', f.site); put('INC #', f.ticket); put('CATEGORY', f.cat || '');
    put('CONSUMABLE', f.item); put('PART NAME', f.part || ''); put('QTY', 1); put('FAILURE REASON', f.reason);
    put('SECTOR', String(f.sector).toUpperCase()); put('ALARM NOTES', f.notes); put('EMAIL ADDRESS', user.email); put('PHOTO', photo);
    put('ORDER SUBMITTED', false); put('ENTRY ID', entry); put('GROUP ID', f.group || '');
    // one row per unit used: 3 jumpers = 3 rows, tied together by ENTRY ID
    putGps_(sh, h, row);
    var rows = []; for (var q = 0; q < qty; q++) rows.push(row.slice());
    var r = nextRow_(sh, 1);
    sh.getRange(r, 1, qty, row.length).setValues(rows);
    // the replacement went up at the site: install it there and take it off the warehouse count in the same step
    var from = String(c.store).toUpperCase();
    f.short = installFromTruck_(ss, c, user, f.item, qty, f.site, 'Red tag ' + f.ticket, entry, f.group);
    addSite_(ss, f.site, f.market, user);
    redTagAlert_(ss, user, f, 'cons');
    return JSON.stringify({ ok: true, row: r, installedFrom: from, short: f.short });
  } finally {
    lock.releaseLock();
  }
}
/**
 * Consumable stock moves, counted by quantity (no serials). One row on the market's Consumables Stock tab:
 *   pick up / drop off (FROM → TO), NEW STOCK → warehouse, install (FROM → SITE), or a manager's COUNT (sets the number at a location).
 */
function moveConsumable(token, f) {
  var ss = book_(), user = actAs_(ss, who_(ss, token), f.as), c = market_(f.market);
  var action = String(f.action || '').toUpperCase(), item = String(f.item || '').trim(), qty = Math.floor(Number(f.qty));
  if (!item) throw new Error('MISSING:item');
  if (['MOVE', 'NEW', 'INSTALL', 'COUNT'].indexOf(action) < 0) throw new Error('BAD_ACTION');
  if (action === 'COUNT') { requireManager_(user); if (!(qty >= 0 && qty <= 9999)) throw new Error('BAD_QTY'); }
  else if (!(qty >= 1 && qty <= 200)) throw new Error('BAD_QTY');
  var mine = truckOf_(user), from = String(f.from || '').trim().toUpperCase(), to = String(f.to || '').trim().toUpperCase();
  if (action === 'NEW') { from = 'NEW STOCK'; to = c.store; }   // consumables are warehouse only
  if (action === 'MOVE' && user.role !== 'MANAGER') throw new Error('CONS_STORE_ONLY');
  if (action === 'INSTALL') { if (!f.site) throw new Error('MISSING:site'); to = 'SITE'; from = from || mine || c.store; }
  if (action === 'COUNT') { from = ''; if (!to) throw new Error('MISSING:location'); }
  if (action === 'MOVE' && (!from || !to || from === to)) throw new Error('MISSING:location');
  if (user.role !== 'MANAGER') {
    // leads move stock between the warehouse and their own truck
    var ok = function (l) { return l === c.store || l === mine || l === 'SITE' || l === 'NEW STOCK'; };
    if (!ok(from) || !ok(to)) throw new Error('NO_TRUCK');
  }
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = ss.getSheetByName(c.stock);
    if (!sh) throw new Error('NO_TAB:' + c.stock);
    var h = headers_(sh), row = blankRow_(h.length), put = function (n, v) { var i = findCol_(h, [n]); if (i >= 0) row[i] = v; };
    put('TIMESTAMP', new Date()); put('CONSUMABLE', item); put('QTY', qty); put('FROM', from); put('TO', to); put('ACTION', action);
    put('SITE ID', f.site || ''); put('NOTES', String(f.notes || '') + (user.forName ? (f.notes ? ' · ' : '') + 'Logged by ' + user.name + ' for ' + user.forName : ''));
    put('BY', user.email); put('ENTRY ID', Utilities.getUuid().slice(0, 8));
    putGps_(sh, h, row);
    var r = nextRow_(sh, 1);
    sh.getRange(r, 1, 1, row.length).setValues([row]);
    if (action === 'INSTALL') addSite_(ss, f.site, f.market, user);
    return JSON.stringify({ ok: true, row: r, from: from, to: to });
  } finally {
    lock.releaseLock();
  }
}

/**
 * Return everything on a lead's truck to the market's warehouse in one go (leads leaving the market).
 * kind 'asset': every radio/AOSD row at the truck (good or bad) moves to the warehouse, one log line each.
 * kind 'cons': whatever count of each consumable is on the truck moves to the warehouse.
 */
function returnAll(token, f) {
  var ss = book_(), user = actAs_(ss, who_(ss, token), f.as), c = market_(f.market);
  var truck = String(f.truck || truckOf_(user)).trim().toUpperCase();
  if (!truck) throw new Error('NO_TRUCK');
  if (user.role !== 'MANAGER' && truck !== truckOf_(user).toUpperCase()) throw new Error('NO_TRUCK');
  var lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    var moved = [];
    if (f.kind === 'cons') {
      var st = ss.getSheetByName(c.stock);
      if (!st) throw new Error('NO_TAB:' + c.stock);
      var h = headers_(st), vals = st.getLastRow() > 1 ? st.getRange(2, 1, st.getLastRow() - 1, h.length).getValues() : [];
      var ix = function (n) { return findCol_(h, [n]); }, onTruck = {};
      vals.forEach(function (r) {
        var it = String(r[ix('CONSUMABLE')]).trim(), q = Number(r[ix('QTY')]) || 0, a = String(r[ix('ACTION')]).toUpperCase();
        var fr = String(r[ix('FROM')]).trim().toUpperCase(), to = String(r[ix('TO')]).trim().toUpperCase();
        if (!it) return;
        if (a === 'COUNT') { if (to === truck) onTruck[it] = q; return; }
        if (fr === truck) onTruck[it] = (onTruck[it] || 0) - q;
        if (to === truck) onTruck[it] = (onTruck[it] || 0) + q;
      });
      var rows = [], now = new Date();
      Object.keys(onTruck).forEach(function (it) {
        if (onTruck[it] <= 0) return;
        var row = blankRow_(h.length), put = function (n, v) { var i = ix(n); if (i >= 0) row[i] = v; };
        put('TIMESTAMP', now); put('CONSUMABLE', it); put('QTY', onTruck[it]); put('FROM', truck); put('TO', c.store); put('ACTION', 'MOVE');
        put('NOTES', 'Return all to warehouse'); put('BY', user.email); put('ENTRY ID', Utilities.getUuid().slice(0, 8));
        rows.push(row); moved.push(onTruck[it] + ' × ' + it);
      });
      if (rows.length) writeRowsGps_(st, h, rows);
    } else {
      var sh = ss.getSheetByName(c.inv);
      if (!sh) throw new Error('NO_TAB:' + c.inv);
      var col = function (n) { return invCol_(sh, n); }, last = sh.getLastRow();
      if (last >= 2) {
        var locs = sh.getRange(2, col('LOCATION'), last - 1, 1).getValues();
        locs.forEach(function (l, i) {
          if (String(l[0]).trim().toUpperCase() !== truck) return;
          var r = i + 2, sn = sh.getRange(r, col('SERIAL NUMBER')).getValue(), model = sh.getRange(r, col('RADIO')).getValue();
          sh.getRange(r, col('LOCATION')).setValue(c.store);
          stampRow_(sh, r, user);
          logMove_(ss, c, { loc: c.store, sn: norm_(sn), model: model, by: byLine_(user), notes: 'Return all to warehouse from ' + truck });
          moved.push(String(sn));
        });
      }
    }
    return JSON.stringify({ ok: true, moved: moved, to: c.store });
  } finally {
    lock.releaseLock();
  }
}

/** Manager marks a consumable's CHAT order submitted (or undoes it), for every row of that entry. */
function setConsOrdered(token, market, rows, value) {
  var ss = book_(), user = who_(ss, token), c = market_(market);
  requireManager_(user);
  var sh = ss.getSheetByName(c.cons);
  rows = [].concat(rows);
  if (!sh || !rows.length) throw new Error('NOT_FOUND');
  var last = sh.getLastRow(), oc = ensureCol_(sh, 'ORDER SUBMITTED'), mc = ensureCol_(sh, 'ORDER MARKED BY'), dc = ensureCol_(sh, 'ORDERED ON');
  rows.forEach(function (row) {
    row = Number(row);
    if (row < 2 || row > last) throw new Error('NOT_FOUND');
    sh.getRange(row, oc).setValue(!!value);
    sh.getRange(row, mc).setValue(value ? user.email + ' · ' + stamp_(ss) : '');
    sh.getRange(row, dc).setValue(value ? new Date() : '');
  });
  return JSON.stringify({ ok: true, rows: rows });
}

function pullToInventory_(ss, user, c, d) {
  var sn = norm_(d.sn);
  if (!/^[A-Z0-9]{6,20}$/.test(sn)) return null;
  var hit = findAnywhere_(ss, sn), mc = hit ? hit.c : c, sh = hit ? hit.sh : invSheet_(ss, c), r = hit ? hit.r : nextInvRow_(sh);
  var col = function (n) { return invCol_(sh, n); }, dest = truckOf_(user) || mc.store;
  var from = hit ? String(sh.getRange(r, col('LOCATION')).getValue()) : '';
  if (!hit) {
    sh.getRange(r, col('SERIAL NUMBER')).setValue(sn);
    sh.getRange(r, col('RADIO')).setValue(d.model || '');
    sh.getRange(r, col('DATE OF SCAN')).setValue(new Date());
  }
  if (d.asset && !String(sh.getRange(r, col('ASSET NUMBER')).getValue()).trim()) sh.getRange(r, col('ASSET NUMBER')).setValue(norm_(d.asset));
  sh.getRange(r, col('STATUS')).setValue(d.status);
  sh.getRange(r, col('LOCATION')).setValue(dest);
  sh.getRange(r, col('NOTES')).setValue('Pulled from ' + d.site);
  stampRow_(sh, r, user);
  logMove_(ss, mc, { loc: dest, sn: sn, model: d.model, asset: d.asset || '', by: byLine_(user), notes: 'Pulled from ' + d.site + ' as ' + d.status + ' (red tag)' + (from ? ', was ' + from : ', added') });
  return { action: hit ? 'moved' : 'added', to: dest, status: d.status };
}

function setOrdered(token, market, tagRow, badSn, value) {
  var ss = book_(), user = who_(ss, token), c = market_(market);
  requireManager_(user);
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var b = badRow_(ss, c, tagRow, badSn);
    b.sh.getRange(b.r, b.boxCol).setValue(!!value);
    b.sh.getRange(b.r, ensureCol_(b.sh, 'ORDER MARKED BY')).setValue(value ? user.email + ' · ' + stamp_(ss) : '');
    if (value) b.sh.getRange(b.r, ensureCol_(b.sh, 'ORDERED ON')).setValue(new Date());
    // the radio stays with the lead until it's dropped off (Returned & closed out). Undo still puts back
    // a radio that an older version of the app sent to Tellworks on submit.
    if (!value && String(b.sh.getRange(b.r, ensureCol_(b.sh, 'RETURNED ON')).getValue()).trim()) throw new Error('ALREADY_CLOSED');
    var moved = value ? '' : orderToTellworks_(ss, user, c, b, badSn, false, 'Order undone');
    return JSON.stringify({ ok: true, row: b.r, moved: moved });
  } finally {
    lock.releaseLock();
  }
}
/**
 * Returned & closed out: the pulled radio goes to Tellworks. Undo puts it back where it was.
 * Where it was is kept in the PRE-TELLWORKS LOCATION column on the Bad Radios tab.
 */
function orderToTellworks_(ss, user, c, b, badSn, value, why) {
  var sh = ss.getSheetByName(c.inv);
  if (!sh) return '';
  var col = function (n) { return invCol_(sh, n); }, r = findSerialRow_(sh, badSn, col('SERIAL NUMBER') - 1);
  if (r < 2) return '';
  var prevCol = ensureCol_(b.sh, 'PRE-TELLWORKS LOCATION');
  var loc = String(sh.getRange(r, col('LOCATION')).getValue()).trim().toUpperCase(), model = sh.getRange(r, col('RADIO')).getValue();
  if (value) {
    if (loc === 'TELLWORKS') return '';
    b.sh.getRange(b.r, prevCol).setValue(loc);
    sh.getRange(r, col('LOCATION')).setValue('TELLWORKS');
    sh.getRange(r, col('SHIPPED')).setValue(new Date());
    stampRow_(sh, r, user);
    logMove_(ss, c, { loc: 'TELLWORKS', sn: norm_(badSn), model: model, by: byLine_(user), notes: (why || 'Sent to Tellworks') + (loc ? ', was ' + loc : '') });
    return 'TELLWORKS';
  }
  var prev = String(b.sh.getRange(b.r, prevCol).getValue()).trim();
  if (loc !== 'TELLWORKS' || !prev) return '';
  sh.getRange(r, col('LOCATION')).setValue(prev);
  sh.getRange(r, col('SHIPPED')).setValue('');
  b.sh.getRange(b.r, prevCol).setValue('');
  stampRow_(sh, r, user);
  logMove_(ss, c, { loc: prev, sn: norm_(badSn), model: model, by: byLine_(user), notes: (why || 'Undone') + ', moved back from Tellworks' });
  return prev;
}
/** The replacement arrived: adds it to inventory and closes out the order. */
function receiveOrder(token, market, tagRow, badSn, d) {
  var ss = book_(), user = actAs_(ss, who_(ss, token), d && d.as), c = market_(market);
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var b = badRow_(ss, c, tagRow, badSn);
    if (String(b.sh.getRange(b.r, ensureCol_(b.sh, 'REPLACEMENT RECEIVED')).getValue()).trim()) throw new Error('ALREADY_RECEIVED');
    var t = transfer_(ss, user, c, d);
    b.sh.getRange(b.r, ensureCol_(b.sh, 'REPLACEMENT RECEIVED')).setValue(new Date());
    b.sh.getRange(b.r, ensureCol_(b.sh, 'RECEIVED SN')).setValue(norm_(d.sn));
    b.sh.getRange(b.r, ensureCol_(b.sh, 'RECEIVED BY')).setValue(byLine_(user));
    return JSON.stringify({ ok: true, row: b.r, transfer: t });
  } finally {
    lock.releaseLock();
  }
}
/** Copies deleted red tag rows here first, so a mistake can be put back by hand. */
function keepDeleted_(ss, user, tab, h, vals) {
  var bk = ss.getSheetByName('Deleted Red Tags') || ss.insertSheet('Deleted Red Tags');
  if (bk.getLastRow() < 1) bk.getRange(1, 1, 1, 3).setValues([['DELETED ON', 'DELETED BY', 'FROM TAB']]).setFontWeight('bold');
  var at = bk.getLastRow() + 1;
  bk.getRange(at, 1, 1, h.length + 3).setValues([['', '', 'HEADERS →'].concat(h)]);
  bk.getRange(at + 1, 1, vals.length, h.length + 3).setValues(vals.map(function (v) { return [new Date(), user.email, tab].concat(v); }));
}
/**
 * Managers: delete one red tag part. The Bad Radios tab mirrors the red tag tab row for row (formulas) and keeps the
 * order / return columns typed beside each row, so those typed columns move up one row to stay lined up.
 * Inventory isn't changed.
 */
function deleteRedTag(token, market, tagRow, badSn) {
  var ss = book_(), user = who_(ss, token), c = market_(market);
  requireManager_(user);
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = ss.getSheetByName(c.tags);
    if (!sh) throw new Error('NO_TAB:' + c.tags);
    var h = headers_(sh), sc = findCol_(h, ['SERIAL NUMBER OR ASSET IF NO SN', 'SERIAL NUMBER']);
    tagRow = Number(tagRow);
    if (sc < 0 || !(tagRow >= 2 && tagRow <= sh.getLastRow()) || norm_(sh.getRange(tagRow, sc + 1).getValue()) !== norm_(badSn)) throw new Error('NOT_FOUND');
    keepDeleted_(ss, user, c.tags, h, sh.getRange(tagRow, 1, 1, h.length).getValues());
    var bad = ss.getSheetByName(c.bad);
    if (bad) {
      var bh = headers_(bad), box = findCol_(bh, ['CHAT ORDER SUBMITTED?']) + 1, last = bad.getLastRow(), w = bad.getLastColumn() - box + 1;
      if (box > 0 && w > 0 && last >= tagRow) {
        if (last > tagRow) bad.getRange(tagRow, box, last - tagRow, w).setValues(bad.getRange(tagRow + 1, box, last - tagRow, w).getValues());
        var blank = []; for (var i = 0; i < w; i++) blank.push(i === 0 ? false : '');
        bad.getRange(last, box, 1, w).setValues([blank]);
      }
    }
    sh.deleteRow(tagRow);
    return JSON.stringify({ ok: true });
  } finally {
    lock.releaseLock();
  }
}
/* ---------- Managers: fix installs and red tags ---------- */
/** The installed radio at inventory row `invRow` (serial checked), or throws. */
function installedRow_(sh, invRow, sn) {
  var col = function (n) { return invCol_(sh, n); }; invRow = Number(invRow);
  if (!(invRow >= 2 && invRow <= sh.getLastRow()) || norm_(sh.getRange(invRow, col('SERIAL NUMBER')).getValue()) !== norm_(sn)) throw new Error('NOT_FOUND');
  if (String(sh.getRange(invRow, col('LOCATION')).getValue()).trim().toUpperCase() !== 'SITE') throw new Error('NOT_INSTALLED');
  return invRow;
}
/** Delete an install done to the wrong site: the radio goes back to the truck of whoever installed it, so they can install it again. */
function undoInstall(token, market, invRow, sn) {
  var ss = book_(), user = who_(ss, token), c = market_(market);
  requireManager_(user);
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = invSheet_(ss, c), col = function (n) { return invCol_(sh, n); }, r = installedRow_(sh, invRow, sn);
    var site = String(sh.getRange(r, col('NOTES')).getValue()).trim(), by = String(sh.getRange(r, col('LAST MOVED BY')).getValue()).trim().toLowerCase();
    var p = readTeam_(ss).filter(function (x) { return String(x.email).toLowerCase() === by; })[0], dest = (p && p.truck) || c.store;
    sh.getRange(r, col('LOCATION')).setValue(dest); sh.getRange(r, col('NOTES')).setValue('');
    stampRow_(sh, r, user);
    logMove_(ss, c, { loc: dest, sn: norm_(sn), model: sh.getRange(r, col('RADIO')).getValue(), asset: String(sh.getRange(r, col('ASSET NUMBER')).getValue()).replace(/^NA$/, ''),
      by: byLine_(user), photo: '', notes: 'Install at ' + (site || 'no site') + ' deleted by a manager. Back to ' + dest + ' to install again' });
    return JSON.stringify({ ok: true, to: dest });
  } finally { lock.releaseLock(); }
}
/** Change the site an installed radio is at. */
function editInstallSite(token, market, invRow, sn, site) {
  var ss = book_(), user = who_(ss, token), c = market_(market);
  requireManager_(user);
  site = String(site || '').trim().toUpperCase(); if (!/^[A-Z0-9]{5,12}$/.test(site)) throw new Error('MISSING:site');
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = invSheet_(ss, c), col = function (n) { return invCol_(sh, n); }, r = installedRow_(sh, invRow, sn), old = String(sh.getRange(r, col('NOTES')).getValue()).trim();
    sh.getRange(r, col('NOTES')).setValue(site);
    logMove_(ss, c, { loc: 'SITE', sn: norm_(sn), model: sh.getRange(r, col('RADIO')).getValue(), asset: '', by: byLine_(user), photo: '', notes: 'Site changed from ' + (old || 'none') + ' to ' + site + ' by a manager' });
    addSite_(ss, site, market, user);
    return JSON.stringify({ ok: true });
  } finally { lock.releaseLock(); }
}
/** Change the site ID and/or INC # on red tag rows. kind 'tag' (asseted, rows + serials) or 'cons' (consumable rows + item).
    The Bad Radios tab follows by formula; a pulled radio's "Pulled from <site>" note follows too. */
function editRedTag(token, market, kind, items, site, ticket) {
  var ss = book_(), user = who_(ss, token), c = market_(market);
  requireManager_(user);
  site = String(site || '').trim().toUpperCase(); ticket = String(ticket || '').trim().toUpperCase();
  if (!site && !ticket) throw new Error('MISSING:site');
  if (site && !/^[A-Z0-9]{5,12}$/.test(site)) throw new Error('MISSING:site');
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = ss.getSheetByName(kind === 'cons' ? c.cons : c.tags); if (!sh) throw new Error('NO_TAB');
    var h = headers_(sh), si = findCol_(h, ['SITE ID']), ii = findCol_(h, ['INC #', 'INC # / TT NUMBER']),
      ki = kind === 'cons' ? findCol_(h, ['CONSUMABLE']) : findCol_(h, ['SERIAL NUMBER OR ASSET IF NO SN', 'SERIAL NUMBER']), last = sh.getLastRow(), moved = [];
    [].concat(items || []).forEach(function (it) {
      var r = Number(it.row); if (!(r >= 2 && r <= last) || norm_(sh.getRange(r, ki + 1).getValue()) !== norm_(it.key)) throw new Error('NOT_FOUND');
      var old = String(sh.getRange(r, si + 1).getValue()).trim();
      if (site) sh.getRange(r, si + 1).setValue(site);
      if (ticket) sh.getRange(r, ii + 1).setValue(ticket);
      if (kind !== 'cons' && site && old && old !== site) moved.push([norm_(it.key), old]);
    });
    if (moved.length) {   // the pulled radio's inventory note
      var inv = invSheet_(ss, c), col = function (n) { return invCol_(inv, n); }, n = inv.getLastRow() - 1;
      if (n > 0) {
        var sns = inv.getRange(2, col('SERIAL NUMBER'), n, 1).getValues(), notes = inv.getRange(2, col('NOTES'), n, 1).getValues();
        moved.forEach(function (m) { for (var i = 0; i < n; i++) if (norm_(sns[i][0]) === m[0] && String(notes[i][0]).trim() === 'Pulled from ' + m[1]) inv.getRange(i + 2, col('NOTES')).setValue('Pulled from ' + site); });
      }
    }
    if (site) addSite_(ss, site, market, user);
    return JSON.stringify({ ok: true });
  } finally { lock.releaseLock(); }
}
/** Managers: delete a consumable red tag entry (its rows). Stock isn't changed. */
function deleteConsumable(token, market, rows, item) {
  var ss = book_(), user = who_(ss, token), c = market_(market);
  requireManager_(user);
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = ss.getSheetByName(c.cons);
    if (!sh) throw new Error('NO_TAB:' + c.cons);
    var h = headers_(sh), ic = findCol_(h, ['CONSUMABLE']), last = sh.getLastRow();
    rows = [].concat(rows).map(Number).sort(function (a, b) { return b - a; });
    if (!rows.length) throw new Error('NOT_FOUND');
    var vals = rows.map(function (r) {
      if (!(r >= 2 && r <= last)) throw new Error('NOT_FOUND');
      var v = sh.getRange(r, 1, 1, h.length).getValues()[0];
      if (ic >= 0 && norm_(v[ic]) !== norm_(item)) throw new Error('NOT_FOUND');
      return v;
    });
    keepDeleted_(ss, user, c.cons, h, vals);
    rows.forEach(function (r) { sh.deleteRow(r); });
    return JSON.stringify({ ok: true });
  } finally {
    lock.releaseLock();
  }
}
function badRow_(ss, c, tagRow, badSn) {
  var sh = ss.getSheetByName(c.bad);
  if (!sh) throw new Error('NO_TAB:' + c.bad);
  var h = headers_(sh);
  var snCol = findCol_(h, ['SERIAL NUMBER']) + 1, boxCol = findCol_(h, ['CHAT ORDER SUBMITTED?']) + 1;
  if (snCol < 1 || boxCol < 1) throw new Error('NO_COLUMN');
  var want = norm_(badSn), r;
  if (tagRow > 1 && norm_(sh.getRange(tagRow, snCol).getValue()) === want) r = tagRow;
  else r = findSerialRow_(sh, badSn, snCol - 1);
  if (r < 2) throw new Error('NOT_FOUND');
  return { sh: sh, r: r, boxCol: boxCol };
}

/* ---------- inventory ---------- */
/**
 * Asset Transfer: puts a scanned radio in the shop, the signed-in person's truck, or ships it to Tellworks.
 * A serial already in inventory is moved, never added twice.
 */
function transferRadio(token, market, d) {
  var ss = book_(), user = actAs_(ss, who_(ss, token), d && d.as), c = market_(market);
  if (d && d.photo && d.photo.data) d.photoUrl = savePhoto_(d.photo, norm_(d.sn) + ' transfer ' + stamp_(ss));
  if (d && d.boxPhoto && d.boxPhoto.data) d.boxPhotoUrl = savePhoto_(d.boxPhoto, norm_(d.sn) + ' box asset sticker ' + stamp_(ss));
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    return JSON.stringify(transfer_(ss, user, c, d));
  } finally {
    lock.releaseLock();
  }
}
function transfer_(ss, user, c, d) {
  var sn = norm_(d.sn), asset = norm_(d.asset);
  if (!/^[A-Z0-9]{6,20}$/.test(sn)) throw new Error('BAD_SERIAL');
  var dest = d.dest === 'TRUCK' ? truckOf_(user) : d.dest === 'TELLWORKS' ? 'TELLWORKS' : d.dest === 'LEAD' ? leadTruck_(ss, user, c, d.leadTruck) : c.store;
  if (!dest) throw new Error('NO_TRUCK');
  var hit = findAnywhere_(ss, sn);
  if (hit && hit.c !== c) throw new Error('IN_OTHER_MARKET:' + hit.m);
  var sh = invSheet_(ss, c), col = function (n) { return invCol_(sh, n); };
  if (asset && asset !== 'NA') checkAsset_(ss, asset, sn);
  var r = hit ? hit.r : -1, from = '', action;
  if (r > 1) {
    from = String(sh.getRange(r, col('LOCATION')).getValue());
    if (from.toUpperCase() === dest) {   // scanned where the sheet says it is: an inventory check, not a move
      ensureCol_(sh, 'LAST CHECKED');
      sh.getRange(r, col('LAST CHECKED')).setValue(new Date());
      if (d.photoUrl) sh.getRange(r, col('TRANSFER PHOTO')).setValue(d.photoUrl);
      logMove_(ss, c, { loc: dest, sn: sn, model: sh.getRange(r, col('RADIO')).getValue(), asset: String(sh.getRange(r, col('ASSET NUMBER')).getValue()).replace(/^NA$/, ''),
        by: byLine_(user), photo: d.photoUrl || '', notes: 'Checked in place (inventory check)' });
      return { ok: true, action: 'checked', from: dest, to: dest, row: r };
    }
    sh.getRange(r, col('LOCATION')).setValue(dest);
    if (from.toUpperCase() === 'SITE') sh.getRange(r, col('NOTES')).setValue('');
    action = 'moved';
  } else {
    if (!asset && !d.noAsset) throw new Error('NEED_ASSET');
    // Every model has a T-Mobile asset sticker except AEHC (virtual asset #). Sticker missing on the radio: a photo of the one on its box.
    if (!asset && norm_(d.model) !== 'AEHC' && !d.boxPhotoUrl) throw new Error('NEED_BOX_PHOTO');
    r = nextInvRow_(sh);
    sh.getRange(r, col('STATUS')).setValue('GOOD');
    sh.getRange(r, col('SERIAL NUMBER')).setValue(sn);
    sh.getRange(r, col('LOCATION')).setValue(dest);
    sh.getRange(r, col('DATE OF SCAN')).setValue(new Date());
    if (d.scan) sh.getRange(r, col('SCANNED SN')).setValue(String(d.scan));
    if (!asset && d.noAsset && !d.boxPhotoUrl) asset = 'NA';
    if (d.boxPhotoUrl) { ensureCol_(sh, 'ASSET BOX PHOTO'); sh.getRange(r, col('ASSET BOX PHOTO')).setValue(d.boxPhotoUrl); }
    action = 'added';
  }
  if (d.model && !String(sh.getRange(r, col('RADIO')).getValue()).trim()) sh.getRange(r, col('RADIO')).setValue(d.model);
  if (asset) sh.getRange(r, col('ASSET NUMBER')).setValue(asset);
  if (dest === 'TELLWORKS') {
    sh.getRange(r, col('RMA #')).setValue(String(d.rma || '').trim().toUpperCase());
    sh.getRange(r, col('SHIPPED')).setValue(new Date());
  }
  if (d.photoUrl) sh.getRange(r, col('TRANSFER PHOTO')).setValue(d.photoUrl);
  markTyped_(sh, r, d.typed);
  stampRow_(sh, r, user);
  ensureCol_(sh, 'LAST CHECKED'); sh.getRange(r, col('LAST CHECKED')).setValue(new Date());
  var how = action === 'added' ? 'Added' : 'Moved from ' + from;
  if (dest === 'TELLWORKS') how += ', shipped to Tellworks' + (d.rma ? ' (RMA ' + String(d.rma).trim().toUpperCase() + ')' : '');
  logMove_(ss, c, { loc: dest, sn: sn, model: d.model || sh.getRange(r, col('RADIO')).getValue(), asset: asset === 'NA' ? '' : asset, by: byLine_(user),
    photo: d.photoUrl || '', notes: how + ' (Asset Transfer)' + typedNote_(d.typed) + (d.photoDropped ? ' · photo dropped (phone storage full)' : '') });
  return { ok: true, action: action, from: from, to: dest, row: r };
}

/** Install: moves a spare to a site. A radio that isn't in inventory yet is added as installed. */
function installRadio(token, market, d) {
  var ss = book_(), user = actAs_(ss, who_(ss, token), d && d.as), c = market_(market);
  var sn = norm_(d.sn), site = String(d.site || '').trim().toUpperCase(), asset = norm_(d.asset);
  if (!/^[A-Z0-9]{6,20}$/.test(sn)) throw new Error('BAD_SERIAL');
  if (!site) throw new Error('MISSING:site');
  if (!(d.photo && d.photo.data) && !d.photoDropped) throw new Error('MISSING:photo');
  var photo = d.photo && d.photo.data ? savePhoto_(d.photo, site + ' ' + sn + ' installed') : '';
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var hit = findAnywhere_(ss, sn);
    if (hit && hit.c !== c) throw new Error('IN_OTHER_MARKET:' + hit.m);
    var sh = invSheet_(ss, c), col = function (n) { return invCol_(sh, n); }, r, loc;
    if (asset && asset !== 'NA') checkAsset_(ss, asset, sn);
    if (hit) {
      r = hit.r;
      loc = String(sh.getRange(r, col('LOCATION')).getValue()).toUpperCase();
      // installed with no site written down: let the install fill in the site
      if (loc === 'SITE' && String(sh.getRange(r, col('NOTES')).getValue()).trim()) throw new Error('ALREADY_INSTALLED:' + sh.getRange(r, col('NOTES')).getValue());
      if (String(sh.getRange(r, col('STATUS')).getValue() || 'GOOD').toUpperCase() !== 'GOOD') throw new Error('NOT_GOOD');
    } else {
      if (!d.model) throw new Error('NOT_IN_INVENTORY');
      r = nextInvRow_(sh); loc = 'NEW';
      sh.getRange(r, col('STATUS')).setValue('GOOD');
      sh.getRange(r, col('SERIAL NUMBER')).setValue(sn);
      sh.getRange(r, col('RADIO')).setValue(d.model);
      sh.getRange(r, col('DATE OF SCAN')).setValue(new Date());
      if (d.scan) sh.getRange(r, col('SCANNED SN')).setValue(String(d.scan));
    }
    if (asset) sh.getRange(r, col('ASSET NUMBER')).setValue(asset);
    sh.getRange(r, col('LOCATION')).setValue('SITE');
    sh.getRange(r, col('NOTES')).setValue(site);
    sh.getRange(r, col('INSTALL PHOTO')).setValue(photo);
    markTyped_(sh, r, d.typed);
    stampRow_(sh, r, user);
    addSite_(ss, site, market, user);
    logMove_(ss, c, { loc: 'SITE', sn: sn, site: site, photo: photo, model: sh.getRange(r, col('RADIO')).getValue(), asset: asset === 'NA' ? '' : asset, by: byLine_(user),
      notes: (loc === 'NEW' ? 'Added at install (wasn\'t in inventory)' : 'Installed from ' + loc) + ' (Install)' + typedNote_(d.typed) });
    return JSON.stringify({ ok: true, row: r, from: loc });
  } finally {
    lock.releaseLock();
  }
}

/** Anyone: flag a radio as bad (a spare that turns out dead). */
function markBad(token, market, sn, reason, asEmail) {
  var ss = book_(), me = who_(ss, token); requireManager_(me);
  var user = actAs_(ss, me, asEmail), c = market_(market);
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = ss.getSheetByName(c.inv);
    if (!sh) throw new Error('NOT_IN_INVENTORY');
    var col = function (n) { return invCol_(sh, n); }, r = findSerialRow_(sh, sn, col('SERIAL NUMBER') - 1);
    if (r < 2) throw new Error('NOT_IN_INVENTORY');
    sh.getRange(r, col('STATUS')).setValue('BAD OUT THE BOX');
    stampRow_(sh, r, user);
    logMove_(ss, c, { loc: String(sh.getRange(r, col('LOCATION')).getValue()), sn: norm_(sn), model: sh.getRange(r, col('RADIO')).getValue(), by: byLine_(user),
      notes: 'Marked bad' + (reason ? ': ' + String(reason).slice(0, 200) : '') });
    return JSON.stringify({ ok: true, row: r });
  } finally {
    lock.releaseLock();
  }
}

/** Managers: move any radio to any location, or change its status. */
function moveRadio(token, market, invRow, sn, loc, site, status) {
  var ss = book_(), user = who_(ss, token), c = market_(market);
  requireManager_(user);
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = ss.getSheetByName(c.inv);
    if (!sh) throw new Error('NO_TAB:' + c.inv);
    var col = function (n) { return invCol_(sh, n); }, snc = col('SERIAL NUMBER');
    var r = (invRow > 1 && norm_(sh.getRange(invRow, snc).getValue()) === norm_(sn)) ? invRow : findSerialRow_(sh, sn, snc - 1);
    if (r < 2) throw new Error('NOT_FOUND');
    if (loc) {
      sh.getRange(r, col('LOCATION')).setValue(loc);
      sh.getRange(r, col('NOTES')).setValue(loc === 'SITE' ? (site || '') : '');
    }
    if (status) sh.getRange(r, col('STATUS')).setValue(status);
    stampRow_(sh, r, user);
    if (loc) logMove_(ss, c, { loc: loc, sn: sn, site: loc === 'SITE' ? site : '', model: sh.getRange(r, col('RADIO')).getValue(), by: byLine_(user), notes: 'Moved by a manager' });
    return JSON.stringify({ ok: true, row: r });
  } finally {
    lock.releaseLock();
  }
}

/** Managers: move a radio's row from one market's inventory to the other's warehouse. */
function moveMarket(token, from, sn) {
  var ss = book_(), user = who_(ss, token), c = market_(from), to = from === 'AU' ? 'HN' : 'AU', tc = MARKETS[to];
  requireManager_(user);
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = ss.getSheetByName(c.inv);
    if (!sh) throw new Error('NOT_FOUND');
    var r = findSerialRow_(sh, sn, invCol_(sh, 'SERIAL NUMBER') - 1);
    if (r < 2) throw new Error('NOT_FOUND');
    var h = headers_(sh), vals = sh.getRange(r, 1, 1, h.length).getValues()[0];
    var th = invSheet_(ss, tc);
    h.forEach(function (name) { if (name) invCol_(th, name); });
    var tr = nextInvRow_(th), t2 = headers_(th), out = blankRow_(t2.length);
    h.forEach(function (name, i) { var j = t2.indexOf(name); if (name && j >= 0) out[j] = vals[i]; });
    out[t2.indexOf('LOCATION')] = tc.store;
    out[t2.indexOf('NOTES')] = '';
    th.getRange(tr, 1, 1, out.length).setValues([out]);
    stampRow_(th, tr, user);
    sh.deleteRow(r);
    var model = vals[h.indexOf('RADIO')];
    logMove_(ss, c, { loc: tc.store, sn: norm_(sn), model: model, by: byLine_(user), notes: 'Moved to ' + to + ' inventory by a manager' });
    logMove_(ss, tc, { loc: tc.store, sn: norm_(sn), model: model, by: byLine_(user), notes: 'Moved from ' + from + ' inventory by a manager' });
    return JSON.stringify({ ok: true, to: to, row: tr });
  } finally {
    lock.releaseLock();
  }
}

/** A site typed in the app that isn't on the Sites tab gets added, flagged for a manager to check. */
function addSite_(ss, site, market, user) {
  var sh = ss.getSheetByName(SITES_TAB);
  site = norm_(site);
  if (!sh || !site) return;
  var h = headers_(sh), ic = h.indexOf('SITE ID');
  if (ic < 0) return;
  if (sh.getLastRow() >= 2) {
    var ids = sh.getRange(2, ic + 1, sh.getLastRow() - 1, 1).getValues();
    for (var i = 0; i < ids.length; i++) if (norm_(ids[i][0]) === site) return;
  }
  var row = blankRow_(h.length), put = function (n, v) { var j = h.indexOf(n); if (j >= 0) row[j] = v; };
  put('SITE ID', site); put('MARKET', market); put('AREA', SITE_AREAS[site.slice(0, 2)] || (market === 'HN' ? 'Houston' : ''));
  put('NOTES', 'Added from the app by ' + user.email + ' · ' + stamp_(ss) + '. Check it.');
  sh.getRange(nextRow_(sh, ic + 1), 1, 1, row.length).setValues([row]);
}

/** Where a serial is listed, in either market. */
function findAnywhere_(ss, sn) {
  var keys = Object.keys(MARKETS);
  for (var i = 0; i < keys.length; i++) {
    var c = MARKETS[keys[i]], sh = ss.getSheetByName(c.inv);
    if (!sh) continue;
    var r = findSerialRow_(sh, sn, invCol_(sh, 'SERIAL NUMBER') - 1);
    if (r > 1) return { m: keys[i], c: c, sh: sh, r: r };
  }
  return null;
}
/** An asset tag can only belong to one serial. */
function checkAsset_(ss, asset, sn) {
  Object.keys(MARKETS).forEach(function (m) {
    var sh = ss.getSheetByName(MARKETS[m].inv);
    if (!sh || sh.getLastRow() < 2) return;
    var h = headers_(sh), a = h.indexOf('ASSET NUMBER'), s = h.indexOf('SERIAL NUMBER');
    if (a < 0 || s < 0) return;
    var vals = sh.getRange(2, 1, sh.getLastRow() - 1, h.length).getValues();
    for (var i = 0; i < vals.length; i++) {
      if (norm_(vals[i][a]) === asset && norm_(vals[i][s]) !== norm_(sn)) throw new Error('ASSET_USED:' + norm_(vals[i][s]));
    }
  });
}
function markTyped_(sh, r, typed) {
  if (typed && typed.length) sh.getRange(r, invCol_(sh, 'TYPED BY HAND')).setValue(typed.join(', '));
}
function typedNote_(typed) { return typed && typed.length ? ' · typed by hand: ' + typed.join(', ') : ''; }

/* ---------- helpers ---------- */
/** The spreadsheet the app works on: DATA_SHEET_ID if set (an ID or a full link), else the attached sheet. */
function book_() {
  var id = String(prop_('DATA_SHEET_ID') || '').trim();
  var m = id.match(/\/d\/([a-zA-Z0-9_-]+)/); if (m) id = m[1];
  return id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActive();
}
function prop_(k) { return PropertiesService.getScriptProperties().getProperty(k); }
function market_(m) { var c = MARKETS[m]; if (!c) throw new Error('BAD_MARKET'); return c; }
function norm_(v) { return String(v == null ? '' : v).toUpperCase().replace(/\s+/g, '').replace(/^\(S\)/, ''); }
function truckOf_(user) { return user.truck || ''; }
/** Managers moving a radio straight to a lead's truck: it must be a truck on the Team tab for this market. */
function leadTruck_(ss, user, c, truck) {
  requireManager_(user);
  truck = String(truck || '').trim().toUpperCase();
  var mk = Object.keys(MARKETS).filter(function (k) { return MARKETS[k] === c; })[0];
  var ok = readTeam_(ss).some(function (p) { return p.truck && p.truck === truck && (p.market === mk || p.market === 'BOTH'); });
  if (!ok) throw new Error('NO_TRUCK');
  return truck;
}
function stamp_(ss) { return Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), 'yyyy-MM-dd HH:mm'); }
function blankRow_(n) { var r = []; for (var i = 0; i < n; i++) r.push(''); return r; }
function headers_(sh) {
  return sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), 1)).getValues()[0].map(function (x) { return String(x).trim().toUpperCase(); });
}
function findCol_(h, names) {
  for (var n = 0; n < names.length; n++) { var i = h.indexOf(names[n]); if (i >= 0) return i; }
  return -1;
}
/** 1-based column for a header, adding the header at the end when the tab doesn't have it yet. */
function ensureCol_(sh, name) {
  var h = headers_(sh), i = h.indexOf(name.toUpperCase());
  if (i >= 0) return i + 1;
  var c = h.length + (h.length === 1 && !h[0] ? 0 : 1);
  sh.getRange(1, c).setValue(name).setFontWeight('bold');
  return c;
}
function invCol_(sh, name) {
  var h = headers_(sh), i = h.indexOf(name);
  if (i >= 0) return i + 1;
  var std = INV_HEADERS.indexOf(name);
  if (std >= 0 && std < 10 && !h[std]) { sh.getRange(1, std + 1).setValue(name).setFontWeight('bold'); return std + 1; }
  return ensureCol_(sh, name);
}
function invSheet_(ss, c) {
  var sh = ss.getSheetByName(c.inv);
  if (!sh) { sh = ss.insertSheet(c.inv); sh.getRange(1, 1, 1, INV_HEADERS.length).setValues([INV_HEADERS]).setFontWeight('bold'); sh.setFrozenRows(1); }
  return sh;
}
function stampRow_(sh, r, user) {
  sh.getRange(r, invCol_(sh, 'LAST MOVED BY')).setValue(user.email);
  sh.getRange(r, invCol_(sh, 'LAST MOVED')).setValue(new Date());
}
function findSerialRow_(sh, sn, colIndex) {
  var last = sh.getLastRow();
  if (last < 2) return -1;
  var col = sh.getRange(2, colIndex + 1, last - 1, 1).getValues(), want = norm_(sn);
  for (var i = 0; i < col.length; i++) if (norm_(col[i][0]) === want) return i + 2;
  return -1;
}
/** First row after the last one with a radio, serial or scan in it. */
function nextInvRow_(sh) {
  var last = Math.max(sh.getLastRow(), 1), h = headers_(sh);
  var cols = ['RADIO', 'SERIAL NUMBER', 'SCANNED SN'].map(function (n) { return h.indexOf(n); }).filter(function (i) { return i >= 0; });
  var vals = sh.getRange(1, 1, last, Math.max(h.length, 1)).getValues(), r = 1;
  for (var i = vals.length - 1; i >= 1; i--) { if (cols.some(function (c) { return String(vals[i][c]).trim(); })) { r = i + 1; break; } }
  return r + 1;
}
/** First empty row after the last row with a value in keyCol (1-based). */
function nextRow_(sh, keyCol) {
  var last = Math.max(sh.getLastRow(), 1);
  var key = sh.getRange(1, keyCol, last, 1).getValues(), r = 1;
  for (var i = key.length - 1; i >= 0; i--) { if (String(key[i][0]).trim()) { r = i + 1; break; } }
  r += 1;
  var width = Math.max(sh.getLastColumn(), 1);
  while (r <= last && sh.getRange(r, 1, 1, width).getValues()[0].some(function (v) { return String(v).trim() !== ''; })) r++;
  return r;
}
function logMove_(ss, c, m) {
  var sh = ss.getSheetByName(c.moves);
  if (!sh) { sh = ss.insertSheet(c.moves); sh.getRange(1, 1, 1, MOVE_HEADERS.length).setValues([MOVE_HEADERS]).setFontWeight('bold'); }
  ensureCol_(sh, 'MOVED BY');
  var h = headers_(sh), row = blankRow_(h.length);
  var put = function (names, v) { var i = findCol_(h, names); if (i >= 0) row[i] = v; };
  put(['TIMESTAMP'], new Date());
  put(['TRANSFER LOCATION'], m.loc || '');
  put(['SERIAL NUMBER'], m.sn || '');
  put(['SERIAL NUMBER PICTURE'], m.photo || '');
  put(['ASSET NUMBER'], m.asset || '');
  put(['NOTES'], m.notes || '');
  put(['SITE ID IF INSTALLED'], m.site || '');
  put(['RADIO'], m.model || '');
  put(['MOVED BY'], m.by || '');
  putGps_(sh, h, row);
  sh.getRange(nextRow_(sh, 1), 1, 1, row.length).setValues([row]);
}
function savePhoto_(p, name) {
  if (!p || !p.data) return '';
  var it = DriveApp.getFoldersByName(PHOTO_FOLDER);
  var folder = it.hasNext() ? it.next() : DriveApp.createFolder(PHOTO_FOLDER);
  var blob = Utilities.newBlob(Utilities.base64Decode(p.data), p.mime || 'image/jpeg', name.replace(/[^\w .-]/g, '') + '.jpg');
  return 'https://drive.google.com/open?id=' + folder.createFile(blob).getId();
}

/* ---------- set up tabs (run setupTabs once; safe to run again) ---------- */
var NOTES_HEADER = 'ALARM NOTES ( WATER INTRUSION, TX OOO, NO CONNECTION, VSWR, ETC.)';
var TAB_LAYOUT = {
  'AU Virtual Red Tag': ['Timestamp', 'RADIO', 'SITE ID', 'INC #', 'SERIAL NUMBER OR ASSET IF NO SN', 'FAILURE REASON', 'ASSET NUMBER', 'STATUS', 'ASSET NUMBER PICTURE', 'SERIAL NUMBER PICTURE OR ASSET IF NO SN', 'Email Address', 'New Radio SN Installed', 'New Radio SN Installed Picture', NOTES_HEADER],
  'HN Virtual Red Tag': ['Timestamp', 'SITE ID', 'INC #', 'STATUS', 'RADIO', 'SERIAL NUMBER', 'SERIAL NUMBER PICTURE', 'ASSET NUMBER', 'ASSET NUMBER PICTURE', 'FAILURE REASON', 'New Radio SN Installed', 'New Radio SN Installed Picture', NOTES_HEADER, 'Email Address'],
  // Bad Radios tabs mirror the red tag tab row for row; the order box is the only thing typed here
  'AU Bad Radios - VRT': { headers: ['RADIO', 'SITE ID', 'INC # / TT NUMBER', 'SERIAL NUMBER', 'FAILURE REASON', 'ASSET NUMBER', 'CHAT ORDER SUBMITTED?'], from: 'AU Virtual Red Tag', cols: ['B', 'C', 'D', 'E', 'F', 'G'] },
  'HN Bad Radios - VRT': { headers: ['RADIO', 'SITE ID', 'INC # / TT NUMBER', 'SERIAL NUMBER', 'ASSET NUMBER', 'FAILURE REASON', 'CHAT ORDER SUBMITTED?'], from: 'HN Virtual Red Tag', cols: ['E', 'B', 'C', 'F', 'H', 'J'] },
  'AU Inventory Tracker': MOVE_HEADERS,
  'HN Inventory Tracker': MOVE_HEADERS
};
var LOOKUP_ROWS = [[474331, 'AHLOA'], [475125, 'AHFIG'], [475910, 'AHLOB'], [475656, 'AHFII'], [475124, 'AEHC'], [474486, 'AAFIA'], [472679, 'FXFC'], [476268, 'AVHA'],
  [472569, 'FXFB'], [472704, 'FRIG'], [473096, 'ABIA'], [473095, 'ASIA'], [474216, 'AHFIB'], [474021, 'ASIK'], [475266, 'ABIO'], [474902, 'AOSD']];
var RADIO_MODELS = ['AEHC', 'AAFIA', 'AHLOA', 'AHFIG', 'AHLOB', 'AHFII', 'FXFC', 'FXFB', 'AVHA', 'FFVV', 'HBXX', 'FRIG', 'ABIA', 'ASIA', 'AHFIB', 'ASIK', 'ABIO', 'AOSD'];
/** Resting stock: how many good spares of each we normally keep. FFVV = FFVV-65C-R2N23 antenna, HBXX = HBXX-3319DS-A2M antenna. */
var RESTING_STOCK = { AAFIA: 2, AEHC: 5, AHFIG: 8, AHFII: 3, AHLOA: 11, AHLOB: 1, FXFC: 2, FXFB: 0, AVHA: 0, FFVV: 3, HBXX: 1 };
var MODEL_NAMES = { FFVV: 'FFVV-65C-R2N23 antenna', HBXX: 'HBXX-3319DS-A2M antenna' };
var LOCATIONS = {
  AU: ['AU WAREHOUSE', 'RICK TRUCK', 'EFRAIN TRUCK', 'FRANKY TRUCK', 'PAKO TRUCK', 'EDGAR TRUCK', 'MIKE TRUCK', 'MAYRON TRUCK', 'JR TRUCK', 'SITE', 'TELLWORKS', 'UNKNOWN'],
  HN: ['HN WAREHOUSE', 'SITE', 'TELLWORKS', 'UNKNOWN']
};

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Serracom Inventory Tracker').addItem('Set up tabs', 'setupTabs').addItem('Load resting stock', 'setRestingStock').addToUi();
}
/** Run once to put the resting stock numbers (and the FFVV / HBXX antennas) on the Settings tab and in the model dropdowns. */
function setRestingStock() {
  var ss = book_();
  if (!ss.getSheetByName(SETTINGS_TAB)) newTab_(ss, SETTINGS_TAB, ['MODEL', 'AU RESTING STOCK', 'HN RESTING STOCK']);
  applyResting_(ss);
  ['AU', 'HN'].forEach(function (m) { var sh = ss.getSheetByName(MARKETS[m].inv); if (sh) sh.getRange('B2:B1000').setDataValidation(list_(RADIO_MODELS)); });
  var msg = 'Resting stock loaded on the Settings tab. FFVV and HBXX antennas added to the model lists.';
  try { SpreadsheetApp.getUi().alert('Done', msg, SpreadsheetApp.getUi().ButtonSet.OK); } catch (e) { Logger.log(msg); }
  return msg;
}
function applyResting_(ss) {
  var st = ss.getSheetByName(SETTINGS_TAB);
  st.getRange(1, 1, 1, 3).setValues([['MODEL', 'AU RESTING STOCK', 'HN RESTING STOCK']]).setFontWeight('bold');
  var total = 0; Object.keys(RESTING_STOCK).forEach(function (k) { total += RESTING_STOCK[k]; });
  var want = [['ALL MODELS (TOTAL)', total, total]].concat(RADIO_MODELS.map(function (m) { var n = RESTING_STOCK[m] || 0; return [m, n, n]; }));
  var last = st.getLastRow(), have = last > 1 ? st.getRange(2, 1, last - 1, 1).getValues().map(function (r) { return String(r[0]).trim().toUpperCase(); }) : [];
  want.forEach(function (row) {
    var i = have.indexOf(row[0]);
    if (i >= 0) st.getRange(i + 2, 1, 1, 3).setValues([row]);
    else { st.getRange(st.getLastRow() + 1, 1, 1, 3).setValues([row]); have.push(row[0]); }
  });
  st.getRange('E1').setValue('Resting stock: how many good spares we normally keep. Overview shows on hand / resting stock and flags anything below it. FFVV = FFVV-65C-R2N23, HBXX = HBXX-3319DS-A2M. Change any number here.').setFontStyle('italic');
}

/**
 * Adds models and product codes the sheet doesn't have yet (Settings, Lookup, model dropdowns).
 * Runs once by itself after a release that changes MODELS_REV. Never changes numbers already on the Settings tab.
 */
var MODELS_REV = '6';
/** Consumables: parts ordered on CHAT with no serial (jumpers, fiber, SFPs). Editable on the Consumables List tab. */
var CONS_LIST_TAB = 'Consumables List';
var CONS_LIST_HEADERS = ['NAME', 'CATEGORY', 'PART NAME', 'PRODUCT CODE', 'TECHNOLOGIES', 'AU RESTING STOCK', 'HN RESTING STOCK'];
var STOCK_HEADERS = ['TIMESTAMP', 'CONSUMABLE', 'QTY', 'FROM', 'TO', 'ACTION', 'SITE ID', 'NOTES', 'BY', 'ENTRY ID'];
var CONS_HEADERS = ['TIMESTAMP', 'SITE ID', 'INC #', 'CATEGORY', 'CONSUMABLE', 'PART NAME', 'QTY', 'FAILURE REASON', 'SECTOR', 'ALARM NOTES', 'EMAIL ADDRESS', 'PHOTO', 'ORDER SUBMITTED', 'ORDER MARKED BY', 'ORDERED ON', 'ENTRY ID'];
var CONS_LIST_REV = '2';   // bump to rewrite the Consumables List tab (resting stock numbers are kept)
var CONS_LIST = [
  ['1310 SFP', 'SFPs', '33592 SM 1.4km SFP 1310nm CPRI 9.8G', 'L700, L1900'],
  ['AOSD', 'SFPs', '34190 AOSD SFP28 10KM SM I-TEMP RS for AEHC', 'L2500, N2500'],
  ["8' 4.3-10 to 4.3-10 RF JUMPER", 'RF Jumpers', '34431 BOOTED JMPR 8ft 4.3-10-4.3-10 REP 33287', ''],
  ["8' DM to 4.3-10 RF JUMPER", 'RF Jumpers', "33292 JUMPER 8' FOAM 4.3-10 TO DM", ''],
  ["15' AHLOA HYBRID 2.0", 'Fiber Jumpers', "33952 15' HCS 2.0 TOP JMP 6AWG AIRSC REP 33758", 'L700, N600'],
  ["30' AHLOA HYBRID 2.0", 'Fiber Jumpers', "33760 30' HCS 2.0 TOP JMPR 6AWG 2 FP AIRSCALE", 'L700, N600'],
  ["15' AHFIG HYBRID 2.0", 'Fiber Jumpers', "34088 15' HCS 2.0 TOP JMPR 6AWG 2P AHFIG", 'L1900, L2100'],
  ["30' AHFIG HYBRID 2.0", 'Fiber Jumpers', "34089 30' HCS 2.0 TOP JMPR 6AWG 2P AHFIG", 'L1900, L2100'],
  ["15' AEHC HYBRID 2.0", 'Fiber Jumpers', "34174 15' HCS 2.0 TOP JMPR 6AWG 4 FP AEHC", 'L2500, N2500'],
  ["30' AEHC HYBRID 2.0", 'Fiber Jumpers', "34175 30' HCS 2.0 TOP JMPR 6AWG 4 FP AEHC", 'L2500, N2500'],
  ["15' AHFII/AHLOB HYBRID 2.0", 'Fiber Jumpers', "34579 15' HCS 2.0 TOP JMPR 3FP AHFII AHLOB", 'L1900, L2100'],
  ["30' AHFII/AHLOB HYBRID 2.0", 'Fiber Jumpers', "34580 30' HCS 2.0 TOP JMPR 3FP AHFII AHLOB", 'L1900, L2100'],
  ["15' AVHA HYBRID 2.0", 'Fiber Jumpers', "39750 15' HCS 2.0 JMPR 6AWG 4FP AVHA AOPC-APPG", 'L2500, N2500'],
  ["30' AVHA HYBRID 2.0", 'Fiber Jumpers', "39751 30' HCS 2.0 JMPR 6AWG 4FP AVHA AOPC-APPG", 'L2500, N2500'],
  ["35' 6P BOTTOM FIBER", 'Fiber Jumpers', "33600 35' BOTTOM JMPR W/ 6 FIBER PR AIRSCALE", ''],
  ["15' SQUID FIBER AHLOA/AHFIG", 'Fiber Jumpers', '34592 5M Fiber AHLOA/AHFIG To 6/24 ODC-R2TC', ''],
  ["15' SQUID FIBER AHLOB/AHFII", 'Fiber Jumpers', '34595 5M Fiber AHLOB/AHFII to 6/24 ODC-AOPC', ''],
  ["15' SQUID FIBER AEHC", 'Fiber Jumpers', '34598 5M Fiber AEHC to 6/24 ODC-AOPE', 'L2500, N2500'],
  ['AEHC FAN', 'Fans', '34227 SPARE Replacement Fan for AEHC', 'L2500, N2500'],
  ['AHFIG/AHFII FAN', 'Fans', '34226 SPARE Replacement Fan for AHFIG', 'L1900, L2100'],
  ['QUAD PORT RET MOTOR', 'RETs', '12726 RFS SLIM ACTUATOR AISG 2.0', ''],
  ["9' RET CABLE", 'RETs', '12771 Antenna Control Cable AISG 2.0 3M', ''],
  ["15' RET CABLE", 'RETs', '12767 Antenna Control Cable AISG 2.0 .5M', ''],
  ['QUAD PORT RFS', 'Antennas', '34403 65Deg 71" MB Quad REP 11255', ''],
  ['FFVV', 'Antennas', '39179 65Deg 96in 600/700/800/MB Octo USE 39179', ''],
  ['HBXX', 'Antennas', '', '']];
/** CHAT order form: the T-Mobile part (SAP # + name) and technologies for each model. Editable on the CHAT Parts tab. */
var CHAT_PARTS_TAB = 'CHAT Parts', CHAT_SETTINGS_TAB = 'CHAT Settings';
var CHAT_PARTS = [
  ['AHLOA', '33567 USED AHLOA AirScale Dual RRH 600/700 4T4', 474331, 'L700, N600'],
  ['AHFIG', '34228 USED AHFIG AirScale2 DualRRH 4T4R B25/66', 475125, 'L1900, L2100'],
  ['AHFIB', '33591 Used AHFIB AirScale2 DualRRH 4T4R B25/66', 474216, 'L1900, L2100'],
  ['AAFIA', '34025 USED Airscale 16T16R B25/66 160W AAFIA', 474486, 'L1900, L2100'],
  ['1310 SFP', '33592 SM 1.4km SFP 1310nm CPRI 9.8G', '', 'L700, L1900'],
  ['AHFII', '34612 USED AHFII AirScale2 Dual RRH4T4R B25/66', 475656, 'L1900, L2100'],
  ['AEHC', '34229 USED Airscale MAA B41 AEHC 64T64R 320W', 475124, 'L2500, N2500'],
  ['AOSD', '34190 AOSD SFP28 10KM SM I-TEMP RS for AEHC', 474902, 'L2500, N2500'],
  ['FXFB', '30186 USED GSM/U1900 FXFB RF Single Unit', 472569, 'U1900, L1900'],
  ['FXFC', '30185 USED FXFC Flexi RF Module 1900 Triple 90', 472679, 'U1900, L1900'],
  ['FRIG', '33098 Used FRIG', 472704, 'L2100'],
  ['AHLOB', '34644 USED AHLOB Airscale RRH 4T4R 600-700', 475910, 'L700, N600'],
  ['AVHA', '39671 USED AVHA AIRSCALE MAA B41 64T64R', 476268, 'L2500, N2500']];
function addNewModels_(ss) {
  var props = PropertiesService.getScriptProperties();
  if (props.getProperty('CONS_LIST_REV') !== CONS_LIST_REV && props.getProperty('MODELS_REV') === MODELS_REV) props.deleteProperty('MODELS_REV');
  if (props.getProperty('MODELS_REV') === MODELS_REV) return;
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return;
  try {
    if (props.getProperty('MODELS_REV') === MODELS_REV) return;
    var st = ss.getSheetByName(SETTINGS_TAB);
    if (st) {
      var have = st.getLastRow() > 1 ? st.getRange(2, 1, st.getLastRow() - 1, 1).getValues().map(function (r) { return String(r[0]).trim().toUpperCase(); }) : [];
      RADIO_MODELS.forEach(function (m) { if (have.indexOf(m) < 0) { st.appendRow([m, RESTING_STOCK[m] || 0, RESTING_STOCK[m] || 0]); have.push(m); } });
    }
    var lk = ss.getSheetByName('Lookup');
    if (lk) {
      var codes = lk.getLastRow() > 1 ? lk.getRange(2, 1, lk.getLastRow() - 1, 1).getValues().map(function (r) { return String(r[0]).trim().replace(/\.0+$/, ''); }) : [];
      LOOKUP_ROWS.forEach(function (row) { if (codes.indexOf(String(row[0])) < 0) { lk.appendRow(row); codes.push(String(row[0])); } });
    }
    ['AU', 'HN'].forEach(function (m) {
      var sh = ss.getSheetByName(MARKETS[m].inv);
      if (!sh) return;
      var cur = listFromValidation_(ss, MARKETS[m].inv, 'B3'), all = cur.slice();
      RADIO_MODELS.forEach(function (x) { if (all.indexOf(x) < 0) all.push(x); });
      if (all.length !== cur.length || !cur.length) sh.getRange('B2:B1000').setDataValidation(list_(all));
    });
    var cp = ss.getSheetByName(CHAT_PARTS_TAB) || ss.insertSheet(CHAT_PARTS_TAB);
    if (cp.getLastRow() < 1) cp.getRange(1, 1, 1, 4).setValues([['MODEL', 'PART NAME', 'PRODUCT CODE', 'TECHNOLOGIES']]).setFontWeight('bold');
    var haveCp = cp.getLastRow() > 1 ? cp.getRange(2, 1, cp.getLastRow() - 1, 1).getValues().map(function (r) { return String(r[0]).trim().toUpperCase(); }) : [];
    CHAT_PARTS.forEach(function (row) { if (haveCp.indexOf(row[0]) < 0) cp.appendRow(row); });
    var cs = ss.getSheetByName(CHAT_SETTINGS_TAB);
    if (!cs) {
      cs = ss.insertSheet(CHAT_SETTINGS_TAB);
      cs.getRange(1, 1, 4, 3).setValues([['FIELD', 'AU', 'HN'], ['GC', 'AUSTIN      SERRACOM', 'HOUSTON      SERRACOM'], ['PICKUP LOCATION', 'AUSTIN', 'HOUSTON'], ['PHONE', '', '']]);
      cs.getRange(1, 1, 1, 3).setFontWeight('bold');
      cs.getRange('A6').setValue('Type the phone number for each market in row 4. It goes on every CHAT order for that market.');
    }
    var cl = ss.getSheetByName(CONS_LIST_TAB) || ss.insertSheet(CONS_LIST_TAB);
    if (props.getProperty('CONS_LIST_REV') !== CONS_LIST_REV) {
      // rewrite the list in the team's order; keep any resting stock already typed in
      var keep = {};
      if (cl.getLastRow() > 1) {
        var oh = headers_(cl), on = findCol_(oh, ['NAME']), oa = findCol_(oh, ['AU RESTING STOCK']), ohn = findCol_(oh, ['HN RESTING STOCK']);
        cl.getRange(2, 1, cl.getLastRow() - 1, oh.length).getValues().forEach(function (r) { keep[String(r[on]).trim().toUpperCase()] = [oa >= 0 ? r[oa] : '', ohn >= 0 ? r[ohn] : '']; });
        cl.getRange(2, 1, cl.getLastRow() - 1, Math.max(oh.length, CONS_LIST_HEADERS.length)).setValue('');
      }
      cl.getRange(1, 1, 1, CONS_LIST_HEADERS.length).setValues([CONS_LIST_HEADERS]).setFontWeight('bold');
      cl.getRange(2, 1, CONS_LIST.length, 7).setValues(CONS_LIST.map(function (x) { var k = keep[x[0].toUpperCase()] || ['', '']; return [x[0], x[1], x[2], '', x[3], k[0], k[1]]; }));
      props.setProperty('CONS_LIST_REV', CONS_LIST_REV);
    }
    if (props.getProperty('AOSD_CONS') !== '1' && cl.getLastRow() > 1) {
      var lh = headers_(cl), ln = findCol_(lh, ['NAME']), names = cl.getRange(2, ln + 1, cl.getLastRow() - 1, 1).getValues().map(function (r) { return String(r[0]).trim().toUpperCase(); });
      if (names.indexOf('AOSD') < 0) {
        var after = names.indexOf('1310 SFP'), at = after >= 0 ? after + 2 : cl.getLastRow();
        cl.insertRowAfter(at);
        var nr = blankRow_(lh.length), set = function (n, v) { var i = findCol_(lh, [n]); if (i >= 0) nr[i] = v; };
        set('NAME', 'AOSD'); set('CATEGORY', 'SFPs'); set('PART NAME', '34190 AOSD SFP28 10KM SM I-TEMP RS for AEHC'); set('PRODUCT CODE', 474902); set('TECHNOLOGIES', 'L2500, N2500');
        cl.getRange(at + 1, 1, 1, nr.length).setValues([nr]);
      }
      props.setProperty('AOSD_CONS', '1');
    }
    consStoreOnly_(ss, props);
    Object.keys(MARKETS).forEach(function (m) {
      var st2 = ss.getSheetByName(MARKETS[m].stock);
      if (!st2) {
        st2 = ss.insertSheet(MARKETS[m].stock);
        st2.getRange(1, 1, 1, STOCK_HEADERS.length).setValues([STOCK_HEADERS]).setFontWeight('bold');
        st2.setFrozenRows(1);
      }
      var cs2 = ss.getSheetByName(MARKETS[m].cons);
      if (cs2) return;
      cs2 = ss.insertSheet(MARKETS[m].cons);
      cs2.getRange(1, 1, 1, CONS_HEADERS.length).setValues([CONS_HEADERS]).setFontWeight('bold');
      cs2.setFrozenRows(1);
    });
    props.setProperty('MODELS_REV', MODELS_REV);
  } finally {
    lock.releaseLock();
  }
}

/** Builds anything missing (tabs, columns, the Team tab, the home-screen icon). Never changes data that's there. */
function setupTabs() {
  var ss = book_(), made = [];
  if (!ss.getSheetByName(TEAM_TAB)) {
    var t = newTab_(ss, TEAM_TAB, TEAM_HEADERS);
    t.getRange('C2:C200').setDataValidation(list_(['Both', 'AU', 'HN']));
    t.getRange('E2:E200').setDataValidation(list_(['Lead', 'Manager']));
    t.getRange('G1').setValue('One row per person. Market: Both, AU or HN (just picks which market the app opens on). Truck example: EFRAIN TRUCK (leave blank if no truck). Role: Lead or Manager.').setFontStyle('italic');
    made.push(TEAM_TAB);
  }
  if (!ss.getSheetByName(SETTINGS_TAB)) {
    newTab_(ss, SETTINGS_TAB, ['MODEL', 'AU RESTING STOCK', 'HN RESTING STOCK']);
    applyResting_(ss);
    made.push(SETTINGS_TAB);
  }
  if (!ss.getSheetByName(SITES_TAB)) {
    var si = newTab_(ss, SITES_TAB, ['SITE ID', 'MARKET', 'AREA', 'NOTES']);
    var seed = [];
    ['AU', 'HN'].forEach(function (m) { SITE_LIST[m].split(',').forEach(function (id) { if (id) seed.push([id, m, SITE_AREAS[id.slice(0, 2)] || (m === 'HN' ? 'Houston' : ''), '']); }); });
    if (seed.length) si.getRange(2, 1, seed.length, 4).setValues(seed);
    si.getRange(2, 2, Math.max(seed.length, 1) + 2000, 1).setDataValidation(list_(['AU', 'HN']));
    si.getRange('F1').setValue('Paste site IDs in column A and AU or HN in column B. Area: AU Austin, CC Corpus, SA San Antonio, TK/WA Waco, DA Dallas, HN Houston. Sites typed in the app are added here with a note.').setFontStyle('italic');
    made.push(SITES_TAB);
  }
  if (!ss.getSheetByName('Lookup')) {
    var lk = newTab_(ss, 'Lookup', ['Product Code', 'Radio Model']);
    lk.getRange(2, 1, LOOKUP_ROWS.length, 2).setValues(LOOKUP_ROWS);
    made.push('Lookup');
  }
  ['AU', 'HN'].forEach(function (m) {
    var name = MARKETS[m].inv, sh = ss.getSheetByName(name);
    if (!sh) {
      sh = newTab_(ss, name, INV_HEADERS);
      sh.getRange('A2:A1000').setDataValidation(list_(['GOOD', 'BAD', 'BAD OUT THE BOX']));
      sh.getRange('B2:B1000').setDataValidation(list_(RADIO_MODELS));
      sh.getRange('D2:D1000').setDataValidation(list_(LOCATIONS[m]));
      made.push(name);
    } else {
      ['LAST MOVED BY', 'LAST MOVED'].forEach(function (n) { if (headers_(sh).indexOf(n) < 0) { ensureCol_(sh, n); made.push(name + ' › ' + n); } });
    }
  });
  Object.keys(TAB_LAYOUT).forEach(function (name) {
    if (ss.getSheetByName(name)) return;
    var t = TAB_LAYOUT[name];
    if (Array.isArray(t)) { newTab_(ss, name, t); made.push(name); return; }
    var sh = newTab_(ss, name, t.headers);
    t.cols.forEach(function (c, i) {
      var src = "'" + t.from + "'!" + c + '2:' + c;
      sh.getRange(2, i + 1).setFormula('=ARRAYFORMULA(IF(' + src + '="","",' + src + '))');
    });
    sh.getRange(2, t.headers.length, 999, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireCheckbox().build());
    made.push(name);
  });
  var blank = ss.getSheetByName('Sheet1');
  if (blank && blank.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(blank);
  if (!prop_('ICON_URL')) {
    try { setupIcon_(); made.push('home-screen icon'); } catch (e) { made.push('home-screen icon (skipped: ' + e.message + ')'); }
  }
  var msg = made.length ? 'Added: ' + made.join(', ') + '.' : 'Everything was already set up, so nothing changed.';
  try { SpreadsheetApp.getUi().alert('Set up done', msg + '\n\nNext: add everyone to the Team tab (yourself as Manager), then deploy.', SpreadsheetApp.getUi().ButtonSet.OK); }
  catch (e) { Logger.log(msg); }
  return msg;
}
/** Saves the tower icon to Drive, shares it as view-only by link, and uses it as the app icon. */
function setupIcon_() {
  var file = DriveApp.createFile(Utilities.newBlob(Utilities.base64Decode(ICON_PNG_B64), 'image/png', 'Serracom Inventory Tracker icon.png'));
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  PropertiesService.getScriptProperties().setProperty('ICON_URL', 'https://lh3.googleusercontent.com/d/' + file.getId());
}
function newTab_(ss, name, headers) {
  var sh = ss.insertSheet(name);
  sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
  sh.setFrozenRows(1);
  return sh;
}
function list_(items) { return SpreadsheetApp.newDataValidation().requireValueInList(items, true).setAllowInvalid(true).build(); }

/* Site IDs from SITE IDS FOR TRACKER.xlsx (Nov 1, 2026). setupTabs loads them into the Sites tab. */
var SITE_LIST = { AU: '', HN: '' };   // the site IDs live on the Sites tab (kept out of this public repo)

var ICON_PNG_B64 = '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';
