/**
 * CHAT order confirmations and WOT tickets, read from email.
 *
 * Outlook redirects the T-Mobile emails to Ricardo's Gmail. A small script in that Gmail
 * (mail-feed/Feed.gs in the repo) sends them here every 10 minutes through ingestMail.
 * The first key it sends is saved as MAIL_KEY (Script properties); after that only that key works.
 * To change the key, delete MAIL_KEY in Project Settings → Script properties.
 *
 * Tabs (made the first time they're needed):
 *   CHAT Orders – one row per TMS #, from "Serracom … Return Replace CHAT Order" confirmations.
 *   WOT Tickets – one row per WOT #, from tess@service-now.com "Work order task …" emails.
 */
var CHAT_ORDERS_TAB = 'CHAT Orders', WOT_TAB = 'WOT Tickets';
var CHAT_ORDER_HEADERS = ['TMS #', 'CONF #', 'MARKET', 'SITE ID', 'INC #', 'SKU', 'DESCRIPTION', 'RETURN', 'EXPECTED PART #', 'EXPECTED ASSET #', 'EXPECTED SERIAL #',
  'EMAIL DATE', 'RETURN BY', 'SUBJECT', 'DUPLICATE SN', 'RETURNED ON', 'RETURNED BY', 'ADDED'];
var WOT_HEADERS = ['WOT #', 'MARKET', 'SITE ID', 'INC #', 'SHORT DESCRIPTION', 'TEMPLATE', 'ASSIGNED TO', 'LAST UPDATE', 'RECEIVED', 'UPDATED', 'SUBJECT'];

/** Called by the Gmail feed. items: [{id, from, to, subject, date, html, text}] */
function ingestMail(key, items) {
  key = String(key || '');
  if (key.length < 20) throw new Error('AUTH');
  var props = PropertiesService.getScriptProperties(), saved = props.getProperty('MAIL_KEY');
  if (!saved) props.setProperty('MAIL_KEY', key);
  else if (saved !== key) throw new Error('AUTH');
  var ss = book_(), out = { chat: 0, wot: 0, skipped: 0, dupSn: [] };
  var lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    [].concat(items || []).slice(0, 60).forEach(function (m) {
      var subj = String(m.subject || ''), from = String(m.from || '').toLowerCase();
      // forwarded by hand from a serracom.com mailbox: use the original sender in the quoted header
      if (/@serracom\.com/.test(from)) { var fh = String(m.text || cleanCell_(String(m.html || ''))).match(/From:\s*[^\n]*?([\w.+-]+@(?:t-mobile\.com|service-now\.com))/i); if (fh) { from = fh[1].toLowerCase();
        var sent = String(m.text || cleanCell_(String(m.html || ''))).match(/Sent:\s*(?:\w+,\s*)?([A-Za-z]+ \d{1,2}, \d{4},? \d{1,2}:\d{2}\s*[AP]M)/i);
        if (sent) { var d = new Date(sent[1].replace(',', '').replace(/,(?=\s*\d{1,2}:)/, '')); if (!isNaN(d)) m.date = d.toISOString(); } } }
      if (/work order task\s+WOT\d+/i.test(subj)) { out.skipped++; return; } // WOT tickets turned off Dec 8 (Tickets tab removed)
      // T-Mobile confirmations: subjects vary ("… CHAT Order …", "… Return Replace order for Weekend Coverage …")
      if (/t-mobile\.com/.test(from) && /TMS\d{5,}/.test(String(m.html || '') + String(m.text || '')) && /order\s*#/i.test(String(m.html || '') + String(m.text || ''))) {
        var r = saveChat_(ss, m); out.chat += r.added; out.dupSn = out.dupSn.concat(r.dupSn); return;
      }
      out.skipped++;
    });
  } finally {
    lock.releaseLock();
  }
  if (out.dupSn.length) dupSnAlert_(ss, out.dupSn);
  try { out.tellworks = processTellworksChecks_(ss); } catch (e) { out.tellworksError = String(e); }
  return JSON.stringify(out);
}

/* ---------- CHAT order confirmations ---------- */
function marketFromSubject_(s) { return /houston/i.test(s) ? 'HN' : /austin/i.test(s) ? 'AU' : ''; }
function cleanCell_(s) {
  return String(s).replace(/<br\s*\/?>/gi, ' ').replace(/<[^>]+>/g, '').replace(/&nbsp;|&#160;/gi, ' ').replace(/&amp;/gi, '&').replace(/&lt;/gi, '<').replace(/&gt;/gi, '>')
    .replace(/&#(\d+);/g, function (_, n) { return String.fromCharCode(+n); }).replace(/[​-‍﻿]/g, '').replace(/\s+/g, ' ').trim();
}
function hkey_(s) { return String(s).toUpperCase().replace(/[^A-Z0-9]/g, ''); }
/** Tables in an HTML body: [{headers:[…], rows:[[…]]}]. A header row is one that has "Order #". */
function htmlTables_(html) {
  var out = [], cur = null;
  (String(html).match(/<tr[\s\S]*?<\/tr>/gi) || []).forEach(function (tr) {
    var cells = (tr.match(/<t[dh][^>]*>[\s\S]*?<\/t[dh]>/gi) || []).map(cleanCell_);
    if (!cells.length) return;
    if (cells.some(function (c) { return /^order\s*#$/i.test(c); })) { cur = { headers: cells, rows: [] }; out.push(cur); return; }
    if (cur && cells.some(function (c) { return /^TMS\d{5,}$/.test(c); })) cur.rows.push(cells);
  });
  return out;
}
/** Same as htmlTables_ for plain text where cells are on their own lines (Outlook's text view). */
function textTables_(text) {
  var tok = String(text).split(/\s*[\r\n\t]+\s*/).map(function (t) { return t.replace(/[​-‍﻿]/g, '').trim(); }).filter(String);
  var out = [], i = 0, isData = function (t) { return /^TMS\d{5,}$/.test(t) || /^C\d{6,}$/.test(t); };
  while (i < tok.length) {
    if (/^(order|conf)\s*#$/i.test(tok[i])) {
      var h = [];
      while (i < tok.length && !isData(tok[i]) && h.length < 20) h.push(tok[i++]);
      if (!h.some(function (x) { return /^order\s*#$/i.test(x); })) continue;
      var t = { headers: h, rows: [] }, starts = /^conf\s*#$/i.test(h[0]) ? /^C\d{6,}$/ : /^TMS\d{5,}$/;
      // rows are cut at the next row-start token, not by width: Outlook's text view drops empty cells
      // (blank Expected Returned Asset#). A short row gets blanks put back in front of its last cell (the serial).
      while (i < tok.length && starts.test(tok[i])) {
        var r = [tok[i++]];
        while (i < tok.length && !starts.test(tok[i]) && r.length < h.length && !/^(below are|order\s*#|conf\s*#)/i.test(tok[i])) r.push(tok[i++]);
        if (r.length < h.length && /SERIAL/i.test(h[h.length - 1]) && r.length >= h.length - 2) { var last = r.pop(); while (r.length < h.length - 1) r.push(''); r.push(last); }
        t.rows.push(r);
      }
      out.push(t);
    } else i++;
  }
  return out;
}
/** Every TMS line in a confirmation email. */
function parseChat_(m) {
  var body = String(m.html || ''), text = String(m.text || '');
  var tables = body ? htmlTables_(body) : [];
  if (!tables.some(function (t) { return t.rows.length; })) tables = textTables_(text || cleanCell_(body.replace(/<\/(td|th|tr|p|div)>/gi, '\n')));
  var plain = text || cleanCell_(body);
  var conf = (plain.match(/Confirmation\s*#\s*:?\s*(C\d{5,})/i) || [])[1] || '';
  var subj = String(m.subject || ''), market = marketFromSubject_(subj), when = m.date ? new Date(m.date) : new Date();
  var rows = [];
  tables.forEach(function (t) {
    var h = t.headers.map(hkey_), at = function (r, names) { for (var n = 0; n < names.length; n++) { var i = h.indexOf(names[n]); if (i >= 0) return String(r[i] || '').trim(); } return ''; };
    var ret = h.indexOf('EXPECTEDRETURNEDSERIAL') >= 0 || h.indexOf('EXPECTEDRETURNEDASSET') >= 0;
    t.rows.forEach(function (r) {
      var tms = at(r, ['ORDER']); if (!/^TMS\d{5,}$/.test(tms)) return;
      rows.push({ tms: tms, conf: at(r, ['CONF']) || conf, market: market, site: at(r, ['SITEID', 'FAILURELOCATIONSITEID']).toUpperCase(), inc: at(r, ['TROUBLETICKET']).toUpperCase(),
        sku: at(r, ['SKUSAP', 'SKU']) || (at(r, ['PARTDESC']).match(/^\d+/) || [''])[0], desc: at(r, ['MATERIALDESCRIPTION']) || at(r, ['PARTDESC']).replace(/^\d+\s*-\s*/, ''), ret: ret ? 'YES' : 'NO',
        part: at(r, ['EXPECTEDRETURNEDPART']), asset: notOrderNo_(norm_(at(r, ['EXPECTEDRETURNEDASSET']))), serial: notOrderNo_(norm_(at(r, ['EXPECTEDRETURNEDSERIAL']))),
        date: when, subject: subj });
    });
  });
  return rows;
}
/** A TMS # or confirmation # is never a serial or asset tag: blank it if the table was read out of line. */
function notOrderNo_(v) { return /^(TMS\d{5,}|C\d{6,})$/.test(String(v)) ? '' : v; }
function chatOrdersTab_(ss) {
  var sh = ss.getSheetByName(CHAT_ORDERS_TAB);
  if (!sh) { sh = newTab_(ss, CHAT_ORDERS_TAB, CHAT_ORDER_HEADERS); sh.getRange('A:A').setNumberFormat('@'); }
  return sh;
}
function saveChat_(ss, m) {
  var rows = parseChat_(m), res = { added: 0, dupSn: [] };
  if (!rows.length) return res;
  var sh = chatOrdersTab_(ss);
  CHAT_ORDER_HEADERS.forEach(function (n) { ensureCol_(sh, n); });
  var h = headers_(sh), last = sh.getLastRow(), vals = last > 1 ? sh.getRange(2, 1, last - 1, h.length).getValues() : [];
  var ix = function (n) { return h.indexOf(n); }, have = {}, bySn = {};
  vals.forEach(function (v, i) {
    have[String(v[ix('TMS #')]).trim().toUpperCase()] = i + 2;
    var s = norm_(v[ix('EXPECTED SERIAL #')]); if (s && String(v[ix('RETURN')]).toUpperCase() === 'YES') (bySn[s] = bySn[s] || []).push({ tms: String(v[ix('TMS #')]), row: i + 2 });
  });
  var add = [];
  rows.forEach(function (r) {
    if (have[r.tms]) return;
    var row = blankRow_(h.length), put = function (n, v) { var i = ix(n); if (i >= 0) row[i] = v; };
    put('TMS #', r.tms); put('CONF #', r.conf); put('MARKET', r.market || marketOfSite_(ss, r.site)); put('SITE ID', r.site); put('INC #', r.inc); put('SKU', r.sku);
    put('DESCRIPTION', r.desc); put('RETURN', r.ret); put('EXPECTED PART #', r.part); put('EXPECTED ASSET #', r.asset); put('EXPECTED SERIAL #', r.serial);
    put('EMAIL DATE', r.date); put('RETURN BY', r.ret === 'YES' ? new Date(r.date.getTime() + 10 * 864e5) : ''); put('SUBJECT', r.subject); put('ADDED', new Date());
    if (r.ret === 'YES' && r.serial) {
      var prev = bySn[r.serial] || [];
      if (prev.length) {
        put('DUPLICATE SN', 'Also on ' + prev.map(function (p) { return p.tms; }).join(', '));
        prev.forEach(function (p) { if (p.row) { var c = sh.getRange(p.row, ix('DUPLICATE SN') + 1), was = String(c.getValue()); if (was.indexOf(r.tms) < 0) c.setValue((was ? was + ', ' : 'Also on ') + r.tms); } });
        res.dupSn.push({ sn: r.serial, tms: [r.tms].concat(prev.map(function (p) { return p.tms; })), site: r.site });
      }
      (bySn[r.serial] = bySn[r.serial] || []).push({ tms: r.tms, row: 0 });
    }
    have[r.tms] = -1; add.push(row);
  });
  if (add.length) { sh.getRange(Math.max(last, 1) + 1, 1, add.length, h.length).setValues(add); res.added = add.length; }
  return res;
}
function dupSnAlert_(ss, list) {
  try {
    var to = readTeam_(ss).filter(function (m) { return m.role === 'MANAGER' && !m.noAlerts; }).map(function (m) { return m.email; });
    if (!to.length) return;
    MailApp.sendEmail({ to: to.join(','), name: 'Serracom Inventory Tracker', subject: 'Serial used on more than one CHAT order',
      body: 'These serials are on more than one CHAT order:\n\n' + list.map(function (d) { return '  - ' + d.sn + ' (' + d.site + '): ' + d.tms.join(', '); }).join('\n') + '\n\nCheck the CHAT Orders tab.' });
  } catch (e) { console.log('dup alert failed: ' + e); }
}
function marketOfSite_(ss, site) {
  site = norm_(site); if (!site) return '';
  var sh = ss.getSheetByName(SITES_TAB); if (!sh || sh.getLastRow() < 2) return '';
  var h = headers_(sh), si = h.indexOf('SITE ID'), mi = h.indexOf('MARKET');
  var v = sh.getRange(2, 1, sh.getLastRow() - 1, h.length).getValues();
  for (var i = 0; i < v.length; i++) if (norm_(v[i][si]) === site) return String(v[i][mi]).trim().toUpperCase();
  return '';
}

/* ---------- WOT tickets ---------- */
function parseWot_(m) {
  var subj = String(m.subject || ''), sm = subj.match(/work order task\s+(WOT\d+)\s*(.*)$/i);
  if (!sm) return null;
  var t = String(m.text || '') || cleanCell_(String(m.html || '').replace(/<\/(td|th|tr|p|div)>|<br\s*\/?>/gi, '\n'));
  var get = function (label) { var r = t.match(new RegExp(label + '\\s*:\\s*([^\\r\\n]*)', 'i')); return r ? cleanCell_(r[1]) : ''; };
  var to = String(m.to || '').replace(/<[^>]*>/g, '').replace(/"/g, '').split(',')[0].trim();
  var qTo = t.match(/^\s*To:\s*([^<\r\n;]+)/im);   // forwarded by hand: the original To in the quoted header
  if (qTo && (/@gmail\.com/i.test(to) || !to)) to = qTo[1].trim();
  return { wot: sm[1].toUpperCase(), event: sm[2].trim(), site: get('Site').toUpperCase().split(/\s/)[0], inc: (get('Related Incident').match(/INC\d+/i) || [''])[0].toUpperCase(),
    short: get('Short description'), template: get('Template'), to: to, date: m.date ? new Date(m.date) : new Date(), subject: subj };
}
function saveWot_(ss, m) {
  var w = parseWot_(m); if (!w) return false;
  var sh = ss.getSheetByName(WOT_TAB) || newTab_(ss, WOT_TAB, WOT_HEADERS);
  WOT_HEADERS.forEach(function (n) { ensureCol_(sh, n); });
  var h = headers_(sh), ix = function (n) { return h.indexOf(n); }, r = findSerialRow_(sh, w.wot, ix('WOT #'));
  if (r > 1) {   // seen before: keep the newest update
    var prev = sh.getRange(r, ix('UPDATED') + 1).getValue();
    if (prev instanceof Date && prev >= w.date) return false;
    sh.getRange(r, ix('LAST UPDATE') + 1).setValue(w.event); sh.getRange(r, ix('UPDATED') + 1).setValue(w.date);
    if (/assigned/i.test(w.event) && w.to) sh.getRange(r, ix('ASSIGNED TO') + 1).setValue(w.to);
    return true;
  }
  var row = blankRow_(h.length), put = function (n, v) { var i = ix(n); if (i >= 0) row[i] = v; };
  put('WOT #', w.wot); put('MARKET', marketOfSite_(ss, w.site)); put('SITE ID', w.site); put('INC #', w.inc); put('SHORT DESCRIPTION', w.short); put('TEMPLATE', w.template);
  put('ASSIGNED TO', /assigned/i.test(w.event) ? w.to : ''); put('LAST UPDATE', w.event); put('RECEIVED', w.date); put('UPDATED', w.date); put('SUBJECT', w.subject);
  sh.getRange(Math.max(sh.getLastRow(), 1) + 1, 1, 1, row.length).setValues([row]);
  return true;
}

/* ---------- returned & closed out ---------- */
/**
 * The bad radio was dropped off for its CHAT order: closes the red tag and moves the radio to Tellworks.
 * Anyone signed in can close one out; only managers can undo.
 */
function closeOut(token, market, tagRow, badSn, value, tms, asEmail) {
  var ss = book_(), real = who_(ss, token), user = actAs_(ss, real, asEmail), c = market_(market);
  requireManager_(real); // managers mark returns (and undo them)
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var b = badRow_(ss, c, tagRow, badSn);
    if (value && b.sh.getRange(b.r, b.boxCol).getValue() !== true) throw new Error('NOT_ORDERED');
    var onC = ensureCol_(b.sh, 'RETURNED ON'), byC = ensureCol_(b.sh, 'RETURNED BY'), tC = ensureCol_(b.sh, 'RETURN TMS #');
    if (value && String(b.sh.getRange(b.r, onC).getValue()).trim()) throw new Error('ALREADY_CLOSED');
    tms = String(tms || (value ? '' : b.sh.getRange(b.r, tC).getValue()) || '').trim().toUpperCase();
    b.sh.getRange(b.r, onC).setValue(value ? new Date() : '');
    b.sh.getRange(b.r, byC).setValue(value ? byLine_(user) : '');
    b.sh.getRange(b.r, tC).setValue(value ? tms : '');
    var co = ss.getSheetByName(CHAT_ORDERS_TAB);
    if (co && tms) {
      var h = headers_(co), r = findSerialRow_(co, tms, h.indexOf('TMS #'));
      if (r > 1) { co.getRange(r, ensureCol_(co, 'RETURNED ON')).setValue(value ? new Date() : ''); co.getRange(r, ensureCol_(co, 'RETURNED BY')).setValue(value ? byLine_(user) : ''); }
    }
    var moved = orderToTellworks_(ss, user, c, b, badSn, !!value, value ? 'Returned & closed out' + (tms ? ' (' + tms + ')' : '') : 'Close out undone');
    return JSON.stringify({ ok: true, row: b.r, moved: moved });
  } finally {
    lock.releaseLock();
  }
}

/**
 * A CHAT order line with no red tag (the radio came back some other way): the bad radio was dropped off.
 * Stamps RETURNED ON/BY on the CHAT Orders row and moves the radio to Tellworks if it is in inventory.
 * Anyone signed in can close one out; only managers can undo.
 */
function closeChatOrder(token, market, tms, serial, value, asEmail) {
  var ss = book_(), real = who_(ss, token), user = actAs_(ss, real, asEmail), c = market_(market);
  requireManager_(real); // managers mark returns (and undo them)
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var co = ss.getSheetByName(CHAT_ORDERS_TAB);
    if (!co) throw new Error('NOT_FOUND');
    var h = headers_(co), ti = h.indexOf('TMS #'), si = h.indexOf('EXPECTED SERIAL #'), last = co.getLastRow(), r = -1;
    var vals = last > 1 ? co.getRange(2, 1, last - 1, h.length).getValues() : [];
    tms = String(tms || '').trim().toUpperCase();
    for (var i = 0; i < vals.length; i++) {
      if (String(vals[i][ti]).trim().toUpperCase() === tms && (!serial || norm_(vals[i][si]) === norm_(serial))) { r = i + 2; break; }
    }
    if (r < 2) throw new Error('NOT_FOUND');
    var onC = ensureCol_(co, 'RETURNED ON'), byC = ensureCol_(co, 'RETURNED BY');
    if (value && String(co.getRange(r, onC).getValue()).trim()) throw new Error('ALREADY_CLOSED');
    co.getRange(r, onC).setValue(value ? new Date() : '');
    co.getRange(r, byC).setValue(value ? byLine_(user) : '');
    var sn = serial || co.getRange(r, si + 1).getValue(), moved = '';
    if (String(sn).trim()) moved = orderToTellworks_(ss, user, c, { sh: co, r: r }, sn, !!value, value ? 'Returned & closed out (' + tms + ')' : 'Close out undone');
    return JSON.stringify({ ok: true, row: r, moved: moved });
  } finally {
    lock.releaseLock();
  }
}

/* ---------- Tellworks daily check ---------- */
/**
 * The daily Tellworks check adds a row (TMS #, SEEN ON) to the "Tellworks Check" tab for each TMS
 * found under Pending Returns in Tellworks (= Tellworks has the part). Every mail-feed run (10 min)
 * closes those orders out: the red tag (if any) and the CHAT order line get RETURNED ON/BY, and the
 * radio moves to TELLWORKS in inventory. RESULT says what happened.
 */
var TW_CHECK_TAB = 'Tellworks Check';
function processTellworksChecks_(ss) {
  var sh = ss.getSheetByName(TW_CHECK_TAB);
  if (!sh || sh.getLastRow() < 2) return 0;
  var h = headers_(sh), ti = h.indexOf('TMS #'), ri = ensureCol_(sh, 'RESULT') - 1, done = 0;
  var rows = sh.getRange(2, 1, sh.getLastRow() - 1, Math.max(sh.getLastColumn(), ri + 1)).getValues();
  if (!rows.some(function (row) { return String(row[ti] || '').trim() && !String(row[ri] || '').trim(); })) return 0;
  var co = ss.getSheetByName(CHAT_ORDERS_TAB);
  if (!co) return 0;
  var user = { email: 'Tellworks check' };
  var lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    var ch = headers_(co), cTms = ch.indexOf('TMS #'), cSn = ch.indexOf('EXPECTED SERIAL #'), cMk = ch.indexOf('MARKET');
    var cOn = ensureCol_(co, 'RETURNED ON'), cBy = ensureCol_(co, 'RETURNED BY');
    var cv = co.getRange(2, 1, co.getLastRow() - 1, co.getLastColumn()).getValues();
    rows.forEach(function (row, i) {
      var tms = String(row[ti] || '').trim().toUpperCase();
      if (!tms || String(row[ri] || '').trim()) return;
      var res;
      var k = -1;
      for (var j = 0; j < cv.length; j++) if (String(cv[j][cTms]).trim().toUpperCase() === tms) { k = j; break; }
      if (k < 0) res = 'TMS not in CHAT Orders';
      else if (String(cv[k][cOn - 1]).trim()) res = 'Already returned';
      else {
        var r = k + 2, sn = String(cv[k][cSn] || '').trim(), mk = String(cv[k][cMk] || '').trim().toUpperCase(), why = 'Returned & closed out (' + tms + ', Tellworks check)';
        co.getRange(r, cOn).setValue(new Date()); co.getRange(r, cBy).setValue(byLine_(user));
        res = 'Closed';
        if (sn && MARKETS[mk]) {
          var c = MARKETS[mk], b = null, bad = ss.getSheetByName(c.bad);
          if (bad) {
            var bh = headers_(bad), snCol = findCol_(bh, ['SERIAL NUMBER']) + 1, boxCol = findCol_(bh, ['CHAT ORDER SUBMITTED?']) + 1;
            var br = snCol > 0 ? findSerialRow_(bad, sn, snCol - 1) : -1;
            if (br > 1) b = { sh: bad, r: br, boxCol: boxCol };
          }
          if (b) {
            var onC = ensureCol_(b.sh, 'RETURNED ON');
            if (!String(b.sh.getRange(b.r, onC).getValue()).trim()) {
              b.sh.getRange(b.r, onC).setValue(new Date());
              b.sh.getRange(b.r, ensureCol_(b.sh, 'RETURNED BY')).setValue(byLine_(user));
              b.sh.getRange(b.r, ensureCol_(b.sh, 'RETURN TMS #')).setValue(tms);
              if (b.boxCol > 0 && b.sh.getRange(b.r, b.boxCol).getValue() !== true) b.sh.getRange(b.r, b.boxCol).setValue(true);
            }
            res += ' · red tag';
          } else b = { sh: co, r: r };
          if (orderToTellworks_(ss, user, c, b, sn, true, why)) res += ' · moved to Tellworks';
        }
        done++;
      }
      sh.getRange(i + 2, ri + 1).setValue(res + ' · ' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'M/d h:mm a'));
    });
  } finally {
    lock.releaseLock();
  }
  return done;
}
