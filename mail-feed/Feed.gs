/**
 * Serracom Mail Feed — runs in Ricardo's Gmail (not the app's Google account).
 *
 * Outlook redirects T-Mobile CHAT confirmations and ServiceNow WOT emails to this Gmail.
 * Every 10 minutes this sends the new ones to the Serracom Inventory Tracker, which fills in
 * the CHAT Orders and WOT Tickets tabs. Sent emails get the Gmail label "Serracom App".
 *
 * Setup (once): script.google.com → New project (signed in to the Gmail) → paste this file,
 * put the key you were given in KEY below, save, pick "setup" next to Run, Run, and allow access.
 * The key is NOT in the public repo copy on purpose.
 */
var API = 'https://script.google.com/macros/s/AKfycbyOM9dVJ30C5CvUkpdZPOCmOr1SPSZBJO_BkAZcreGIH2d4NXoGC4XXg-ZJBPjJmHpP/exec';
var KEY = 'PASTE-KEY-HERE';
var LABEL = 'Serracom App';
var QUERY = '((from:tess@service-now.com subject:"Work order task") OR ((from:texasareaalmsupport@t-mobile.com OR from:joshua.gordon48@t-mobile.com) TMS) OR (from:ricardo.uribe@serracom.com ("Work order task" OR TMS))) newer_than:14d -label:"' + LABEL + '"';

function setup() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'sendNew') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('sendNew').timeBased().everyMinutes(10).create();
  sendNew();
}

function sendNew() {
  var label = GmailApp.getUserLabelByName(LABEL) || GmailApp.createLabel(LABEL);
  var filed = GmailApp.getUserLabelByName('Serracom CHAT Orders') || GmailApp.createLabel('Serracom CHAT Orders');
  var threads = GmailApp.search(QUERY, 0, 30);
  threads.forEach(function (th) {
    var items = th.getMessages().map(function (m) {
      return { id: m.getId(), from: m.getFrom(), to: m.getTo(), subject: m.getSubject(), date: m.getDate().toISOString(),
        html: m.getBody().slice(0, 200000), text: m.getPlainBody().slice(0, 50000) };
    });
    var res = UrlFetchApp.fetch(API, { method: 'post', contentType: 'text/plain', muteHttpExceptions: true,
      payload: JSON.stringify({ fn: 'ingestMail', args: [KEY, items] }) });
    var out = {}; try { out = JSON.parse(res.getContentText()); } catch (e) { out = { ok: false, error: res.getContentText().slice(0, 200) }; }
    if (!out.ok) { console.log('Not sent: ' + th.getFirstMessageSubject() + ' · ' + out.error); return; }
    th.addLabel(label);
    // keep forwarded Serracom emails out of the inbox, filed under their own label
    if (/@serracom\.com/i.test(th.getMessages()[0].getFrom())) { th.addLabel(filed); th.moveToArchive(); }
  });
}
