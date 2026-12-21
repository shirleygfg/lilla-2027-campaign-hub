/**
 * Lilla 2027 Campaign Hub — web app bound to the hub sheet.
 * Tabs read: Campaigns, Resorts, Requests, Proposals, Sales, Settings.
 */

/** JSON API for the GitHub Pages dashboard: GET ?api=data */
function doGet(e) {
  if (e && e.parameter && e.parameter.api === 'data') return json_({ ok: true, data: getData() });
  var title = getSetting_('Dashboard title') || 'Lilla 2027 Campaign Hub';
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle(title)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** POST body (text/plain JSON): {"action":"join"|"propose","form":{...}} */
function doPost(e) {
  try {
    var body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    var form = body.form || {};
    if (body.action === 'join') return json_({ ok: true, result: submitJoin(form) });
    if (body.action === 'propose') return json_({ ok: true, result: submitProposal(form) });
    return json_({ ok: false, error: 'Unknown action.' });
  } catch (err) {
    return json_({ ok: false, error: err.message });
  }
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Campaign Hub')
    .addItem('Show dashboard link', 'showDashboardLink')
    .addToUi();
}

function showDashboardLink() {
  var url = ScriptApp.getService().getUrl();
  var html = url
    ? '<p style="font-family:Arial">Dashboard: <a href="' + url + '" target="_blank">' + url + '</a></p>'
    : '<p style="font-family:Arial">Not deployed yet: Deploy → New deployment → Web app.</p>';
  SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutput(html).setWidth(520).setHeight(120), 'Campaign Hub');
}

function tz_() {
  return SpreadsheetApp.getActive().getSpreadsheetTimeZone() || 'Asia/Kuala_Lumpur';
}

function cell_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, tz_(), 'yyyy-MM-dd');
  return v;
}

function rows_(name) {
  var sh = SpreadsheetApp.getActive().getSheetByName(name);
  if (!sh || sh.getLastRow() < 2) return [];
  var values = sh.getDataRange().getValues();
  var head = values.shift().map(function (h) { return String(h).trim(); });
  return values
    .filter(function (r) { return String(r[0]).trim() !== ''; })
    .map(function (r) {
      var o = {};
      head.forEach(function (h, i) { if (h) o[h] = cell_(r[i]); });
      return o;
    });
}

function resortNames_() {
  return rows_('Resorts').map(function (r) { return String(r.Resort); });
}

function getSetting_(key) {
  var found = rows_('Settings').filter(function (r) { return r.Key === key; })[0];
  return found ? found.Value : '';
}

function getData() {
  var ss = SpreadsheetApp.getActive();
  var settings = {};
  rows_('Settings').forEach(function (r) { settings[r.Key] = r.Value; });
  var now = new Date();
  var user = '';
  try { user = Session.getActiveUser().getEmail(); } catch (e) {}
  return {
    campaigns: rows_('Campaigns'),
    resorts: rows_('Resorts'),
    requests: rows_('Requests'),
    proposals: rows_('Proposals'),
    sales: rows_('Sales'),
    settings: settings,
    sheetUrl: ss.getUrl(),
    today: Utilities.formatDate(now, tz_(), 'yyyy-MM-dd'),
    refreshedAt: Utilities.formatDate(now, tz_(), 'HH:mm'),
    user: user
  };
}

/** Text from the page goes into the sheet as plain text, never as a formula. */
function clean_(v, max) {
  var s = String(v == null ? '' : v).replace(/[\r\n]+/g, ' ').trim().slice(0, max || 300);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}

function submitJoin(form) {
  var campaignId = clean_(form.campaignId, 20);
  var resort = clean_(form.resort, 60);
  if (!campaignId || !resort) throw new Error('Pick a campaign and a resort.');
  if (!clean_(form.name, 80)) throw new Error('Enter your name.');
  if (resortNames_().indexOf(resort) < 0) throw new Error('Unknown resort ' + resort + '.');
  var known = rows_('Campaigns').some(function (c) { return c.ID === campaignId; });
  if (!known) throw new Error('Unknown campaign ' + campaignId + '.');
  var dup = rows_('Requests').some(function (r) { return r['Campaign ID'] === campaignId && r.Resort === resort && r.Status !== 'Declined'; });
  if (dup) throw new Error(resort + ' has already joined or requested this campaign.');
  var who = clean_(form.name, 80);
  var email = '';
  try { email = Session.getActiveUser().getEmail(); } catch (e) {}
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    SpreadsheetApp.getActive().getSheetByName('Requests')
      .appendRow([campaignId, resort, who + (email ? ' (' + email + ')' : ''), new Date(), 'Requested', clean_(form.note, 300)]);
  } finally {
    lock.releaseLock();
  }
  return true;
}

function submitProposal(form) {
  var idea = clean_(form.idea, 200);
  if (!idea) throw new Error('Describe the idea.');
  if (!clean_(form.name, 80)) throw new Error('Enter your name.');
  var from = clean_(form.resort, 60);
  if (from !== 'HQ' && resortNames_().indexOf(from) < 0) throw new Error('Unknown resort ' + from + '.');
  if (['Consumer', 'Corporate'].indexOf(form.audience) < 0) throw new Error('Pick an audience.');
  if (['Campaign', 'Promotion', 'On-ground event'].indexOf(form.type) < 0) throw new Error('Pick a type.');
  var email = '';
  try { email = Session.getActiveUser().getEmail(); } catch (e) {}
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var sh = SpreadsheetApp.getActive().getSheetByName('Proposals');
    var id = 'P' + ('00' + sh.getLastRow()).slice(-3);
    sh.appendRow([id, idea, clean_(form.resort, 60), clean_(form.name, 80) + (email ? ' (' + email + ')' : ''),
      clean_(form.audience, 20), clean_(form.type, 30), clean_(form.dates, 60), new Date(), 'New', clean_(form.notes, 500)]);
    return id;
  } finally {
    lock.releaseLock();
  }
}
