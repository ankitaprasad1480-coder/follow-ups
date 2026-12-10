/**
 * DigiMenu Invoice Follow-ups: Google Apps Script backend (bound to the Google Sheet).
 *
 * This file is deliberately small. It only:
 *   1. reads the invoice tab and the Email_Drafts tab,
 *   2. sends the emails the web page asks for (one email per invoice),
 *   3. writes Last Follow-up Date / Follow-up Count / Email Status back to the sheet.
 * All screens, tones and wording live in index.html on GitHub, so changing the app
 * never needs a new Apps Script deployment.
 *
 * Safety: while test mode is on (the default), every email goes only to the test
 * address and the sheet is not changed. Test mode is stored here, on the server.
 */

const API_VERSION = 'simple-1';
const INVOICE_TAB = 'Outstanding_Invoices';
const DRAFTS_TAB = 'Email_Drafts';
const SENDER_EMAIL = 'finance@mydigimenu.com';
const MAX_EMAILS_PER_CALL = 10;      // the page sends in small batches, so no request runs long
const MAX_ROWS = 5000;               // upper bound on rows read, keeps memory use small
const MAX_COLS = 30;
const SETTINGS_KEY = 'SETTINGS_SIMPLE1';  // own name, so this version always starts in test mode

// ------------------------------------------------------------------ sheet menu
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Invoice Follow-ups')
    .addItem('Show web app access key', 'showAccessKey')
    .addToUi();
}

function showAccessKey() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  PropertiesService.getScriptProperties().setProperty('SPREADSHEET_ID', ss.getId());
  SpreadsheetApp.getUi().alert('Web app access key',
    'Paste this key into the web app when it asks for the access key:\n\n' + getKey_() +
    '\n\nKeep it private: anyone with the key and the Web App URL can send reminders.',
    SpreadsheetApp.getUi().ButtonSet.OK);
}

function getKey_() {
  const p = PropertiesService.getScriptProperties();
  let k = p.getProperty('API_KEY');
  if (!k) { k = Utilities.getUuid().replace(/-/g, ''); p.setProperty('API_KEY', k); }
  return k;
}

// ------------------------------------------------------------------ web API
function doGet() {
  return json_({ ok: true, version: API_VERSION, message: 'Invoice follow-up API (' + API_VERSION + ') is running.' });
}

function doPost(e) {
  let req;
  try { req = JSON.parse((e && e.postData && e.postData.contents) || '{}'); }
  catch (err) { return json_({ ok: false, version: API_VERSION, error: 'Bad request.' }); }
  try {
    const key = PropertiesService.getScriptProperties().getProperty('API_KEY');
    if (!key || String(req.key || '') !== key) {
      return json_({ ok: false, version: API_VERSION, code: 'BAD_KEY', error: 'The access key is wrong. In the sheet: Invoice Follow-ups → Show web app access key.' });
    }
    let data;
    switch (req.action) {
      case 'load': data = load_(); break;
      case 'send': data = withLock_(() => send_(req.emails)); break;
      case 'saveDrafts': data = withLock_(() => saveDrafts_(req.drafts)); break;
      case 'saveSettings': data = saveSettings_(req.settings); break;
      default: throw new Error('Unknown action.');
    }
    return json_({ ok: true, version: API_VERSION, data: data });
  } catch (err) {
    return json_({ ok: false, version: API_VERSION, error: String(err && err.message || err) });
  }
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) throw new Error('Another send is still running. Try again in a moment.');
  try { return fn(); } finally { lock.releaseLock(); }
}

// ------------------------------------------------------------------ load
function load_() {
  const ss = getSS_();
  const tz = ss.getSpreadsheetTimeZone ? ss.getSpreadsheetTimeZone() : Session.getScriptTimeZone();
  const sh = invoiceSheet_(ss);
  const settings = getSettings_();
  const sender = senderInfo_();
  return {
    today: Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd'),
    sheetName: ss.getName(),
    sheetUrl: ss.getUrl(),
    tab: sh ? sh.getName() : null,
    rows: sh ? readRows_(sh, tz) : [],
    drafts: readDrafts_(ss),
    settings: settings,
    sender: sender,
    signature: signature_(sender.address),
    quotaLeft: MailApp.getRemainingDailyQuota(),
  };
}

/** The Outstanding_Invoices tab, or else the first tab whose first rows contain an "Invoice No" header. */
function invoiceSheet_(ss) {
  const named = ss.getSheetByName(INVOICE_TAB);
  if (named) return named;
  const tabs = ss.getSheets();
  for (let i = 0; i < tabs.length; i++) {
    if (headerRow_(tabs[i]) > 0) return tabs[i];
  }
  return null;
}

function norm_(s) { return String(s || '').toLowerCase().replace(/[^a-z0-9]/g, ''); }

/** Row number (1-based) of the header row: the first of the top 5 rows with an invoice-number header. 0 if none. */
function headerRow_(sh) {
  const last = Math.min(sh.getLastRow(), 5), cols = Math.min(sh.getLastColumn(), MAX_COLS);
  if (!last || !cols) return 0;
  const top = sh.getRange(1, 1, last, cols).getDisplayValues();
  for (let r = 0; r < top.length; r++) {
    if (top[r].some(v => ['invoiceno', 'invoicenumber', 'invoice'].indexOf(norm_(v)) !== -1)) return r + 1;
  }
  return 0;
}

/** Header + non-empty rows. Dates become yyyy-MM-dd text. Each row keeps its sheet row number. */
function readRows_(sh, tz) {
  const lastRow = Math.min(sh.getLastRow(), MAX_ROWS), lastCol = Math.min(sh.getLastColumn(), MAX_COLS);
  if (!lastRow || !lastCol) return [];
  const values = sh.getRange(1, 1, lastRow, lastCol).getValues();
  const out = [];
  values.forEach((row, i) => {
    if (!row.some(v => v !== '' && v !== null)) return;
    out.push({ r: i + 1, v: row.map(v => isDate_(v) ? Utilities.formatDate(v, tz, 'yyyy-MM-dd') : v) });
  });
  return out;
}

function readDrafts_(ss) {
  const sh = ss.getSheetByName(DRAFTS_TAB);
  if (!sh || sh.getLastRow() < 2) return null;     // null = the page uses its built-in drafts
  return sh.getRange(2, 1, sh.getLastRow() - 1, 4).getDisplayValues()
    .filter(r => String(r[0]).trim() || String(r[2]).trim())
    .map(r => ({ name: String(r[0]).trim(), subject: String(r[1]), body: String(r[2]), tone: String(r[3]).trim() }));
}

// ------------------------------------------------------------------ settings
function getSettings_() {
  const raw = PropertiesService.getScriptProperties().getProperty(SETTINGS_KEY);
  let s = {};
  try { s = raw ? JSON.parse(raw) : {}; } catch (e) { s = {}; }
  return {
    testMode: s.testMode !== false,                                   // on unless switched off
    testEmail: s.testEmail || Session.getEffectiveUser().getEmail() || SENDER_EMAIL,
    senderName: s.senderName || 'DigiMenu Finance',
    onlyMarkedY: s.onlyMarkedY === true,
  };
}

function saveSettings_(inp) {
  inp = inp || {};
  const cur = getSettings_();
  if ('testMode' in inp) cur.testMode = inp.testMode !== false;
  if ('onlyMarkedY' in inp) cur.onlyMarkedY = inp.onlyMarkedY === true;
  if ('testEmail' in inp) {
    const t = String(inp.testEmail || '').trim();
    if (!isEmail_(t)) throw new Error('Test email address is not valid.');
    cur.testEmail = t;
  }
  if ('senderName' in inp) {
    const n = String(inp.senderName || '').trim();
    if (!n || n.length > 60) throw new Error('Sender name must be 1 to 60 characters.');
    cur.senderName = n;
  }
  PropertiesService.getScriptProperties().setProperty(SETTINGS_KEY, JSON.stringify(cur));
  return cur;
}

// ------------------------------------------------------------------ drafts
function saveDrafts_(drafts) {
  if (!Array.isArray(drafts) || !drafts.length) throw new Error('Keep at least one draft.');
  if (drafts.length > 50) throw new Error('At most 50 drafts.');
  const rows = drafts.map((d, i) => {
    const name = String(d.name || '').trim(), subject = String(d.subject || '').trim(), body = String(d.body || '');
    if (!name || name.length > 80) throw new Error('Draft ' + (i + 1) + ': the name must be 1 to 80 characters.');
    if (!subject || subject.length > 250) throw new Error('"' + name + '": the subject must be 1 to 250 characters.');
    if (!body.trim() || body.length > 8000) throw new Error('"' + name + '": the message must be 1 to 8000 characters.');
    return [name, subject, body, String(d.tone || '').trim()];
  });
  const ss = getSS_();
  const sh = ss.getSheetByName(DRAFTS_TAB) || ss.insertSheet(DRAFTS_TAB);
  sh.clearContents();
  sh.getRange(1, 1, 1, 4).setValues([['Draft Name', 'Subject', 'Message', 'Use automatically for tone']]).setFontWeight('bold');
  sh.getRange(2, 1, rows.length, 4).setValues(rows);
  return { drafts: readDrafts_(ss) };
}

// ------------------------------------------------------------------ send
function send_(emails) {
  if (!Array.isArray(emails) || !emails.length) throw new Error('Nothing to send.');
  if (emails.length > MAX_EMAILS_PER_CALL) throw new Error('Send at most ' + MAX_EMAILS_PER_CALL + ' emails per request.');
  const s = getSettings_();
  const sender = senderInfo_();
  const sig = signature_(sender.address);
  const ss = getSS_();
  const sh = invoiceSheet_(ss);
  const track = s.testMode ? null : trackingColumns_(sh);
  const results = [];

  emails.forEach(m => {
    const res = { row: m.row, invoiceNo: String(m.invoiceNo || ''), ok: false };
    try {
      const to = (Array.isArray(m.to) ? m.to : []).map(x => String(x).trim()).filter(isEmail_);
      if (!to.length) throw new Error('No valid client email address.');
      const subject = String(m.subject || '').replace(/\s+/g, ' ').trim();
      if (!subject) throw new Error('The subject is empty.');
      let html = String(m.html || '');
      if (!html.trim()) throw new Error('The message is empty.');
      if (html.length > 100000) throw new Error('The message is too long.');
      if (MailApp.getRemainingDailyQuota() < to.length) throw new Error('Gmail daily sending limit reached. Try again tomorrow.');

      let realTo = to, realSubject = subject;
      if (s.testMode) {
        realTo = [s.testEmail];
        realSubject = '[TEST] ' + subject;
        html = '<div style="background:#fff4d6;border:1px solid #e0b252;padding:8px 12px;margin-bottom:14px;font:13px Arial,sans-serif">' +
          'TEST MODE: in live mode this email goes to ' + esc_(to.join(', ')) + '</div>' + html;
      }
      if (sig) html += '<br><div class="gmail_signature">' + sig + '</div>';
      const opts = { htmlBody: html, name: s.senderName };
      if (sender.useFrom) opts.from = sender.address;
      GmailApp.sendEmail(realTo.join(','), realSubject, htmlToText_(html), opts);
      res.ok = true;
      res.sentTo = realTo.join(', ');
      res.test = s.testMode;
      if (track) res.tracked = writeTracking_(sh, track, m, 'Sent (' + String(m.tone || 'manual') + ')');
    } catch (err) {
      res.error = String(err && err.message || err);
      if (track) { try { writeTracking_(sh, track, m, 'Failed: ' + res.error.slice(0, 120), true); } catch (e2) {} }
    }
    results.push(res);
  });
  return { results: results, quotaLeft: MailApp.getRemainingDailyQuota(), testMode: s.testMode };
}

function trackingColumns_(sh) {
  if (!sh) return null;
  const hr = headerRow_(sh);
  if (!hr) return null;
  const head = sh.getRange(hr, 1, 1, Math.min(sh.getLastColumn(), MAX_COLS)).getDisplayValues()[0].map(norm_);
  const find = names => { for (let i = 0; i < names.length; i++) { const c = head.indexOf(names[i]); if (c !== -1) return c + 1; } return 0; };
  return {
    headerRow: hr,
    invoice: find(['invoiceno', 'invoicenumber', 'invoice']),
    last: find(['lastfollowupdate', 'lastfollowup', 'lastsent']),
    count: find(['followupcount', 'sendcount']),
    status: find(['emailstatus', 'lastresult', 'status']),
  };
}

/** Writes the tracking cells only if that row still holds the same invoice number. */
function writeTracking_(sh, t, m, statusText, failedOnly) {
  const row = Number(m.row);
  if (!row || row <= t.headerRow || !t.invoice) return false;
  const cell = String(sh.getRange(row, t.invoice).getDisplayValue()).trim();
  if (cell !== String(m.invoiceNo || '').trim()) return false;       // rows moved: don't write to the wrong invoice
  if (!failedOnly) {
    if (t.last) sh.getRange(row, t.last).setValue(new Date());
    if (t.count) {
      const c = sh.getRange(row, t.count);
      c.setValue((Number(c.getValue()) || 0) + 1);
    }
  }
  if (t.status) sh.getRange(row, t.status).setValue(statusText);
  return true;
}

// ------------------------------------------------------------------ helpers
function getSS_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (ss) return ss;
  const id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  if (!id) throw new Error('Open the sheet once and click Invoice Follow-ups → Show web app access key.');
  return SpreadsheetApp.openById(id);
}

function senderInfo_() {
  const me = String(Session.getEffectiveUser().getEmail() || '').toLowerCase();
  const want = SENDER_EMAIL.toLowerCase();
  if (me === want) return { ok: true, useFrom: false, address: want, message: 'Emails are sent from ' + want + '.' };
  let aliases = [];
  try { aliases = GmailApp.getAliases().map(a => String(a).toLowerCase()); } catch (e) { aliases = []; }
  if (aliases.indexOf(want) !== -1) return { ok: true, useFrom: true, address: want, message: 'Emails are sent from ' + want + '.' };
  return { ok: false, useFrom: false, address: me, message: 'The script runs as ' + me + ', so emails go out from ' + me +
    ', not ' + want + '. Deploy the script while signed in as ' + want + '.' };
}

/** Your Gmail signature, when the Gmail API service is added in Apps Script. Empty otherwise. */
function signature_(address) {
  if (typeof Gmail === 'undefined') return '';
  try { return Gmail.Users.Settings.SendAs.get('me', address).signature || ''; }
  catch (e) { return ''; }
}

function isDate_(v) { return Object.prototype.toString.call(v) === '[object Date]' && !isNaN(v.getTime()); }
function isEmail_(s) { return /^[^\s@,;<>()]+@[^\s@,;<>()]+\.[^\s@,;<>()]+$/.test(String(s || '')); }
function esc_(s) { return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }
function htmlToText_(h) {
  return String(h).replace(/<br\s*\/?>/gi, '\n').replace(/<\/(p|div|tr|h\d)>/gi, '\n').replace(/<\/td>/gi, '  ')
    .replace(/<[^>]+>/g, '').replace(/&nbsp;/g, ' ').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&amp;/g, '&')
    .replace(/\n{3,}/g, '\n\n').trim();
}
