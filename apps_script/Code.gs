/**
 * CHILAPATHAR ED — high-units Google Sheet bridge.
 *
 * Bound to the spreadsheet "HIGH UNITS BILLED":
 *   https://docs.google.com/spreadsheets/d/1psJSCY8pRN1XI3gzrgKYnYomYrqZ3qjPGjRRsdxruZc
 *
 * Tabs:
 *   CHILAPATHAR  — current calculated high-units table (replaced on every refresh)
 *   JONAI        — current calculated high-units table (replaced on every refresh)
 *   UPDATED DATA — permanent timestamped history (appended on every refresh)
 *
 * Deploy:
 *   1. Open the spreadsheet → Extensions → Apps Script.
 *   2. Replace Code.gs with this file (JavaScript only — do not paste the JSON here).
 *   3. Run  setup  once and approve the permissions.
 *      The CHILAPATHAR, JONAI and UPDATED DATA tabs must then show header rows.
 *   4. Deploy → New deployment → Web app.
 *        Execute as: Me
 *        Who has access: Anyone
 *      Copy the URL that ends in /exec (not /dev).
 *   5. In the dashboard: Admin login → Google Sheet sync → paste the /exec URL
 *      → Save URL → Test & Load.
 *   6. Open Billing → press "↻ Refresh & Save". The status must say
 *      "Updated · 1169 rows · <date/time>". Only then is the sheet written.
 */

var SHEET_ID = '1psJSCY8pRN1XI3gzrgKYnYomYrqZ3qjPGjRRsdxruZc';
var HISTORY_TAB = 'UPDATED DATA';
var MAIN_TABS = ['CHILAPATHAR', 'JONAI'];
var TOKEN = 'CHILAPATHAR-ED-2026';
var TZ = 'Asia/Kolkata';

var HEADERS = [
  'batch', 'timestamp', 'esd', 'month', 'consumer no', 'category',
  'connected load', 'unib', 'current demand', 'corrected current demand',
  'bill type', 'action', 'ratio', 'edited at'
];

var MAIN_HEADERS = [
  'month', 'consumer no', 'category', 'connected load', 'unib',
  'current demand', 'corrected current demand', 'bill type', 'action',
  'batch', 'timestamp'
];

function setup() {
  var ss = SpreadsheetApp.openById(SHEET_ID);
  ensureHeaders_(getTab_(ss, HISTORY_TAB), HEADERS);
  MAIN_TABS.forEach(function (name) {
    ensureHeaders_(getTab_(ss, name), MAIN_HEADERS);
  });
  SpreadsheetApp.flush();
  return 'Tabs ready: ' + MAIN_TABS.join(', ') + ', ' + HISTORY_TAB;
}

function doGet(e) {
  var p = (e && e.parameter) || {};
  var out;
  try {
    out = readLatest_();
  } catch (err) {
    out = { ok: false, error: String(err), rows: [], batch: 0, updated_at: '' };
  }
  var callback = String(p.callback || '').replace(/[^A-Za-z0-9_.$]/g, '');
  if (callback) {
    return ContentService
      .createTextOutput(callback + '(' + JSON.stringify(out) + ');')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService
    .createTextOutput(JSON.stringify(out))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
    var body = {};
    if (e && e.postData && e.postData.contents) {
      body = JSON.parse(e.postData.contents);
    } else if (e && e.parameter && e.parameter.payload) {
      body = JSON.parse(e.parameter.payload);
    }
    if (String(body.token || '') !== TOKEN) {
      throw new Error('Invalid dashboard token');
    }
    if (String(body.action || 'append') !== 'append') {
      throw new Error('Unsupported action: ' + body.action);
    }
    var rows = Array.isArray(body.rows) ? body.rows : [];
    var batch = Number(body.batch) || Date.now();
    var updatedAt = body.updated_at || new Date(batch).toISOString();

    var ss = SpreadsheetApp.openById(SHEET_ID);

    // Permanent history: append this refresh to UPDATED DATA.
    var history = getTab_(ss, HISTORY_TAB);
    ensureHeaders_(history, HEADERS);
    if (rows.length) {
      var values = rows.map(function (r) { return toRow_(r, batch, updatedAt); });
      history.getRange(history.getLastRow() + 1, 1, values.length, HEADERS.length).setValues(values);
    }

    // Current calculated table: replace the CHILAPATHAR and JONAI tabs.
    writeMainTabs_(ss, rows, batch, updatedAt);

    SpreadsheetApp.flush();
    return json_({ ok: true, count: rows.length, batch: batch, updated_at: updatedAt });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (ignore) {}
  }
}

function writeMainTabs_(ss, rows, batch, updatedAt) {
  MAIN_TABS.forEach(function (esd) {
    var sh = getTab_(ss, esd);
    ensureHeaders_(sh, MAIN_HEADERS);
    var values = rows
      .filter(function (r) { return String(r.esd || '').toUpperCase() === esd; })
      .map(function (r) { return toMainRow_(r, batch, updatedAt); })
      .sort(function (a, b) {
        return String(b[0]).localeCompare(String(a[0])) ||
          String(a[1]).localeCompare(String(b[1]));
      });

    if (sh.getLastRow() > 1) {
      var width = Math.max(sh.getLastColumn(), MAIN_HEADERS.length);
      sh.getRange(2, 1, sh.getLastRow() - 1, width).clearContent();
    }
    if (values.length) {
      sh.getRange(2, 1, values.length, MAIN_HEADERS.length).setValues(values);
    }
  });
}

function getTab_(ss, name) {
  var sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  return sh;
}

function ensureHeaders_(sh, headers) {
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    sh.getRange(1, 1, 1, headers.length).setFontWeight('bold');
    sh.setFrozenRows(1);
    return;
  }
  var current = sh.getRange(1, 1, 1, headers.length).getValues()[0]
    .map(function (v) { return String(v).trim().toLowerCase(); });
  var matches = headers.every(function (h, i) {
    return current[i] === String(h).toLowerCase();
  });
  if (!matches) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    sh.getRange(1, 1, 1, headers.length).setFontWeight('bold');
  }
  sh.setFrozenRows(1);
}

function toRow_(r, batch, updatedAt) {
  return [
    Number(r.batch) || batch,
    String(r.timestamp || updatedAt),
    String(r.esd || '').toUpperCase(),
    String(r.month || ''),
    String(r.consumer == null ? '' : r.consumer),
    String(r.category || 'UNKNOWN'),
    Number(r.connected_load) || 0,
    Number(r.units) || 0,
    Number(r.current_demand) || 0,
    Number(r.corrected == null ? r.current_demand : r.corrected) || 0,
    String(r.bill_type || ''),
    String(r.action || ''),
    Number(r.ratio) || 0,
    Number(r.edited_at) || 0
  ];
}

function toMainRow_(r, batch, updatedAt) {
  return [
    String(r.month || ''),
    String(r.consumer == null ? '' : r.consumer),
    String(r.category || 'UNKNOWN'),
    Number(r.connected_load) || 0,
    Number(r.units) || 0,
    Number(r.current_demand) || 0,
    Number(r.corrected == null ? r.current_demand : r.corrected) || 0,
    String(r.bill_type || ''),
    String(r.action || ''),
    Number(r.batch) || batch,
    String(r.timestamp || updatedAt)
  ];
}

function readLatest_() {
  var sh = SpreadsheetApp.openById(SHEET_ID).getSheetByName(HISTORY_TAB);
  if (!sh || sh.getLastRow() < 2) {
    return { ok: true, rows: [], batch: 0, updated_at: '' };
  }
  var header = sh.getRange(1, 1, 1, HEADERS.length).getValues()[0]
    .map(function (v) { return String(v).trim().toLowerCase(); });
  var values = sh.getRange(2, 1, sh.getLastRow() - 1, HEADERS.length).getValues();
  var maxBatch = 0;
  values.forEach(function (v) {
    var b = Number(v[0]) || 0;
    if (b > maxBatch) maxBatch = b;
  });
  var rows = [];
  var updatedAt = '';
  values.forEach(function (v) {
    if ((Number(v[0]) || 0) !== maxBatch) return;
    var o = {};
    HEADERS.forEach(function (h, i) { o[header[i] || h] = v[i]; });
    o.batch = maxBatch;
    o.timestamp = formatTs_(v[1]);
    rows.push(o);
    if (!updatedAt) updatedAt = o.timestamp;
  });
  return { ok: true, rows: rows, batch: maxBatch, updated_at: updatedAt };
}

function formatTs_(value) {
  if (value instanceof Date) {
    return Utilities.formatDate(value, TZ, "yyyy-MM-dd'T'HH:mm:ssXXX");
  }
  return String(value == null ? '' : value);
}

function json_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
