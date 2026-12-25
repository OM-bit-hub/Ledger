/**
 * Daily Ledger — Google Apps Script Backend
 *
 * Bind this script directly to your converted Google Sheet:
 *   Open the Sheet in Google Drive -> Extensions -> Apps Script -> paste this file.
 *
 * First-time setup (run from the Apps Script Editor toolbar):
 *   1. If you created a STANDALONE script (script.google.com) instead of
 *      opening Extensions -> Apps Script inside the Sheet, set SPREADSHEET_ID
 *      below to the Sheet ID from its URL (or save it in Script Properties as
 *      LEDGER_SHEET_ID).
 *   2. Edit/call setupFirstTime() once with your chosen username & password,
 *      then restore the placeholders.
 *   3. Deploy -> New deployment -> Web app:
 *        - Execute as: Me
 *        - Who has access: Anyone
 *   4. Copy the /exec Web App URL and use it on the Daily Ledger login screen.
 *
 * SECURITY:
 *   - Never commit real passwords to GitHub.
 *   - Credentials are stored in Script Properties as salted, iterated SHA-256 hashes.
 *   - Session tokens are stored only as SHA-256 hashes (capped at 20 active devices).
 */

var START_ROW = 7;
var DEFAULT_LAST_ROW = 506; // 500 pre-built rows (7..506)
var HASH_ITERATIONS = 2000;
var MAX_ACTIVE_SESSIONS = 20;
var MAX_LOGIN_ATTEMPTS = 10;
var LOCKOUT_SECONDS = 600; // 10 minutes

// Only needed if this script is standalone (NOT opened via Extensions -> Apps Script).
// Paste the ID between /d/ and /edit in your Google Sheet URL, OR leave blank when bound.
var SPREADSHEET_ID = '';

var PROP_AUTH = 'LEDGER_AUTH_V1';
var PROP_SESSIONS = 'LEDGER_SESSIONS_V1';
var PROP_LAST_ROW = 'LEDGER_LAST_ROW_V1';
var PROP_SHEET_ID = 'LEDGER_SHEET_ID';

var CONFIG_SHEET_NAME = '_Config';
var DEFAULT_TYPES = [
  'Expense', 'Income', 'Sales', 'Purchase', 'Salary',
  'Rent', 'Utilities', 'Office Supplies', 'Travel', 'Transfer',
];
var DEFAULT_MODES = ['Cash', 'UPI', 'Bank Transfer', 'Card', 'Cheque'];
var DEFAULT_UI_SETTINGS = {
  title: "Sanjay's Daily Ledger",
  subtitle: 'Cloud register synced with Google Sheets',
  currency: 'INR',
  customCurrency: '',
  showBalanceCol: true,
};

/* =====================================================================
 * ONE-TIME SETUP & ADMIN HELPERS (Run inside Apps Script Editor)
 * ===================================================================== */

/**
 * TEMPORARY RUNNER: Put your desired username & password here, click Run ->
 * setupFirstTime, confirm "Setup complete" in the Execution Log, then DELETE
 * your password from this function so it isn't sitting in code!
 */
function setupFirstTime() {
  var username = 'CHANGE_ME_USERNAME';
  var password = 'CHANGE_ME_PASSWORD';
  if (username === 'CHANGE_ME_USERNAME' || password === 'CHANGE_ME_PASSWORD') {
    throw new Error('Edit username and password in setupFirstTime() before running it.');
  }
  setupCredentials(username, password);
  Logger.log('Credentials set! Now delete the plain password from setupFirstTime() and deploy the Web App.');
}

/**
 * Store hashed username & password in Script Properties and ensure the
 * hidden metadata columns (L:M) and _Config sheet exist.
 */
function setupCredentials(username, password) {
  var cleanUser = String(username || '').trim();
  var cleanPass = String(password || '');
  if (!cleanUser) throw new Error('Username cannot be empty.');
  if (cleanPass.length < 6) throw new Error('Password must be at least 6 characters.');

  var salt = randomHex_(16);
  var hash = hashPassword_(cleanPass, salt, HASH_ITERATIONS);
  var auth = {
    username: cleanUser,
    usernameLower: cleanUser.toLowerCase(),
    salt: salt,
    hash: hash,
    iterations: HASH_ITERATIONS,
    updatedAt: Date.now(),
  };

  var props = PropertiesService.getScriptProperties();
  props.setProperty(PROP_AUTH, JSON.stringify(auth));
  // Rotating credentials invalidates older sessions for safety.
  props.deleteProperty(PROP_SESSIONS);

  var ss = getSpreadsheet_();
  ensureSheetStructure_(ss);
  Logger.log('Daily Ledger ready for user: ' + cleanUser);
}

/**
 * Logs out all browsers/devices by deleting all active session token hashes.
 */
function revokeAllSessions() {
  PropertiesService.getScriptProperties().deleteProperty(PROP_SESSIONS);
  Logger.log('All active sessions revoked.');
}

/**
 * Quick diagnostic check you can run inside the Apps Script Editor.
 */
function testSetup() {
  var ss = getSpreadsheet_();
  var props = PropertiesService.getScriptProperties();
  var authRaw = props.getProperty(PROP_AUTH);
  var ledger = getLedgerSheet_(ss);
  Logger.log('Spreadsheet: ' + ss.getName());
  Logger.log('Ledger tab: ' + (ledger ? ledger.getName() : 'MISSING'));
  Logger.log('Summary tab: ' + (ss.getSheetByName('Summary') ? 'OK' : 'MISSING'));
  Logger.log('Lists tab: ' + (ss.getSheetByName('Lists') ? 'OK' : 'MISSING'));
  Logger.log('Config tab: ' + (ss.getSheetByName(CONFIG_SHEET_NAME) ? 'OK' : 'will be created on first save'));
  Logger.log('Credentials configured: ' + (authRaw ? 'YES (' + JSON.parse(authRaw).username + ')' : 'NO — run setupCredentials()'));
  Logger.log('Active sessions: ' + loadSessions_().length);
}

/* =====================================================================
 * WEB APP ENTRY POINTS
 * ===================================================================== */

function doGet() {
  var authConfigured = Boolean(PropertiesService.getScriptProperties().getProperty(PROP_AUTH));
  return jsonResponse_({
    ok: true,
    service: 'Daily Ledger Cloud API',
    configured: authConfigured,
  });
}

function doPost(e) {
  try {
    var rawBody = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    var req = JSON.parse(rawBody);
    var action = String(req.action || '').trim();

    if (action === 'ping') {
      return jsonResponse_({
        ok: true,
        configured: Boolean(PropertiesService.getScriptProperties().getProperty(PROP_AUTH)),
      });
    }

    if (action === 'login') {
      return handleLogin_(req);
    }

    if (action === 'logout') {
      return handleLogout_(req);
    }

    // All remaining endpoints require a valid session token.
    var session = requireSession_(req.token);
    if (!session) {
      return jsonResponse_({ ok: false, code: 'UNAUTHORIZED', error: 'Invalid or expired session. Please sign in again.' });
    }

    if (action === 'state') {
      return jsonResponse_({ ok: true, data: buildSnapshot_(session.username) });
    }

    if (action === 'replaceEntries') {
      return handleReplaceEntries_(req, session.username);
    }

    if (action === 'saveSettings') {
      return handleSaveSettings_(req, session.username);
    }

    return jsonResponse_({ ok: false, code: 'BAD_REQUEST', error: 'Unknown action: ' + action });
  } catch (err) {
    return jsonResponse_({
      ok: false,
      code: 'SERVER_ERROR',
      error: err && err.message ? String(err.message) : 'Unexpected server error.',
    });
  }
}

/* =====================================================================
 * AUTHENTICATION & SESSIONS
 * ===================================================================== */

function handleLogin_(req) {
  var props = PropertiesService.getScriptProperties();
  var authRaw = props.getProperty(PROP_AUTH);
  if (!authRaw) {
    return jsonResponse_({
      ok: false,
      code: 'NOT_CONFIGURED',
      error: 'Credentials are not set up yet. Run setupCredentials() inside Apps Script first.',
    });
  }

  var cache = CacheService.getScriptCache();
  var failKey = 'ledger_login_fails';
  var fails = parseInt(cache.get(failKey) || '0', 10) || 0;
  if (fails >= MAX_LOGIN_ATTEMPTS) {
    return jsonResponse_({
      ok: false,
      code: 'RATE_LIMITED',
      error: 'Too many failed attempts. Please wait 10 minutes and try again.',
    });
  }

  var auth = JSON.parse(authRaw);
  var userInput = String(req.username || '').trim().toLowerCase();
  var passInput = String(req.password || '');

  var userOk = safeEquals_(userInput, String(auth.usernameLower || ''));
  var computed = hashPassword_(passInput, auth.salt, Number(auth.iterations) || HASH_ITERATIONS);
  var passOk = safeEquals_(computed, String(auth.hash || ''));

  if (!userOk || !passOk) {
    cache.put(failKey, String(fails + 1), LOCKOUT_SECONDS);
    return jsonResponse_({
      ok: false,
      code: 'INVALID_CREDENTIALS',
      error: 'Incorrect username or password.',
    });
  }

  // Successful login — reset failure counter and issue a fresh token.
  cache.remove(failKey);

  var token = randomHex_(32);
  var tokenHash = sha256Hex_(token);
  var sessions = loadSessions_();
  sessions.push({
    hash: tokenHash,
    username: auth.username,
    createdAt: Date.now(),
  });
  if (sessions.length > MAX_ACTIVE_SESSIONS) {
    sessions = sessions.slice(sessions.length - MAX_ACTIVE_SESSIONS);
  }
  saveSessions_(sessions);

  var ss = getSpreadsheet_();
  ensureSheetStructure_(ss);

  return jsonResponse_({
    ok: true,
    token: token,
    username: auth.username,
    data: buildSnapshot_(auth.username),
  });
}

function handleLogout_(req) {
  var token = String(req.token || '');
  if (token) {
    var targetHash = sha256Hex_(token);
    var sessions = loadSessions_().filter(function (s) {
      return !safeEquals_(s.hash, targetHash);
    });
    saveSessions_(sessions);
  }
  return jsonResponse_({ ok: true });
}

function requireSession_(token) {
  var raw = String(token || '').trim();
  if (!raw) return null;
  var targetHash = sha256Hex_(raw);
  var sessions = loadSessions_();
  for (var i = 0; i < sessions.length; i++) {
    if (safeEquals_(sessions[i].hash, targetHash)) {
      return sessions[i];
    }
  }
  return null;
}

function loadSessions_() {
  var raw = PropertiesService.getScriptProperties().getProperty(PROP_SESSIONS);
  if (!raw) return [];
  try {
    var arr = JSON.parse(raw);
    return Array.isArray(arr) ? arr : [];
  } catch (e) {
    return [];
  }
}

function saveSessions_(sessions) {
  PropertiesService.getScriptProperties().setProperty(PROP_SESSIONS, JSON.stringify(sessions));
}

/* =====================================================================
 * DATA OPERATIONS (LOCKED FOR CONCURRENCY SAFETY)
 * ===================================================================== */

function handleReplaceEntries_(req, username) {
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var rawEntries = Array.isArray(req.entries) ? req.entries : [];
    var ss = getSpreadsheet_();
    ensureSheetStructure_(ss);
    var ledger = getLedgerSheet_(ss);
    var tz = ss.getSpreadsheetTimeZone() || 'Asia/Kolkata';

    var normalized = normalizeEntries_(rawEntries, tz);
    var neededRows = normalized.length;
    var lastRow = ensureRowCapacity_(ss, ledger, neededRows);

    var existingMaxRows = Math.max(lastRow - START_ROW + 1, 1);
    var clearCount = Math.max(existingMaxRows, neededRows);

    // Clear ONLY input columns B:J (cols 2..10) and hidden metadata L:M (cols 12..13).
    // Formula columns A (Sr. No.) and K (Balance) are NEVER cleared!
    ledger.getRange(START_ROW, 2, clearCount, 9).clearContent();
    ledger.getRange(START_ROW, 12, clearCount, 2).clearContent();

    if (normalized.length > 0) {
      var inputRows = [];
      var metaRows = [];
      for (var i = 0; i < normalized.length; i++) {
        var entry = normalized[i];
        inputRows.push([
          isoToSheetDate_(entry.date),
          entry.particular,
          entry.type,
          entry.payee,
          entry.debit > 0 ? entry.debit : '',
          entry.credit > 0 ? entry.credit : '',
          entry.receipt,
          entry.paymentMode,
          entry.remark,
        ]);
        metaRows.push([entry.id, entry.createdAt]);
      }

      var dataRange = ledger.getRange(START_ROW, 2, inputRows.length, 9);
      dataRange.setValues(inputRows);
      // Format Date (DD/MM/YYYY) and Rupee amounts (₹) cleanly.
      ledger.getRange(START_ROW, 2, inputRows.length, 1).setNumberFormat('dd/mm/yyyy');
      ledger.getRange(START_ROW, 6, inputRows.length, 2).setNumberFormat('₹#,##0.00;-₹#,##0.00;"-"');
      ledger.getRange(START_ROW, 11, inputRows.length, 1).setNumberFormat('₹#,##0.00;-₹#,##0.00;"-"');
      ledger.getRange(START_ROW, 12, metaRows.length, 2).setValues(metaRows);
    }
    ledger.getRange('A4').setNumberFormat('₹#,##0.00;-₹#,##0.00;"-"');
    ledger.getRange('C4:F4').setNumberFormat('₹#,##0.00;-₹#,##0.00;"-"');

    SpreadsheetApp.flush();
    return jsonResponse_({ ok: true, data: buildSnapshot_(username) });
  } finally {
    lock.releaseLock();
  }
}

function handleSaveSettings_(req, username) {
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var input = req.settings || {};
    var ss = getSpreadsheet_();
    ensureSheetStructure_(ss);
    var ledger = getLedgerSheet_(ss);

    // 1. UI settings in hidden _Config sheet
    var currentUi = readUiSettings_(ss);
    var nextUi = {
      title: String(input.title != null ? input.title : currentUi.title).trim() || DEFAULT_UI_SETTINGS.title,
      subtitle: String(input.subtitle != null ? input.subtitle : currentUi.subtitle).trim() || DEFAULT_UI_SETTINGS.subtitle,
      currency: String(input.currency != null ? input.currency : currentUi.currency).trim() || 'INR',
      customCurrency: String(input.customCurrency != null ? input.customCurrency : currentUi.customCurrency).trim(),
      showBalanceCol: input.showBalanceCol != null ? Boolean(input.showBalanceCol) : currentUi.showBalanceCol,
    };
    writeUiSettings_(ss, nextUi);

    // 2. Opening balance -> Daily Ledger!A4
    if (input.openingBalance != null) {
      ledger.getRange('A4').setValue(roundSigned_(input.openingBalance)).setNumberFormat('₹#,##0.00;-₹#,##0.00;"-"');
    }

    // 3. Report year -> Summary!B3
    var summary = ss.getSheetByName('Summary');
    if (summary && input.reportYear != null) {
      var yr = parseInt(input.reportYear, 10);
      if (yr >= 1990 && yr <= 2100) {
        summary.getRange('B3').setValue(yr);
      }
    }

    // 4. Dropdown Lists -> Lists!A2:A25 and Lists!B2:B15
    var lists = ss.getSheetByName('Lists');
    if (lists) {
      if (Array.isArray(input.defaultTypes)) {
        var types = cleanStringList_(input.defaultTypes, 24);
        if (types.length > 0) {
          lists.getRange(2, 1, 24, 1).clearContent();
          lists.getRange(2, 1, types.length, 1).setValues(types.map(function (t) { return [t]; }));
        }
      }
      if (Array.isArray(input.defaultModes)) {
        var modes = cleanStringList_(input.defaultModes, 14);
        if (modes.length > 0) {
          lists.getRange(2, 2, 14, 1).clearContent();
          lists.getRange(2, 2, modes.length, 1).setValues(modes.map(function (m) { return [m]; }));
        }
      }
    }

    SpreadsheetApp.flush();
    return jsonResponse_({ ok: true, data: buildSnapshot_(username) });
  } finally {
    lock.releaseLock();
  }
}

/* =====================================================================
 * SNAPSHOT & SHEET HELPERS
 * ===================================================================== */

function buildSnapshot_(username) {
  var ss = getSpreadsheet_();
  ensureSheetStructure_(ss);
  var ledger = getLedgerSheet_(ss);
  var tz = ss.getSpreadsheetTimeZone() || 'Asia/Kolkata';

  var openingBalance = roundSigned_(ledger.getRange('A4').getValue());
  var lastRow = getCapacityLastRow_(ledger);
  var rowCount = Math.max(lastRow - START_ROW + 1, 0);

  var entries = [];
  if (rowCount > 0) {
    // Read B..M (cols 2..13) in one batch call.
    var values = ledger.getRange(START_ROW, 2, rowCount, 12).getValues();
    var baseTs = Date.now();
    for (var i = 0; i < values.length; i++) {
      var r = values[i];
      var dateIso = sheetValToIso_(r[0], tz);
      var particular = String(r[1] || '').trim();
      var txType = String(r[2] || '').trim();
      var payee = String(r[3] || '').trim();
      var debit = roundMoney_(r[4]);
      var credit = roundMoney_(r[5]);
      var receipt = String(r[6] || '').trim();
      var paymentMode = String(r[7] || '').trim();
      var remark = String(r[8] || '').trim();
      // r[9] is col K (Balance formula) — skipped on read
      var id = String(r[10] || '').trim();
      var createdAt = Number(r[11]) || (baseTs + i);

      if (!dateIso && !particular && !txType && !payee && debit === 0 && credit === 0 && !receipt && !paymentMode && !remark) {
        continue;
      }

      entries.push({
        id: id || ('gs_' + Utilities.getUuid()),
        date: dateIso || todayIso_(tz),
        particular: particular,
        type: txType,
        payee: payee,
        debit: debit,
        credit: credit,
        receipt: receipt,
        paymentMode: paymentMode,
        remark: remark,
        createdAt: createdAt,
      });
    }
  }

  var ui = readUiSettings_(ss);
  var summary = ss.getSheetByName('Summary');
  var reportYear = new Date().getFullYear();
  if (summary) {
    var yr = parseInt(summary.getRange('B3').getValue(), 10);
    if (yr >= 1990 && yr <= 2100) reportYear = yr;
  }

  var types = [];
  var modes = [];
  var lists = ss.getSheetByName('Lists');
  if (lists) {
    var listVals = lists.getRange(2, 1, 24, 2).getValues();
    for (var j = 0; j < listVals.length; j++) {
      var t = String(listVals[j][0] || '').trim();
      var m = String(listVals[j][1] || '').trim();
      if (t) types.push(t);
      if (m && j < 14) modes.push(m);
    }
  }
  if (types.length === 0) types = DEFAULT_TYPES.slice();
  if (modes.length === 0) modes = DEFAULT_MODES.slice();

  return {
    mode: 'cloud',
    sheetName: ss.getName(),
    sheetUrl: ss.getUrl(),
    username: username || '',
    lastSaved: Utilities.formatDate(new Date(), tz, 'HH:mm:ss'),
    settings: {
      title: ui.title,
      subtitle: ui.subtitle,
      currency: ui.currency,
      customCurrency: ui.customCurrency,
      showBalanceCol: ui.showBalanceCol,
      openingBalance: openingBalance,
      defaultTypes: types,
      defaultModes: modes,
      reportYear: reportYear,
    },
    entries: entries,
  };
}

function getSpreadsheet_() {
  var active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) return active;
  var id = String(SPREADSHEET_ID || PropertiesService.getScriptProperties().getProperty(PROP_SHEET_ID) || '').trim();
  if (!id) {
    throw new Error(
      'No spreadsheet linked. Either paste this script inside your Google Sheet (Extensions -> Apps Script), ' +
      'or set SPREADSHEET_ID at the top of Code.gs to your Google Sheet ID.'
    );
  }
  return SpreadsheetApp.openById(id);
}

function getLedgerSheet_(ss) {
  return ss.getSheetByName('Daily Ledger') || ss.getSheets()[0];
}

function ensureSheetStructure_(ss) {
  var ledger = getLedgerSheet_(ss);
  if (ledger.getMaxColumns() < 13) {
    ledger.insertColumnsAfter(ledger.getMaxColumns(), 13 - ledger.getMaxColumns());
  }
  var idHeader = String(ledger.getRange('L6').getValue() || '').trim();
  if (!idHeader) {
    ledger.getRange('L6:M6').setValues([['_entry_id', '_created_at']]);
  }
  // Keep metadata columns L:M hidden so the register stays clean.
  try {
    ledger.hideColumns(12, 2);
  } catch (e) {
    // Ignore if already hidden
  }

  var cfg = ss.getSheetByName(CONFIG_SHEET_NAME);
  if (!cfg) {
    cfg = ss.insertSheet(CONFIG_SHEET_NAME);
    cfg.getRange('A1:B1').setValues([['key', 'value']]);
    try {
      cfg.hideSheet();
    } catch (e) {
      // Ignore if unable to hide
    }
    writeUiSettings_(ss, DEFAULT_UI_SETTINGS);
  }
}

function readUiSettings_(ss) {
  var cfg = ss.getSheetByName(CONFIG_SHEET_NAME);
  var out = {
    title: DEFAULT_UI_SETTINGS.title,
    subtitle: DEFAULT_UI_SETTINGS.subtitle,
    currency: DEFAULT_UI_SETTINGS.currency,
    customCurrency: DEFAULT_UI_SETTINGS.customCurrency,
    showBalanceCol: DEFAULT_UI_SETTINGS.showBalanceCol,
  };
  if (!cfg) return out;
  var last = cfg.getLastRow();
  if (last < 2) return out;
  var rows = cfg.getRange(2, 1, last - 1, 2).getValues();
  for (var i = 0; i < rows.length; i++) {
    var k = String(rows[i][0] || '').trim();
    var v = rows[i][1];
    if (k === 'title' && v !== '') out.title = String(v);
    if (k === 'subtitle' && v !== '') out.subtitle = String(v);
    if (k === 'currency' && v !== '') out.currency = String(v);
    if (k === 'customCurrency') out.customCurrency = String(v || '');
    if (k === 'showBalanceCol') out.showBalanceCol = String(v).toLowerCase() !== 'false';
  }
  return out;
}

function writeUiSettings_(ss, settings) {
  var cfg = ss.getSheetByName(CONFIG_SHEET_NAME);
  if (!cfg) return;
  cfg.clearContents();
  cfg.getRange(1, 1, 6, 2).setValues([
    ['key', 'value'],
    ['title', settings.title],
    ['subtitle', settings.subtitle],
    ['currency', settings.currency],
    ['customCurrency', settings.customCurrency],
    ['showBalanceCol', settings.showBalanceCol ? 'true' : 'false'],
  ]);
}

function getCapacityLastRow_(ledger) {
  var stored = parseInt(PropertiesService.getScriptProperties().getProperty(PROP_LAST_ROW) || '0', 10) || 0;
  return Math.max(DEFAULT_LAST_ROW, stored, ledger.getLastRow());
}

/**
 * If entries exceed the current formula range (default row 506), append rows,
 * copy Sr. No. (A) & Balance (K) formulas and dropdown validations, and bump
 * the upper row bound in the top summary bar and Summary sheet formulas.
 */
function ensureRowCapacity_(ss, ledger, neededEntries) {
  var currentLast = getCapacityLastRow_(ledger);
  var requiredLast = START_ROW + Math.max(neededEntries, 1) - 1;
  if (requiredLast <= currentLast) return currentLast;

  var newLast = Math.ceil(requiredLast / 100) * 100;
  var maxRows = ledger.getMaxRows();
  if (newLast > maxRows) {
    ledger.insertRowsAfter(maxRows, newLast - maxRows);
  }

  var addCount = newLast - currentLast;
  // Copy formula & formatting template from currentLast for A..K
  ledger.getRange(currentLast, 1, 1, 1).copyTo(ledger.getRange(currentLast + 1, 1, addCount, 1));
  ledger.getRange(currentLast, 11, 1, 1).copyTo(ledger.getRange(currentLast + 1, 11, addCount, 1));
  // Copy data validations for D, H, I
  ledger.getRange(currentLast, 4, 1, 1).copyTo(ledger.getRange(currentLast + 1, 4, addCount, 1), SpreadsheetApp.CopyPasteType.PASTE_DATA_VALIDATION, false);
  ledger.getRange(currentLast, 8, 1, 2).copyTo(ledger.getRange(currentLast + 1, 8, addCount, 2), SpreadsheetApp.CopyPasteType.PASTE_DATA_VALIDATION, false);

  // Update formula upper bound (e.g., $506 -> $606) in header KPIs and Summary tab.
  bumpRangeBound_(ledger.getRange('A4:K4'), currentLast, newLast);
  var summary = ss.getSheetByName('Summary');
  if (summary) {
    bumpRangeBound_(summary.getDataRange(), currentLast, newLast);
  }

  PropertiesService.getScriptProperties().setProperty(PROP_LAST_ROW, String(newLast));
  return newLast;
}

function bumpRangeBound_(range, oldLast, newLast) {
  var formulas = range.getFormulas();
  var re = new RegExp('(\\$?)' + String(oldLast) + '\\b', 'g');
  var changed = false;
  for (var r = 0; r < formulas.length; r++) {
    for (var c = 0; c < formulas[r].length; c++) {
      var f = formulas[r][c];
      if (!f) continue;
      var updated = f.replace(re, '$1' + String(newLast));
      if (updated !== f) {
        formulas[r][c] = updated;
        changed = true;
      }
    }
  }
  if (changed) {
    for (var r2 = 0; r2 < formulas.length; r2++) {
      for (var c2 = 0; c2 < formulas[r2].length; c2++) {
        if (formulas[r2][c2]) {
          range.getCell(r2 + 1, c2 + 1).setFormula(formulas[r2][c2]);
        }
      }
    }
  }
}

/* =====================================================================
 * NORMALIZATION & CRYPTO UTILITIES
 * ===================================================================== */

function normalizeEntries_(rawEntries, tz) {
  var baseTs = Date.now();
  var out = [];
  for (var i = 0; i < rawEntries.length; i++) {
    var raw = rawEntries[i] || {};
    var dateIso = sheetValToIso_(raw.date, tz) || todayIso_(tz);
    out.push({
      id: String(raw.id || Utilities.getUuid()).trim(),
      date: dateIso,
      particular: String(raw.particular || '').trim(),
      type: String(raw.type || '').trim(),
      payee: String(raw.payee || '').trim(),
      debit: Math.max(0, roundMoney_(raw.debit)),
      credit: Math.max(0, roundMoney_(raw.credit)),
      receipt: String(raw.receipt || '').trim(),
      paymentMode: String(raw.paymentMode || '').trim(),
      remark: String(raw.remark || '').trim(),
      createdAt: Number(raw.createdAt) || (baseTs + i),
    });
  }
  out.sort(function (a, b) {
    if (a.date !== b.date) return a.date < b.date ? -1 : 1;
    return a.createdAt - b.createdAt;
  });
  return out;
}

function cleanStringList_(arr, maxItems) {
  var seen = {};
  var out = [];
  for (var i = 0; i < arr.length && out.length < maxItems; i++) {
    var v = String(arr[i] || '').trim();
    if (!v) continue;
    var key = v.toLowerCase();
    if (!seen[key]) {
      seen[key] = true;
      out.push(v);
    }
  }
  return out;
}

function roundMoney_(val) {
  var n = parseFloat(String(val == null ? '' : val).replace(/,/g, ''));
  if (!isFinite(n)) return 0;
  return Math.round(n * 100) / 100;
}

function roundSigned_(val) {
  return roundMoney_(val);
}

function todayIso_(tz) {
  return Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
}

function sheetValToIso_(val, tz) {
  if (val == null || val === '') return '';
  if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, tz, 'yyyy-MM-dd');
  }
  var s = String(val).trim();
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
  if (/^\d{4}-\d{2}-\d{2}T/.test(s)) return s.slice(0, 10);
  var dmy = /^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})$/.exec(s);
  if (dmy) {
    return dmy[3] + '-' + ('0' + dmy[2]).slice(-2) + '-' + ('0' + dmy[1]).slice(-2);
  }
  return '';
}

function isoToSheetDate_(iso) {
  var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(iso || ''));
  if (!m) return iso;
  // Use noon local time to prevent timezone/DST midnight shifts.
  return new Date(parseInt(m[1], 10), parseInt(m[2], 10) - 1, parseInt(m[3], 10), 12, 0, 0);
}

function sha256Hex_(text) {
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(text), Utilities.Charset.UTF_8);
  var out = '';
  for (var i = 0; i < bytes.length; i++) {
    var v = bytes[i] < 0 ? bytes[i] + 256 : bytes[i];
    out += (v < 16 ? '0' : '') + v.toString(16);
  }
  return out;
}

function hashPassword_(password, salt, iterations) {
  var rounds = Math.max(100, Number(iterations) || HASH_ITERATIONS);
  var h = salt + ':' + password;
  for (var i = 0; i < rounds; i++) {
    h = sha256Hex_(salt + ':' + h + ':' + i);
  }
  return h;
}

function randomHex_(numBytes) {
  var chunks = [];
  for (var i = 0; i < Math.ceil(numBytes / 8); i++) {
    chunks.push(Utilities.getUuid().replace(/-/g, ''));
  }
  return chunks.join('').slice(0, numBytes * 2);
}

function safeEquals_(a, b) {
  var sa = String(a || '');
  var sb = String(b || '');
  var len = Math.max(sa.length, sb.length);
  var diff = sa.length ^ sb.length;
  for (var i = 0; i < len; i++) {
    diff |= (sa.charCodeAt(i) || 0) ^ (sb.charCodeAt(i) || 0);
  }
  return diff === 0;
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
