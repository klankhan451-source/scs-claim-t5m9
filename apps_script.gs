/*
 * ============================================================
 *  Songlap Scissor Skills Studio Pro — License API (Google Apps Script)
 *  v2 — adds the automatic "claim" action for WarriorPlus buyers.
 *  (Logic copied unchanged from the proven Handwriting Workbook
 *  Studio Pro license API; only names/prefixes differ.)
 * ============================================================
 *  SETUP (done once, by hand):
 *  1. Create a Google Sheet named "SCS Licenses — Songlap". Rename its first tab to "Codes".
 *  2. Import license/scs_codes.csv into that tab (File > Import >
 *     Upload > Replace current sheet), so the columns are:
 *       A: code | B: status | C: name | D: first_used | E: last_used
 *     with the header row: code,status,name,first_used,last_used
 *  3. In the Sheet: Extensions > Apps Script. Delete any sample
 *     code and paste this whole file in as Code.gs.
 *  4. Deploy > New deployment > Web app:
 *       - Execute as: Me
 *       - Who has access: Anyone
 *     Copy the Web app URL and paste it into the studio app as the value
 *     of LICENSE_API_URL (app/app.js, top of file), and into
 *     the claim page (license/claim/index.html) as API_URL.
 *  5. After ANY change to this script, deploy a NEW version
 *     (Deploy > Manage deployments > edit > New version), or the
 *     live endpoint keeps running the old code. Editing the
 *     existing deployment (rather than making a new one) keeps
 *     the Web app URL the same.
 *
 *  HOW LICENSING WORKS:
 *  - Each buyer gets ONE code from the Codes tab (status UNUSED).
 *  - First use: the buyer's name is written onto the code's row,
 *    status becomes ACTIVE, first_used/last_used are stamped.
 *  - Later uses: the name typed must match the stored name
 *    (case-insensitive) or the code is rejected — one code can
 *    only ever work under its first buyer's name.
 *  - Codes with status TEST never activate; they always succeed
 *    (for our own testing) and are logged as "test_ok".
 *  - Every activation / login / rejection is appended to the
 *    "Log" tab (created automatically): timestamp,name,code,result.
 *
 *  THE "CLAIM" ACTION (v2 — automatic code delivery):
 *  - After a WarriorPlus purchase, the buyer lands on our claim
 *    page, which POSTs: { "action": "claim", "sale_id": "...",
 *    "name": "...", "email": "..." } to this same endpoint.
 *  - The claim uses two extra Codes columns, created
 *    automatically the first time a claim arrives (existing
 *    license logic only ever reads columns A–E, so this is safe):
 *       F: email   | G: sale_id
 *    with the headers "email" and "sale_id" in F1 / G1.
 *  - IDEMPOTENT: if a row already has this sale_id in column G,
 *    that row's code is returned again ({ ok: true, already:
 *    true }) — a buyer re-opening their delivery link always
 *    sees the SAME code, never a second one.
 *  - Otherwise the FIRST row (top-down, sheet order) whose
 *    status is UNUSED is assigned: status ACTIVE, name,
 *    first_used/last_used stamped, email in F, sale_id in G,
 *    and a "claimed" row is appended to the Log tab.
 *  - If no UNUSED row remains, the claim fails with
 *    { ok: false, error: "no_codes_left" }.
 *  - A code handed out by claim is already ACTIVE under the
 *    buyer's name, so their first sign-in at the tool is a
 *    normal name-matched "login".
 *
 *  RESETTING A CODE (e.g. a refund, or a buyer who typed the
 *  wrong name on first use): in the Codes tab, set that row's
 *  status back to UNUSED and clear columns B–G values other
 *  than the code itself — i.e. clear the name, first_used,
 *  last_used, email and sale_id cells. The next person to use
 *  or claim it registers fresh.
 * ============================================================
 */

var CODES_SHEET_NAME = 'Codes';
var LOG_SHEET_NAME = 'Log';

/** Health check — open the Web app URL in a browser to test. */
function doGet(e) {
  return ContentService.createTextOutput('Scissor Skills Studio Pro License API is running.');
}

/**
 * Entry point. Two kinds of POST are handled, both under the
 * same script lock:
 *  - License check (the tool):  { "name": "...", "code": "..." }
 *  - Claim (the delivery page): { "action": "claim",
 *      "sale_id": "...", "name": "...", "email": "..." }
 * (The callers send the JSON as a plain-text body to keep the
 * request simple for Apps Script; e.postData.contents still
 * holds the JSON string.)
 * Always returns JSON: { ok: true, ... } /
 * { ok: false, error: "<code>" }.
 */
function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    // Serialize requests so two simultaneous first uses of the
    // same code cannot both activate it — and two simultaneous
    // claims cannot be handed the same UNUSED code.
    lock.waitLock(30000);
    var body = parseBody_(e);
    if (body.action === 'claim') {
      return handleClaim_(body);
    }
    return handleLicenseCheck_(e);
  } catch (err) {
    return jsonResponse_({ ok: false, error: 'server_error' });
  } finally {
    try { lock.releaseLock(); } catch (ignore) { /* not held */ }
  }
}

function handleLicenseCheck_(e) {
  var body = {};
  if (e && e.postData && e.postData.contents) {
    try { body = JSON.parse(e.postData.contents); } catch (err) { body = {}; }
  }
  var name = normalizeName_(body.name);
  var code = normalizeCode_(body.code);
  if (!name || !code) {
    return jsonResponse_({ ok: false, error: 'missing_fields' });
  }

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(CODES_SHEET_NAME);
  if (!sheet) {
    return jsonResponse_({ ok: false, error: 'server_error' });
  }

  // Efficient lookup even with ~5,000 codes: read the code column
  // ONCE into memory, find the row there, then read just that row.
  // (No cell-by-cell sheet reads.)
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    return jsonResponse_({ ok: false, error: 'invalid_code' });
  }
  var codeColumn = sheet.getRange(1, 1, lastRow, 1).getValues();
  var sheetRow = -1; // 1-based row number in the sheet
  for (var i = 1; i < codeColumn.length; i++) {
    if (normalizeCode_(codeColumn[i][0]) === code) { sheetRow = i + 1; break; }
  }
  if (sheetRow === -1) {
    return jsonResponse_({ ok: false, error: 'invalid_code' });
  }

  var rowValues = sheet.getRange(sheetRow, 1, 1, 5).getValues()[0];
  var status = String(rowValues[1] || '').trim().toUpperCase();
  var storedName = normalizeName_(rowValues[2]);
  var nowIso = new Date().toISOString();
  var log = getLogSheet_(ss);

  if (status === 'TEST') {
    appendLog_(log, nowIso, name, code, 'test_ok');
    return jsonResponse_({ ok: true, test: true });
  }

  if (status === 'UNUSED') {
    // Columns: A code, B status, C name, D first_used, E last_used
    sheet.getRange(sheetRow, 2).setValue('ACTIVE');
    sheet.getRange(sheetRow, 3).setValue(name);
    sheet.getRange(sheetRow, 4).setValue(nowIso);
    sheet.getRange(sheetRow, 5).setValue(nowIso);
    appendLog_(log, nowIso, name, code, 'activated');
    return jsonResponse_({ ok: true });
  }

  if (status === 'ACTIVE') {
    if (storedName.toLowerCase() === name.toLowerCase()) {
      sheet.getRange(sheetRow, 5).setValue(nowIso);
      appendLog_(log, nowIso, name, code, 'login');
      return jsonResponse_({ ok: true });
    }
    appendLog_(log, nowIso, name, code, 'rejected_other_name');
    return jsonResponse_({ ok: false, error: 'code_registered_to_another_name' });
  }

  // Unknown status value in the sheet — treat the code as unusable.
  return jsonResponse_({ ok: false, error: 'invalid_code' });
}

/**
 * Claim handler. Expects the parsed body:
 *   { "action": "claim", "sale_id": "...", "name": "...",
 *     "email": "..." }
 * Assigns the first UNUSED code to this sale, or returns the
 * code already assigned to this sale_id (idempotent).
 * Returns JSON: { ok: true, code, name } /
 * { ok: true, code, name, already: true } /
 * { ok: false, error: "missing_fields" | "no_codes_left" }.
 */
function handleClaim_(body) {
  var saleId = String(body.sale_id == null ? '' : body.sale_id).trim();
  var name = normalizeName_(body.name);
  var email = String(body.email == null ? '' : body.email).trim().toLowerCase();
  if (!saleId || !name) {
    return jsonResponse_({ ok: false, error: 'missing_fields' });
  }

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(CODES_SHEET_NAME);
  if (!sheet) {
    return jsonResponse_({ ok: false, error: 'server_error' });
  }

  // The claim feature keeps the buyer's email and the WarriorPlus
  // sale id in two extra columns. Create their headers on first
  // use. (License logic above only reads columns A–E.)
  if (!String(sheet.getRange(1, 6).getValue() || '').trim()) {
    sheet.getRange(1, 6).setValue('email');
  }
  if (!String(sheet.getRange(1, 7).getValue() || '').trim()) {
    sheet.getRange(1, 7).setValue('sale_id');
  }

  var lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    return jsonResponse_({ ok: false, error: 'no_codes_left' });
  }

  // One bulk read of columns A–G, then everything happens in
  // memory — same approach as the license check's column read.
  // Column indexes in each row array: 0 code, 1 status, 2 name,
  // 3 first_used, 4 last_used, 5 email, 6 sale_id.
  var rows = sheet.getRange(1, 1, lastRow, 7).getValues();

  // Idempotency: a sale that already claimed gets its own code
  // back — never a second code.
  for (var i = 1; i < rows.length; i++) {
    if (String(rows[i][6] == null ? '' : rows[i][6]).trim() === saleId) {
      return jsonResponse_({
        ok: true,
        code: String(rows[i][0] || '').trim(),
        name: normalizeName_(rows[i][2]),
        already: true
      });
    }
  }

  // First UNUSED row, top-down in sheet order (TEST rows are
  // never handed out: their status is TEST, not UNUSED).
  var sheetRow = -1; // 1-based row number in the sheet
  for (var j = 1; j < rows.length; j++) {
    if (String(rows[j][1] || '').trim().toUpperCase() === 'UNUSED') {
      sheetRow = j + 1;
      break;
    }
  }
  if (sheetRow === -1) {
    return jsonResponse_({ ok: false, error: 'no_codes_left' });
  }

  var code = String(rows[sheetRow - 1][0] || '').trim();
  var nowIso = new Date().toISOString();
  // Columns B–G in one write: status, name, first_used,
  // last_used, email, sale_id.
  sheet.getRange(sheetRow, 2, 1, 6).setValues([[
    'ACTIVE', name, nowIso, nowIso, email, saleId
  ]]);
  appendLog_(getLogSheet_(ss), nowIso, name, code, 'claimed');
  return jsonResponse_({ ok: true, code: code, name: name });
}

/* ---------- helpers ---------- */

function parseBody_(e) {
  if (e && e.postData && e.postData.contents) {
    try { return JSON.parse(e.postData.contents); } catch (err) { return {}; }
  }
  return {};
}

function normalizeName_(name) {
  return String(name == null ? '' : name).trim().replace(/\s+/g, ' ');
}

function normalizeCode_(code) {
  return String(code == null ? '' : code).trim().toUpperCase();
}

function getLogSheet_(ss) {
  var log = ss.getSheetByName(LOG_SHEET_NAME);
  if (!log) {
    log = ss.insertSheet(LOG_SHEET_NAME);
    log.appendRow(['timestamp', 'name', 'code', 'result']);
  }
  return log;
}

function appendLog_(logSheet, timestampIso, name, code, result) {
  logSheet.appendRow([timestampIso, name, code, result]);
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
