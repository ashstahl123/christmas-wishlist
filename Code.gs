/**
 * Wish list claims backend.
 * @OnlyCurrentDoc  (this script can only open the spreadsheet it is bound to)
 *
 * Claims tab: Item ID | Item | Bought by | When | Token
 * Items tab:  Item ID | Item name   (only these ids can be claimed)
 *
 * GET  -> {"ok":true,"taken":["id1","id2"]}   (ids only, never names or tokens)
 * POST (text/plain JSON body) {action:"claim"|"unclaim", id, token, name}
 */

var CLAIMS = 'Claims';
var ITEMS = 'Items';
var ID_RE = /^[a-z0-9][a-z0-9-]{0,63}$/;
var TOKEN_RE = /^[A-Za-z0-9_-]{16,128}$/;

function doGet() {
  try {
    return json_({ ok: true, taken: takenIds_() });
  } catch (err) {
    return json_({ ok: false, error: 'server' });
  }
}

function doPost(e) {
  var body;
  try {
    body = JSON.parse((e && e.postData && e.postData.contents) || '');
  } catch (err) {
    return json_({ ok: false, error: 'bad_json' });
  }
  if (!body || typeof body !== 'object') return json_({ ok: false, error: 'bad_json' });

  var action = body.action;
  var id = typeof body.id === 'string' ? body.id.trim() : '';
  var token = typeof body.token === 'string' ? body.token : '';
  var name = typeof body.name === 'string' ? cleanName_(body.name) : '';

  if (action !== 'claim' && action !== 'unclaim') return json_({ ok: false, error: 'bad_action' });
  if (!ID_RE.test(id)) return json_({ ok: false, error: 'unknown_item' });
  if (!TOKEN_RE.test(token)) return json_({ ok: false, error: 'bad_token' });

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return json_({ ok: false, error: 'busy' });
  try {
    var itemName = itemName_(id);
    if (itemName === null) return json_({ ok: false, error: 'unknown_item' });

    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CLAIMS);
    var row = findClaimRow_(sheet, id);

    if (action === 'claim') {
      if (row) return json_({ ok: false, error: 'taken', taken: takenIds_() });
      var next = sheet.getLastRow() + 1;
      var target = sheet.getRange(next, 1, 1, 5);
      target.setNumberFormat('@');
      target.setValues([[id, defuse_(itemName), name, new Date().toISOString(), token]]);
      return json_({ ok: true, taken: takenIds_() });
    }

    // unclaim
    if (!row) return json_({ ok: false, error: 'not_taken', taken: takenIds_() });
    var savedToken = String(sheet.getRange(row, 5).getValue());
    if (savedToken !== token) return json_({ ok: false, error: 'wrong_token', taken: takenIds_() });
    sheet.deleteRow(row);
    return json_({ ok: true, taken: takenIds_() });
  } catch (err) {
    return json_({ ok: false, error: 'server' });
  } finally {
    lock.releaseLock();
  }
}

function takenIds_() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CLAIMS);
  var last = sheet.getLastRow();
  if (last < 2) return [];
  return sheet.getRange(2, 1, last - 1, 1).getValues()
    .map(function (r) { return String(r[0]).trim(); })
    .filter(function (v) { return v !== ''; });
}

function findClaimRow_(sheet, id) {
  var last = sheet.getLastRow();
  if (last < 2) return 0;
  var ids = sheet.getRange(2, 1, last - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) {
    if (String(ids[i][0]).trim() === id) return i + 2;
  }
  return 0;
}

function itemName_(id) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ITEMS);
  var last = sheet.getLastRow();
  if (last < 2) return null;
  var rows = sheet.getRange(2, 1, last - 1, 2).getValues();
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i][0]).trim() === id) return String(rows[i][1]);
  }
  return null;
}

function cleanName_(s) {
  s = s.replace(/[\u0000-\u001F\u007F]/g, ' ').trim().slice(0, 60);
  return defuse_(s);
}

// Stop text like "=HYPERLINK(...)" from being treated as a formula.
function defuse_(s) {
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
