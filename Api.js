/**
 * JSON API for the externally hosted front end (GitHub Pages, docs/index.html).
 * The page POSTs  {action, ...args}  as text/plain (avoids CORS preflight)
 * and gets back   {ok: true, data}  or  {ok: false, error}.
 */

function doPost(e) {
  var out;
  try {
    var req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (!isLicensed_()) throw new Error('User not registered with 4 Byte Solutions. Contact: +9194610096522 for support');
    out = { ok: true, data: routeApi_(req) };
  } catch (err) {
    out = { ok: false, error: err && err.message ? err.message : String(err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function routeApi_(req) {
  switch (req.action) {
    case 'getNames':
      return apiGetNames_();
    case 'processForm':
      return processForm(req.form);
    default:
      throw new Error('Unknown action');
  }
}

function apiGetNames_() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Master");
  var values = sheet.getRange("A2:A").getValues();
  var names = [];
  for (var i = 0; i < values.length; i++) {
    if (values[i][0]) names.push(values[i][0]);
  }
  return names;
}

// Same licence check as doGet, cached for 6 hours to keep requests fast
function isLicensed_() {
  var cache = CacheService.getScriptCache();
  if (cache.get('licensed') === '1') return true;
  var ls = SpreadsheetApp.openById("1Pv9tmSugGwznA_V6WFUNGkgktGdnp3XDe1cYLSb7OUs").getSheetByName("Lifetime");
  var ids = ls.getRange(2, 1, ls.getLastRow(), 1).getValues().map(function (r) { return r[0]; });
  var ok = ids.indexOf(ScriptApp.getScriptId()) !== -1;
  if (ok) cache.put('licensed', '1', 21600);
  return ok;
}
