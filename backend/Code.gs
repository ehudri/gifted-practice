/**
 * @OnlyCurrentDoc
 * (The line above limits this script's permission to the one spreadsheet it is attached to.)
 *
 * Results store for the gifted-test practice app.
 * Bound to a Google Sheet. The app sends each answer here, and reads all answers back when it opens.
 * Deploy: Extensions > Apps Script > Deploy > New deployment > Web app,
 *         Execute as: Me, Who has access: Anyone.
 */
var TAB = 'תשובות';
var HEAD = ['מזהה', 'זמן (מספר)', 'תאריך ושעה', 'ילד', 'תרגול', 'מצב תרגול', 'שאלה', 'תחום', 'סוג שאלה', 'קושי',
            'נכון בניסיון ראשון', 'נפתרה', 'ניסיונות', 'רמז', 'זמן תגובה (מילישניות)'];

function tab_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(TAB) || ss.insertSheet(TAB);
  if (sh.getLastRow() === 0) { sh.appendRow(HEAD); sh.setFrozenRows(1); }
  return sh;
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

// Keep cell text short, and never let it be read as a formula.
function text_(v) {
  v = (v === null || v === undefined) ? '' : String(v).slice(0, 200);
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}

function doGet() {
  var sh = tab_(), n = sh.getLastRow();
  var rows = n > 1 ? sh.getRange(2, 1, n - 1, HEAD.length).getValues() : [];
  rows.forEach(function (r) { r[2] = ''; });          // the readable date is for people; the app uses column B
  return json_({ ok: true, rows: rows });
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    var body = JSON.parse(e.postData.contents);
    var rows = (body.rows || []).slice(0, 500);
    var sh = tab_(), n = sh.getLastRow(), have = {}, out = [];
    if (n > 1) sh.getRange(2, 1, n - 1, 1).getValues().forEach(function (r) { have[r[0]] = 1; });
    rows.forEach(function (r) {
      if (!r || !r.id || have[r.id]) return;            // the same answer sent twice is stored once
      have[r.id] = 1;
      var ts = Number(r.ts) || 0;
      out.push([text_(r.id), ts, new Date(ts), text_(r.child), text_(r.s), text_(r.mode), text_(r.qid),
                text_(r.domain), text_(r.subtype), Number(r.d) || '', !!r.ok, !!r.solved,
                Number(r.tries) || 0, !!r.hint, Number(r.ms) || 0]);
    });
    if (out.length) sh.getRange(sh.getLastRow() + 1, 1, out.length, HEAD.length).setValues(out);
    return json_({ ok: true, added: out.length });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (e2) {}
  }
}
