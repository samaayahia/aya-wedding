 /**
 * RSVP backend for the wedding invitation.
 * Keeps two tabs in the Google Sheet it is attached to:
 *   "Coming"      - guests who will come
 *   "Not coming"  - guests who can't come
 * A guest who answers again (same name, any capitals/extra spaces) is moved to the
 * tab of their new answer, so nobody appears in both lists.
 *
 * SETUP (done once, from the Google account that will OWN the sheet; share the sheet with the bride as Editor afterwards):
 *  1. Go to sheets.google.com and create a blank spreadsheet, e.g. "Wedding RSVP".
 *  2. Menu: Extensions > Apps Script. Delete the sample code and paste this whole file. Save.
 *  3. Click Deploy > New deployment. Click the gear > "Web app".
 *       Execute as:      Me
 *       Who has access:  Anyone
 *     Click Deploy and allow the permissions it asks for
 *     ("Advanced" > "Go to ... (unsafe)" is normal for your own script).
 *  4. Copy the "Web app URL" (it ends with /exec) and send it to whoever maintains the website.
 *     It goes into index.html in place of PASTE_WEB_APP_URL_HERE.
 *  5. If you ever change this script, use Deploy > Manage deployments > edit > New version.
 */

var TABS = { coming: "Coming", not_coming: "Not coming" };

function doPost(e) {
  var name = String((e.parameter && e.parameter.name) || "").replace(/\s+/g, " ").trim().slice(0, 80);
  var status = e.parameter && e.parameter.status;
  if (!name || !TABS[status]) return reply({ ok: false });

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var key = name.toLowerCase();
    var other = status === "coming" ? "not_coming" : "coming";
    var target = getTab(ss, TABS[status]);

    removeName(getTab(ss, TABS[other]), key);

    // a leading apostrophe stops names like "=SUM(...)" from being treated as formulas
    var safe = /^[=+\-@]/.test(name) ? "'" + name : name;
    var row = findRow(target, key);
    if (row) {
      target.getRange(row, 2).setValue(new Date());
    } else {
      target.appendRow([safe, new Date()]);
    }
  } finally {
    lock.releaseLock();
  }
  return reply({ ok: true });
}

function doGet() {
  return reply({ ok: true, info: "RSVP endpoint is running" });
}

function getTab(ss, title) {
  var sh = ss.getSheetByName(title);
  if (!sh) {
    sh = ss.insertSheet(title);
    sh.getRange("A1:B1").setValues([["Name", "Last updated"]]).setFontWeight("bold");
    sh.getRange("D1:D2").setValues([["Total"], ["=COUNTA(A2:A)"]]);
    sh.getRange("D1").setFontWeight("bold");
    sh.setColumnWidth(1, 260);
    sh.setColumnWidth(2, 170);
    sh.setFrozenRows(1);
  }
  return sh;
}

function findRow(sh, key) {
  var last = sh.getLastRow();
  if (last < 2) return 0;
  var names = sh.getRange(2, 1, last - 1, 1).getValues();
  for (var i = 0; i < names.length; i++) {
    if (norm(names[i][0]) === key) return i + 2;
  }
  return 0;
}

function removeName(sh, key) {
  var last = sh.getLastRow();
  if (last < 2) return;
  var names = sh.getRange(2, 1, last - 1, 1).getValues();
  for (var i = names.length - 1; i >= 0; i--) {
    if (norm(names[i][0]) === key) sh.deleteRow(i + 2);
  }
}

function norm(v) {
  return String(v).replace(/\s+/g, " ").trim().toLowerCase();
}

function reply(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
