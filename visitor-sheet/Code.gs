/**
 * giribenna.com visitor log  (v2: time on site + what each visitor explored)
 * Paste this into Extensions > Apps Script of the "giribenna.com Visitors" sheet.
 * To update an existing deployment and keep the same URL:
 *   Deploy > Manage deployments > pencil (Edit) > Version: New version > Deploy.
 *
 * One row per visit (page load). The welcome card and the "time" beacon the site
 * sends when the visitor leaves both carry a Session ID, so they land on the same row.
 */
const SHEET_NAME = 'Visitors';
const FIELDS = ['name', 'designation', 'company', 'linkedin', 'location', 'device', 'referrer', 'theme', 'skipped', 'vid'];
// Column numbers (A = 1)
const COL_SID = 12, COL_SECS = 13, COL_TIME = 14, COL_SECTIONS = 15, COL_CASES = 16, COL_ACTIONS = 17;
const HEADERS = ['Timestamp', 'Name', 'Designation', 'Company', 'LinkedIn', 'Location (approx.)', 'Device', 'Referrer', 'Theme', 'Skipped',
  'Visitor ID', 'Session ID', 'Time on site (s)', 'Time on site', 'Sections viewed', 'Case studies opened', 'Actions'];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.tryLock(10000);
  try {
    let d = {};
    try { d = JSON.parse((e && e.postData && e.postData.contents) || '{}'); } catch (err) { d = {}; }
    const clean = (v, max) => {
      v = String(v == null ? '' : v).replace(/[\r\n\t]+/g, ' ').trim().slice(0, max || 200);
      return /^[=+\-@]/.test(v) ? "'" + v : v; // stop formulas being injected into the sheet
    };
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];
    if (sh.getRange(1, COL_SID).getValue() !== 'Session ID') sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);

    const sid = clean(d.sid, 40);
    const row = sid ? findRow(sh, sid) : 0;

    if (d.type === 'time') {
      const secs = Math.max(0, Math.min(86400, Math.round(Number(d.seconds) || 0)));
      let r = row;
      if (!r) {
        // No welcome-card row for this visit: a returning visitor, or someone who left before answering.
        const skipped = d.visit === 'returning' ? 'returning' : 'no answer';
        const base = Object.assign({}, d, { skipped: skipped });
        sh.appendRow([new Date()].concat(FIELDS.map(k => clean(base[k]))).concat([sid]));
        r = sh.getLastRow();
      } else if ((Number(sh.getRange(r, COL_SECS).getValue()) || 0) > secs) {
        return ok(); // an older, shorter beacon arrived late
      }
      sh.getRange(r, COL_SECS, 1, 5).setValues([[secs, secs / 86400, clean(d.sections, 500), clean(d.cases, 500), clean(d.actions, 500)]]);
      sh.getRange(r, COL_TIME).setNumberFormat('[h]:mm:ss');
      return ok();
    }

    // Welcome card (filled or skipped)
    const vals = FIELDS.map(k => clean(d[k]));
    if (row) sh.getRange(row, 2, 1, FIELDS.length).setValues([vals]);
    else sh.appendRow([new Date()].concat(vals).concat([sid]));
    return ok();
  } finally {
    lock.releaseLock();
  }
}

function findRow(sh, sid) {
  const last = sh.getLastRow();
  if (last < 2) return 0;
  const hit = sh.getRange(2, COL_SID, last - 1, 1).createTextFinder(sid).matchEntireCell(true).findNext();
  return hit ? hit.getRow() : 0;
}

function ok() {
  return ContentService.createTextOutput(JSON.stringify({ ok: true })).setMimeType(ContentService.MimeType.JSON);
}

// Opening the URL in a browser just confirms it is live.
function doGet() {
  return ContentService.createTextOutput('Visitor log is live (v2).');
}
