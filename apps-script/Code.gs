/**
 * SIG – claim assignment backend for the snapshot comparison page.
 *
 * Paste this into the Google Sheet: Extensions → Apps Script → Code.gs.
 * 1. Run `setup` once (authorize when asked). It creates any of these tabs that are missing:
 *      People                    – one name per row in column A (edit freely).
 *      ClaimIDPeopleAssignments  – one row per (snapshot, ClaimID) with who it is assigned to.
 * 2. Deploy → New deployment → type "Web app":
 *      Execute as: Me      Who has access: Anyone
 *    Copy the Web app URL into SCRIPT_URL on the page.
 *
 * The page reads People and Assignments directly from the (link-viewable) sheet and
 * calls this web app only to change assignments.
 */

const PEOPLE_SHEET = 'People';
const ASSIGN_SHEET = 'ClaimIDPeopleAssignments';
const ASSIGN_HEADERS = ['snapshot', 'ClaimID', 'BU', 'Status', 'balance', 'Assigned to', 'Assigned at'];
const DEFAULT_PEOPLE = ['Pratik', 'Pam', 'Poonam', 'Ramesh', 'Phoby'];

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let people = ss.getSheetByName(PEOPLE_SHEET);
  if (!people) {
    people = ss.insertSheet(PEOPLE_SHEET);
    people.getRange(1, 1, DEFAULT_PEOPLE.length, 1).setValues(DEFAULT_PEOPLE.map(n => [n]));
  }
  assignSheet_();
}

function assignSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(ASSIGN_SHEET) || ss.insertSheet(ASSIGN_SHEET);
  if (String(sh.getRange(1, 1, 1, 1).getValues()[0][0]) !== ASSIGN_HEADERS[0]) {
    if (sh.getLastRow() > 0) sh.insertRowBefore(1);
    sh.getRange(1, 1, 1, ASSIGN_HEADERS.length).setValues([ASSIGN_HEADERS]);
    sh.setFrozenRows(1);
    sh.getRange('A:B').setNumberFormat('@'); // keep snapshot / ClaimID as text
  }
  return sh;
}

function readAssignments_(sh) {
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, ASSIGN_HEADERS.length).getValues()
    .filter(r => r[0] !== '' && r[1] !== '')
    .map(r => r.map(String));
}

function writeAssignments_(sh, rows) {
  const last = sh.getLastRow();
  if (last >= 2) sh.getRange(2, 1, last - 1, ASSIGN_HEADERS.length).clearContent();
  if (rows.length) sh.getRange(2, 1, rows.length, ASSIGN_HEADERS.length).setValues(rows);
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function toResult_(rows) {
  return rows.map(r => ({ snapshot: r[0], id: r[1], person: r[5] }));
}

/** GET: health check + current assignments. */
function doGet() {
  return json_({ ok: true, assignments: toResult_(readAssignments_(assignSheet_())) });
}

/**
 * POST body (sent as text/plain JSON):
 *   { action: "assign",   snapshot, person, items: [{ id, bu, status, balance }] }
 *   { action: "unassign", snapshot, ids: [id, ...] }
 *   { action: "clearAll" }
 * Assigning a claim that already has an owner overwrites it.
 */
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const req = JSON.parse(e.postData.contents || '{}');
    const sh = assignSheet_();
    let rows = readAssignments_(sh);
    const key = (snap, id) => snap + '\u0001' + id;
    const now = new Date().toISOString();

    if (req.action === 'assign') {
      const person = String(req.person || '').trim();
      if (!person) throw new Error('person is required');
      const snap = String(req.snapshot);
      const index = new Map(rows.map((r, i) => [key(r[0], r[1]), i]));
      (req.items || []).forEach(it => {
        const row = [snap, String(it.id), String(it.bu || ''), String(it.status || ''), String(it.balance ?? ''), person, now];
        const i = index.get(key(snap, row[1]));
        if (i === undefined) { index.set(key(snap, row[1]), rows.length); rows.push(row); }
        else rows[i] = row;
      });
    } else if (req.action === 'unassign') {
      const snap = String(req.snapshot);
      const drop = new Set((req.ids || []).map(id => key(snap, String(id))));
      rows = rows.filter(r => !drop.has(key(r[0], r[1])));
    } else if (req.action === 'clearAll') {
      rows = [];
    } else {
      throw new Error('unknown action: ' + req.action);
    }

    rows.sort((a, b) => a[0].localeCompare(b[0], undefined, { numeric: true }) ||
      a[5].localeCompare(b[5]) || a[1].localeCompare(b[1], undefined, { numeric: true }));
    writeAssignments_(sh, rows);
    return json_({ ok: true, assignments: toResult_(rows) });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  } finally {
    lock.releaseLock();
  }
}
