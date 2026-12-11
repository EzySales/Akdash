/**
 * Ad Leads API for the akdash6 "Ad Leads" page.
 *
 * Put this script in the "Owner Leads" Google Sheet (Extensions > Apps Script),
 * Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone).
 * Paste the /exec URL into ads.html (ADS_SCRIPT_URL).
 *
 * Meta keeps adding new leads to SHEET_NAME. This script only reads those
 * columns and writes to 4 extra columns it adds on the right:
 * Follow Status, Notes, Next Follow-up, Last Update.
 */
const SHEET_ID = '1osvsRvHZxM55SWPLCI19dwkVTn6ot_rOHmLNSITkyTI'; // Owner Leads
const SHEET_NAME = 'Sheet2';
const EXTRA = ['Follow Status', 'Notes', 'Next Follow-up', 'Last Update'];

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function sheet_() {
  const sh = SpreadsheetApp.openById(SHEET_ID).getSheetByName(SHEET_NAME);
  if (!sh) throw new Error('Tab "' + SHEET_NAME + '" not found');
  const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(h => String(h).trim());
  EXTRA.forEach(h => {
    if (head.indexOf(h) < 0) { head.push(h); sh.getRange(1, head.length).setValue(h); }
  });
  const ix = {};
  head.forEach((h, i) => { ix[h] = i; });
  return { sh, head, ix };
}

function str_(v) {
  if (v instanceof Date) return v.toISOString();
  return String(v == null ? '' : v).trim();
}

function day_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return str_(v).slice(0, 10);
}

function keyOf_(r, ix) {
  const id = ix.id != null ? str_(r[ix.id]) : '';
  if (id) return id;
  return str_(r[ix.phone_number]) + '|' + str_(r[ix.full_name]);
}

function doGet(e) {
  try { return doGet_(e); } catch (err) { return json_({ error: String(err && err.message || err) }); }
}

function doGet_(e) {
  const { sh, head, ix } = sheet_();
  const n = sh.getLastRow();
  if (n < 2) return json_({ v: 3, leads: [] });
  const rows = sh.getRange(2, 1, n - 1, head.length).getValues();
  const byKey = {}, leads = [];
  rows.forEach(r => {
    const name = str_(r[ix.full_name]);
    if (!name || name.indexOf('<test lead') === 0) return;
    const L = {
      key: keyOf_(r, ix),
      created: str_(r[ix.created_time]),
      name: name,
      phone: str_(r[ix.phone_number]).replace(/^p:/, ''),
      platform: str_(r[ix.platform]),
      type: str_(r[ix.jenis_rumah]),
      area: str_(r[ix.lokasi]),
      ad: ix.ad_name != null ? str_(r[ix.ad_name]) : '',
      priority: ix.Priority != null ? str_(r[ix.Priority]) : '',
      status: str_(r[ix['Follow Status']]),
      notes: str_(r[ix.Notes]),
      next: day_(r[ix['Next Follow-up']]),
      updated: str_(r[ix['Last Update']])
    };
    const old = byKey[L.key];
    if (!old) { byKey[L.key] = L; leads.push(L); }
    else if (!old.status && L.status) Object.assign(old, { status: L.status, notes: L.notes, next: L.next, updated: L.updated });
  });
  return json_({ v: 3, leads: leads });
}

function doPost(e) {
  try { return doPost_(e); } catch (err) { return json_({ error: String(err && err.message || err) }); }
}

function doPost_(e) {
  const b = JSON.parse(e.postData.contents || '{}');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const { sh, head, ix } = sheet_();
    const n = sh.getLastRow();
    const rows = sh.getRange(2, 1, n - 1, head.length).getValues();
    const now = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
    let hit = 0;
    rows.forEach((r, i) => {
      if (keyOf_(r, ix) !== b.key) return;
      const row = i + 2;
      sh.getRange(row, ix['Follow Status'] + 1).setValue(b.status || '');
      sh.getRange(row, ix.Notes + 1).setValue(b.notes || '');
      const nx = sh.getRange(row, ix['Next Follow-up'] + 1);
      nx.setNumberFormat('@'); nx.setValue(b.next || '');
      sh.getRange(row, ix['Last Update'] + 1).setValue(now);
      hit++;
    });
    return json_(hit ? { ok: true, updated: now } : { error: 'not found' });
  } finally {
    lock.releaseLock();
  }
}
