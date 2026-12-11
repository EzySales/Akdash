/**
 * Ad Leads API for the akdash6 "Ad Leads" page.
 *
 * Put this script in the "Owner Leads" Google Sheet (Extensions > Apps Script),
 * set a PIN (Project Settings > Script Properties > PIN), then
 * Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone).
 * Paste the /exec URL into ads.html (ADS_SCRIPT_URL).
 *
 * Meta keeps adding new leads to SHEET_NAME. This script only reads those
 * columns and writes to 4 extra columns it adds on the right:
 * Follow Status, Notes, Next Follow-up, Last Update.
 */
const SHEET_NAME = 'Sheet2';
const EXTRA = ['Follow Status', 'Notes', 'Next Follow-up', 'Last Update'];

function pinSet_() {
  return !!String(PropertiesService.getScriptProperties().getProperty('PIN') || '').trim();
}

function pinOk_(pin) {
  const p = String(PropertiesService.getScriptProperties().getProperty('PIN') || '').trim();
  return !!p && String(pin || '').trim() === p;
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function sheet_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET_NAME);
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

const PAGE_URL = 'https://akdash6.netlify.app/';

function doGet(e) {
  // Opened directly in a browser (no PIN in the link): send to the new Ad Leads page.
  if (e.parameter.pin === undefined) {
    return HtmlService.createHtmlOutput(
      '<meta name="viewport" content="width=device-width,initial-scale=1">' +
      '<div style="font-family:system-ui,sans-serif;text-align:center;margin-top:30vh">' +
      '<p style="color:#5A6272">Opening Ad Leads…</p>' +
      '<a href="' + PAGE_URL + '" target="_top" style="display:inline-block;background:#FF7A45;color:#fff;' +
      'padding:14px 26px;border-radius:12px;font-weight:700;text-decoration:none;font-size:17px">Open Ad Leads</a></div>' +
      '<script>try{window.top.location.href="' + PAGE_URL + '"}catch(_){}</script>'
    ).setTitle('Ad Leads').setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }
  if (!pinSet_()) return json_({ error: 'nopin' });
  if (!pinOk_(e.parameter.pin)) return json_({ error: 'pin' });
  const { sh, head, ix } = sheet_();
  const n = sh.getLastRow();
  if (n < 2) return json_({ leads: [] });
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
  return json_({ leads: leads });
}

function doPost(e) {
  const b = JSON.parse(e.postData.contents || '{}');
  if (!pinOk_(b.pin)) return json_({ error: 'pin' });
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
