/**
 * Site Visit Board — backend (same Google Sheet as the Lead CRM).
 * Saves visits in a separate "SiteVisits" tab. The CRM "Leads" tab is not touched.
 *
 * PIN: set it in Apps Script > Project Settings > Script Properties:
 *   Property: VISITS_PIN   Value: your PIN (e.g. 4826)
 * The PIN is NOT written in this file because this repo is public.
 *
 * Code.gs sends requests with app=visits here; everything else stays with the CRM.
 */
const VISITS_SHEET = "SiteVisits";
const VISITS_HEADERS = ["id","date","time","name","phone","place","note","addedBy","done","created"];

function visitsJson_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function visitsPinOk_(pin) {
  const real = PropertiesService.getScriptProperties().getProperty("VISITS_PIN");
  if (!real) return false;
  return String(pin || "").trim() === String(real).trim();
}

function visitsSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(VISITS_SHEET);
  if (!sh) sh = ss.insertSheet(VISITS_SHEET);
  if (sh.getLastRow() === 0) {
    // Plain text, so dates, times and phone numbers are kept exactly as typed
    sh.getRange(1, 1, sh.getMaxRows(), VISITS_HEADERS.length).setNumberFormat("@");
    sh.appendRow(VISITS_HEADERS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, VISITS_HEADERS.length).setFontWeight("bold");
  }
  return sh;
}

function visitsCell_(v, h) {
  if (v instanceof Date) {
    const tz = Session.getScriptTimeZone();
    return Utilities.formatDate(v, tz, h === "time" ? "HH:mm" : "yyyy-MM-dd");
  }
  if (h === "done") return v === true || String(v).toLowerCase() === "true";
  if (h === "created") return Number(v) || 0;
  return v == null ? "" : String(v);
}

function visitsGet_(e) {
  if (!visitsPinOk_(e.parameter.pin)) return visitsJson_({ ok: false, error: "pin" });
  const rows = visitsSheet_().getDataRange().getValues();
  const visits = [];
  for (let i = 1; i < rows.length; i++) {
    if (!rows[i][0]) continue;
    const o = {};
    VISITS_HEADERS.forEach((h, j) => { o[h] = visitsCell_(rows[i][j], h); });
    visits.push(o);
  }
  return visitsJson_({ ok: true, visits });
}

function visitsPost_(body) {
  if (!visitsPinOk_(body.pin)) return visitsJson_({ ok: false, error: "pin" });
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = visitsSheet_();
    const v = body.visit || {};
    const data = sh.getDataRange().getValues();
    let rowIndex = -1;
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === String(v.id)) { rowIndex = i + 1; break; }
    }
    const row = VISITS_HEADERS.map(h => v[h] == null ? "" : String(v[h]).slice(0, 500));
    if (body.action === "add" || (body.action === "update" && rowIndex === -1)) {
      if (!v.id || !v.name || !v.phone || !/^\d{4}-\d\d-\d\d$/.test(String(v.date))) {
        return visitsJson_({ ok: false, error: "missing" });
      }
      const r = sh.getLastRow() + 1;
      sh.getRange(r, 1, 1, VISITS_HEADERS.length).setNumberFormat("@").setValues([row]);
    } else if (body.action === "update") {
      sh.getRange(rowIndex, 1, 1, VISITS_HEADERS.length).setNumberFormat("@").setValues([row]);
    } else if (body.action === "delete" && rowIndex > -1) {
      sh.deleteRow(rowIndex);
    }
    return visitsJson_({ ok: true });
  } catch (err) {
    return visitsJson_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}
