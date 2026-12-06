/**
 * Wishes for the "Hello, little one" countdown page.
 *
 * Paste this whole file into a new Apps Script project (script.new), set
 * SPREADSHEET_ID to your sheet's ID, then Deploy → New deployment → Web app (Execute as: Me, Who has access: Anyone).
 *
 * Every wish lands as a row in the "Wishes" tab: Time | Name | Wish | Show.
 * To hide a wish from the page, untick its "Show" box (or delete the row).
 */

const SPREADSHEET_ID = "15tmW-w-XUPzLltQFu6yBEXsPfBpkYEOePXLtqOpklrc";   // "Wishes for Baby"
const SHEET_NAME = "Wishes";
const MAX_RETURN = 150;     // newest wishes sent to the page
const MAX_PER_MINUTE = 30;  // simple flood guard for the whole site

function sheet_() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(["Time", "Name", "Wish", "Show"]);
    sh.setFrozenRows(1);
    sh.getRange("A1:D1").setFontWeight("bold");
    sh.setColumnWidth(3, 420);
  }
  return sh;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// Collapse whitespace, cap the length, and stop text being read as a formula
function clean_(value, max) {
  const s = String(value || "").replace(/\s+/g, " ").trim().slice(0, max);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

// Run once from the editor to create the Wishes tab and approve access
function setup() {
  sheet_();
}

// GET → the visible wishes, newest first
function doGet() {
  const sh = sheet_();
  const n = sh.getLastRow() - 1;
  if (n < 1) return json_({ wishes: [] });
  const rows = sh.getRange(2, 1, n, 4).getValues();
  const wishes = rows
    .filter(r => r[2] !== "" && r[3] !== false && String(r[3]).toUpperCase() !== "FALSE")
    .map(r => ({ name: String(r[1]), text: String(r[2]) }))
    .reverse()
    .slice(0, MAX_RETURN);
  return json_({ wishes: wishes });
}

// POST {name, text} → adds a row
function doPost(e) {
  let data = {};
  try { data = JSON.parse(e.postData.contents); } catch (err) {}
  if (data.website) return json_({ ok: true });   // bots fill the hidden field

  const name = clean_(data.name, 30);
  const text = clean_(data.text, 140);
  if (!name || !text) return json_({ ok: false, error: "missing" });

  const cache = CacheService.getScriptCache();
  const key = "n" + Math.floor(Date.now() / 60000);
  const count = Number(cache.get(key) || 0);
  if (count >= MAX_PER_MINUTE) return json_({ ok: false, error: "busy" });
  cache.put(key, String(count + 1), 120);

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = sheet_();
    sh.appendRow([new Date(), name, text, true]);
    sh.getRange(sh.getLastRow(), 4).insertCheckboxes();
  } finally {
    lock.releaseLock();
  }
  return json_({ ok: true });
}
