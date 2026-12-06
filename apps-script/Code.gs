/**
 * Wishes and shared photos for the "Hello, little one" countdown page.
 *
 * Lives in the Apps Script project "Wishes for Baby - website" and is deployed
 * as a web app (Execute as: Me, Who has access: Anyone).
 *
 * Sheet "Wishes for Baby":
 *   Wishes tab: Time | Name | Wish | Show
 *   Photos tab: Time | Name | Message | Photo | File ID | Width | Height | Show
 * Photos are saved in the Drive folder "Wishes for Baby - Photos".
 * To hide anything from the page, untick its "Show" box (or delete the row).
 */

const SPREADSHEET_ID = "15tmW-w-XUPzLltQFu6yBEXsPfBpkYEOePXLtqOpklrc";   // "Wishes for Baby"
const WISHES_TAB = "Wishes";
const PHOTOS_TAB = "Photos";
const PHOTO_FOLDER_NAME = "Wishes for Baby - Photos";
const PHOTOS_NEED_APPROVAL = false;   // true = new photos stay hidden until you tick "Show"
const MAX_RETURN = 150;               // newest items sent to the page
const MAX_WISHES_PER_MINUTE = 30;     // simple flood guards for the whole site
const MAX_PHOTOS_PER_MINUTE = 10;
const MAX_PHOTO_BYTES = 5 * 1024 * 1024;

function tab_(name, headers, wideCol) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(headers);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, headers.length).setFontWeight("bold");
    sh.setColumnWidth(wideCol, 420);
  }
  return sh;
}
const wishesTab_ = () => tab_(WISHES_TAB, ["Time", "Name", "Wish", "Show"], 3);
const photosTab_ = () => tab_(PHOTOS_TAB, ["Time", "Name", "Message", "Photo", "File ID", "Width", "Height", "Show"], 3);

function folder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty("PHOTO_FOLDER_ID");
  if (id) {
    try { return DriveApp.getFolderById(id); } catch (err) {}
  }
  const folder = DriveApp.createFolder(PHOTO_FOLDER_NAME);
  props.setProperty("PHOTO_FOLDER_ID", folder.getId());
  return folder;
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

const shown_ = v => v !== false && String(v).toUpperCase() !== "FALSE";

function underLimit_(kind, max) {
  const cache = CacheService.getScriptCache();
  const key = kind + Math.floor(Date.now() / 60000);
  const count = Number(cache.get(key) || 0);
  if (count >= max) return false;
  cache.put(key, String(count + 1), 120);
  return true;
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

// Run once from the editor to create the tabs and folder and approve access
function setup() {
  wishesTab_();
  photosTab_();
  folder_();
}

// GET → visible wishes and photos, newest first
function doGet() {
  const wsh = wishesTab_();
  const wn = wsh.getLastRow() - 1;
  const wishes = wn < 1 ? [] : wsh.getRange(2, 1, wn, 4).getValues()
    .filter(r => r[2] !== "" && shown_(r[3]))
    .map(r => ({ name: String(r[1]), text: String(r[2]) }))
    .reverse().slice(0, MAX_RETURN);

  const psh = photosTab_();
  const pn = psh.getLastRow() - 1;
  const photos = pn < 1 ? [] : psh.getRange(2, 1, pn, 8).getValues()
    .filter(r => r[4] !== "" && shown_(r[7]))
    .map(r => ({ id: String(r[4]), name: String(r[1]), text: String(r[2]), w: Number(r[5]) || 0, h: Number(r[6]) || 0 }))
    .reverse().slice(0, MAX_RETURN);

  return json_({ wishes: wishes, photos: photos });
}

// POST {name, text} → wish row;  POST {type:"photo", name, text, image:"data:image/jpeg;base64,…", w, h} → photo
function doPost(e) {
  let data = {};
  try { data = JSON.parse(e.postData.contents); } catch (err) {}
  if (data.website) return json_({ ok: true });   // bots fill the hidden field
  return data.type === "photo" ? addPhoto_(data) : addWish_(data);
}

function addWish_(data) {
  const name = clean_(data.name, 30);
  const text = clean_(data.text, 140);
  if (!name || !text) return json_({ ok: false, error: "missing" });
  if (!underLimit_("w", MAX_WISHES_PER_MINUTE)) return json_({ ok: false, error: "busy" });
  withLock_(() => {
    const sh = wishesTab_();
    sh.appendRow([new Date(), name, text, true]);
    sh.getRange(sh.getLastRow(), 4).insertCheckboxes();
  });
  return json_({ ok: true });
}

function addPhoto_(data) {
  const name = clean_(data.name, 30);
  const text = clean_(data.text, 140);
  const m = /^data:image\/(jpeg|png|webp);base64,([A-Za-z0-9+/=]+)$/.exec(String(data.image || ""));
  if (!name || !m) return json_({ ok: false, error: "missing" });
  const bytes = Utilities.base64Decode(m[2]);
  if (bytes.length > MAX_PHOTO_BYTES) return json_({ ok: false, error: "too-big" });
  if (!underLimit_("p", MAX_PHOTOS_PER_MINUTE)) return json_({ ok: false, error: "busy" });

  const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HHmmss");
  const safeName = name.replace(/[^\w .-]/g, "").slice(0, 30) || "friend";
  const ext = m[1] === "jpeg" ? "jpg" : m[1];
  const file = folder_().createFile(Utilities.newBlob(bytes, "image/" + m[1], stamp + " - " + safeName + "." + ext));
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  file.setDescription(text);

  const w = Math.max(0, Math.min(10000, Math.round(Number(data.w) || 0)));
  const h = Math.max(0, Math.min(10000, Math.round(Number(data.h) || 0)));
  withLock_(() => {
    const sh = photosTab_();
    sh.appendRow([new Date(), name, text, file.getUrl(), file.getId(), w, h, !PHOTOS_NEED_APPROVAL]);
    sh.getRange(sh.getLastRow(), 8).insertCheckboxes();
  });
  return json_({ ok: true, id: file.getId(), pending: PHOTOS_NEED_APPROVAL });
}
