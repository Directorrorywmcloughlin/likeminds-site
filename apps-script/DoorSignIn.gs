// Like Minds door sign-in. Apps Script project "Like Minds Sign In".
// Saves to the sheet "Like Minds data Nov 26". Deployed as a web app: Execute as Me, access Anyone.
// 1. Still serves the original form (Index.html) for the old QR code.
// 2. JSON API for likeminds.ae/door.html:
//    GET  ?action=lookup&email=...   -> { ok, known, first }   (never returns anything but the first name)
//    POST { action:"signin", ... }   -> { ok, first, returning }

const SHEET_ID = "1oIkG6pVm6xYxi2Qtz2OGPISA0QBLueUyPbmNcP4MdaY";
const HEADERS = ["Timestamp","Event","First name","Last name","Email","Phone","DOB","Nationality","Mailing list","Signed in with"];

function sheet_() { return SpreadsheetApp.openById(SHEET_ID).getSheets()[0]; }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function clean_(v) { return String(v == null ? "" : v).slice(0, 120).replace(/^[=+\-@]/, "'$&"); }
function normEmail_(v) { return String(v || "").trim().toLowerCase(); }

// Latest row for this email, or null.
function findGuest_(sheet, email) {
  email = normEmail_(email);
  if (!email || sheet.getLastRow() < 2) return null;
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 9).getValues();
  for (let i = rows.length - 1; i >= 0; i--) {
    if (normEmail_(rows[i][4]) === email && String(rows[i][2]).trim()) return rows[i];
  }
  return null;
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.action === "lookup") {
    try {
      const g = findGuest_(sheet_(), p.email);
      return json_({ ok: true, known: !!g, first: g ? String(g[2]) : "" });
    } catch (err) { return json_({ ok: false }); }
  }
  const t = HtmlService.createTemplateFromFile("Index");
  t.eventName = p.event || "";
  return t.evaluate()
    .setTitle("Like Minds Sign In")
    .addMetaTag("viewport", "width=device-width, initial-scale=1")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function doPost(e) {
  try {
    const d = JSON.parse((e.postData && e.postData.contents) || "{}");
    if (d.website) return json_({ ok: false });            // spam trap
    const email = normEmail_(d.email);
    if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) return json_({ ok: false, error: "email" });
    const lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      const sheet = sheet_();
      if (sheet.getRange(1, 10).getValue() !== HEADERS[9]) sheet.getRange(1, 10).setValue(HEADERS[9]).setFontWeight("bold");
      const prev = findGuest_(sheet, email);
      const has = k => String(d[k] || "").trim();
      const full = has("first") && has("last") && has("phone") && has("dob") && has("nationality");
      if (!full && !prev) return json_({ ok: false, error: "details" });
      const pick = (k, i) => full ? clean_(d[k]) : prev[i];
      let dob = full ? clean_(d.dob) : prev[6];
      if (dob instanceof Date) dob = Utilities.formatDate(dob, "Asia/Dubai", "yyyy-MM-dd");
      const row = [new Date(), clean_(d.event || "Like Minds Night"), pick("first", 2), pick("last", 3), email,
        pick("phone", 5), dob, pick("nationality", 7), full ? clean_(d.optin) : prev[8], clean_(d.via || "form")];
      sheet.appendRow(row);
      return json_({ ok: true, first: String(row[2]), returning: !!prev });
    } finally { lock.releaseLock(); }
  } catch (err) { return json_({ ok: false, error: "server" }); }
}

// Used by the original embedded form (Index.html).
function saveSignin(d) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = sheet_();
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(HEADERS);
      sheet.setFrozenRows(1);
      sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight("bold");
    }
    sheet.appendRow([new Date(), clean_(d.event), clean_(d.first), clean_(d.last), clean_(d.email),
      clean_(d.phone), clean_(d.dob), clean_(d.nationality), clean_(d.optin), "form"]);
    return true;
  } finally { lock.releaseLock(); }
}
