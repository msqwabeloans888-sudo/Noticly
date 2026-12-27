// Paste into Google Sheets > Extensions > Apps Script
const CLIENT_ID = "PASTE_YOUR_CLIENT_ID";
const HEAD = ["date","category","title","details","price","area","name","phone","email","status"];

function sheet() {
  const s = SpreadsheetApp.getActive().getSheets()[0];
  if (!s.getLastRow()) s.appendRow(HEAD);
  return s;
}
function json(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
// Public list. Email addresses are never sent to visitors.
function doGet() {
  const rows = sheet().getDataRange().getValues().slice(1);
  return json(rows.filter(r => r[9] !== "hidden").reverse().slice(0, 200)
    .map(r => ({category:r[1], title:r[2], details:r[3], price:r[4], area:r[5], name:r[6], phone:r[7]})));
}
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const d = JSON.parse(e.postData.contents);
    const res = UrlFetchApp.fetch("https://oauth2.googleapis.com/tokeninfo?id_token=" + encodeURIComponent(d.token), {muteHttpExceptions:true});
    const u = JSON.parse(res.getContentText());
    if (res.getResponseCode() !== 200 || u.aud !== CLIENT_ID || String(u.email_verified) !== "true")
      return json({ok:false, error:"Please refresh and sign in again."});

    lock.waitLock(10000);
    const s = sheet();
    const today = new Date().toDateString();
    const count = s.getDataRange().getValues().filter(r => r[8] === u.email && new Date(r[0]).toDateString() === today).length;
    if (count >= 5) return json({ok:false, error:"Limit of 5 notices a day reached."});

    // The leading apostrophe stops text being run as a spreadsheet formula
    const clean = (v, n) => { v = String(v || "").trim().slice(0, n); return /^[=+\-@]/.test(v) ? "'" + v : v; };
    const row = [new Date(), clean(d.category,20), clean(d.title,80), clean(d.details,600), clean(d.price,30),
      clean(d.area,60), clean(d.name,60), clean(d.phone,16), u.email, "live"];
    if (!row[2] || !row[3] || !row[7]) return json({ok:false, error:"Fill in all required fields."});
    s.appendRow(row);

    // Emails the account that owns this script (you)
    MailApp.sendEmail(Session.getEffectiveUser().getEmail(), "New notice: " + row[2],
      HEAD.map((h, i) => h + ": " + row[i]).join("\n"));
    return json({ok:true});
  } catch (err) {
    return json({ok:false, error:"Something went wrong. Try again."});
  } finally {
    lock.releaseLock();
  }
}
