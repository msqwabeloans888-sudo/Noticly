// Paste into Google Sheets > Extensions > Apps Script
const CLIENT_ID = "382799919862-6k2f23g71oru58dn73gqfrlv5hp1fjn6.apps.googleusercontent.com";
const HEAD = ["date","category","title","details","price","area","name","phone","email","status"];
const DAYS = 30;

function sheet() {
  const s = SpreadsheetApp.getActive().getSheets()[0];
  if (!s.getLastRow()) s.appendRow(HEAD);
  return s;
}
function json(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function mail(subject, body, options) {
  MailApp.sendEmail(Session.getEffectiveUser().getEmail(), subject, body, options || {});
}
// Only live notices from the last 30 days are public
function doGet(e) {
  const q = (e && e.parameter) || {};
  if (q.id) return onePhoto(Number(q.id), Number(q.n));
  const oldest = Date.now() - DAYS * 86400000;
  const rows = sheet().getDataRange().getValues().slice(1);
  return json(rows.filter(r => String(r[9]).trim().toLowerCase() === "live" && new Date(r[0]).getTime() > oldest)
    .reverse().slice(0, 100)
    .map(r => ({id:new Date(r[0]).getTime(), category:r[1], title:r[2], details:r[3], price:r[4], area:r[5], name:r[6], phone:r[7], thumbs:r[10] ? JSON.parse(r[10]) : []})));
}

// Large photo of one approved notice (columns L to N)
function onePhoto(id, n) {
  const r = sheet().getDataRange().getValues().slice(1)
    .find(r => new Date(r[0]).getTime() === id && String(r[9]).trim().toLowerCase() === "live");
  return json({photo: r && [0,1,2].indexOf(n) >= 0 ? r[11 + n] || "" : ""});
}
function isPhoto(v, max) {
  return typeof v === "string" && v.length <= max && /^data:image\/jpeg;base64,[A-Za-z0-9+\/=]+$/.test(v);
}
function report(d) {
  const cache = CacheService.getScriptCache();
  const n = Number(cache.get("reports") || 0);
  if (n >= 20) return json({ok:false, error:"Too many reports right now. Try again later."});
  const r = sheet().getDataRange().getValues().slice(1).find(r => new Date(r[0]).getTime() === d.id);
  if (!r) return json({ok:false, error:"Notice not found."});
  cache.put("reports", String(n + 1), 21600);
  mail("REPORTED notice: " + r[2], "Reason: " + String(d.reason).slice(0, 300) + "\nPosted by: " + r[8] +
    "\nTo remove it, change its status to hidden in your Sheet.");
  return json({ok:true});
}
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const d = JSON.parse(e.postData.contents);
    lock.waitLock(10000);
    if (d.action === "report") return report(d);

    const res = UrlFetchApp.fetch("https://oauth2.googleapis.com/tokeninfo?id_token=" + encodeURIComponent(d.token), {muteHttpExceptions:true});
    const u = JSON.parse(res.getContentText());
    if (res.getResponseCode() !== 200 || u.aud !== CLIENT_ID || String(u.email_verified) !== "true")
      return json({ok:false, error:"Please refresh and sign in again."});

    const s = sheet();
    const today = new Date().toDateString();
    const count = s.getDataRange().getValues().filter(r => r[8] === u.email && new Date(r[0]).toDateString() === today).length;
    if (count >= 5) return json({ok:false, error:"Limit of 5 notices a day reached."});

    // The leading apostrophe stops text being run as a spreadsheet formula
    const clean = (v, n) => { v = String(v || "").trim().slice(0, n); return /^[=+\-@]/.test(v) ? "'" + v : v; };
    const row = [new Date(), clean(d.category,20), clean(d.title,80), clean(d.details,600), clean(d.price,30),
      clean(d.area,60), clean(d.name,60), clean(d.phone,16), u.email, "live"];
    if (["For sale","Wanted","Services"].indexOf(row[1]) < 0 || !row[2] || !row[3] || !row[7])
      return json({ok:false, error:"Fill in all required fields."});
    const photos = (d.photos || []).slice(0, 3).filter(p => isPhoto(p, 49000));
    const thumbs = (d.thumbs || []).slice(0, photos.length).filter(p => isPhoto(p, 6000));
    s.appendRow(row.concat(JSON.stringify(thumbs), photos));
    // Photos are attached so you can check them
    const files = photos.map((p, i) => Utilities.newBlob(Utilities.base64Decode(p.split(",")[1]), "image/jpeg", "photo" + (i + 1) + ".jpg"));
    mail("New notice: " + row[2], HEAD.map((h, i) => h + ": " + row[i]).join("\n") +
      "\n\nTo remove it, change status to hidden in your Sheet.", {attachments: files});
    return json({ok:true});
  } catch (err) {
    return json({ok:false, error:"Something went wrong. Try again."});
  } finally {
    lock.releaseLock();
  }
}

// Run by hand to check permissions
function test() {
  UrlFetchApp.fetch("https://oauth2.googleapis.com/tokeninfo?id_token=x", {muteHttpExceptions:true});
  Logger.log(SpreadsheetApp.getActive().getName());
  mail("Test", "Email works");
}
