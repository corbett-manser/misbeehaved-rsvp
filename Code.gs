// Paste into script.google.com (Extensions > Apps Script in a new Google Sheet).
const ORGANIZERS = "theuntraditionallosers@gmail.com"; // get a note for every sign-up
const FILM = "Misbeehaved";
const WHEN = "January 14th and 15th · FAU Theater #2"; // edit me
const TAB = "Reservations"; // columns: Time | Name | Email | Checked in

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(TAB);
  if (!s) { s = ss.insertSheet(TAB); s.appendRow(["Time","Name","Email","Checked in"]); }
  return s;
}
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function doGet() {
  return json_({ ok: true });
}

function doPost(e) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const d = JSON.parse(e.postData.contents);
    const name = String(d.name||"").trim().slice(0,100), email = String(d.email||"").trim().toLowerCase().slice(0,200);
    if (!name || !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) return json_({ok:false,error:"invalid"});
    const s = sheet_(), rows = s.getDataRange().getValues().slice(1);
    if (rows.some(r => String(r[2]).toLowerCase() === email)) return json_({ok:false,error:"duplicate"});
    s.appendRow([new Date(), name, email, ""]);
    SpreadsheetApp.flush();
    MailApp.sendEmail(email, `You're confirmed: ${FILM} premiere`,
      `Hi ${name},\n\nYour spot is reserved.\n\nFilm: ${FILM}\nWhen: ${WHEN}\n\nShow this email at the door. If you can't make it, reply so we can free your spot.\n\nHosted by The Untraditional Losers\nFollow us: @theuntraditionallosers\n`);
    MailApp.sendEmail(ORGANIZERS, `New RSVP: ${name}`, `Name: ${name}\nEmail: ${email}\n\nFull list is in the "${TAB}" sheet. Mark "Checked in" at the door.`);
    return json_({ok:true});
  } finally { lock.releaseLock(); }
}
