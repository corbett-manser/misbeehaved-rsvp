// Paste into script.google.com (Extensions > Apps Script in a new Google Sheet).
// Add a second file named "Email" (File > New > HTML) and paste Email.html into it.
const ORGANIZERS = "theuntraditionallosers@gmail.com"; // get a note for every sign-up; guest replies go here
const HOST = "The Untraditional Losers";
const FILM = "Misbeehaved";
const DATES = "January 14th and 15th"; // edit me
const VENUE = "FAU Theater #2";         // edit me
const HANDLE = "@theuntraditionallosers";
const TAB = "Reservations"; // columns: Time | Name | Email | Checked in
const EMAIL_RE = /^[A-Za-z0-9.!#$%&'*+\/=?^_`{|}~-]+@(?:[A-Za-z0-9](?:[A-Za-z0-9-]{0,61}[A-Za-z0-9])?\.)+[A-Za-z]{2,}$/;

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(TAB);
  if (!s) { s = ss.insertSheet(TAB); s.appendRow(["Time","Name","Email","Checked in"]); }
  return s;
}
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

// True if the domain has MX records that accept mail, false if it can't receive mail,
// null if the lookup itself failed (we then let the send attempt decide).
function domainAcceptsMail_(domain) {
  try {
    const r = UrlFetchApp.fetch("https://dns.google/resolve?type=MX&name=" + encodeURIComponent(domain), {muteHttpExceptions: true});
    if (r.getResponseCode() !== 200) return null;
    const d = JSON.parse(r.getContentText());
    if (d.Status === 3) return false; // NXDOMAIN
    const mx = (d.Answer || []).filter(a => a.type === 15);
    return mx.length > 0 && !mx.every(a => /^0 \.?$/.test(a.data));
  } catch (err) { return null; }
}

function confirmationEmail_(name) {
  const t = HtmlService.createTemplateFromFile("Email");
  Object.assign(t, {name, first: name.split(/\s+/)[0], film: FILM, dates: DATES, venue: VENUE, host: HOST, handle: HANDLE});
  const html = t.evaluate().getContent();
  const text =
    `Hi ${name},\n\nYou're confirmed for the ${FILM} premiere. Your name is on the guest list.\n\n` +
    `ADMIT ONE\nGuest: ${name}\nWhen: ${DATES}\nWhere: ${VENUE}\n\n` +
    `On arrival: show this email at the door and we'll check you in.\n` +
    `Can't make it? Reply to this email so we can give your spot to someone else.\n\n` +
    `Hosted by ${HOST}\nFollow us: ${HANDLE}\n`;
  return {html, text};
}

function doGet() {
  return json_({ ok: true });
}

function doPost(e) {
  const d = JSON.parse(e.postData.contents);
  const name = String(d.name||"").trim().slice(0,100), email = String(d.email||"").trim().toLowerCase().slice(0,200);
  if (!name || !EMAIL_RE.test(email)) return json_({ok:false,error:"invalid"});
  if (domainAcceptsMail_(email.split("@")[1]) === false) return json_({ok:false,error:"bad_email"});

  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const s = sheet_(), rows = s.getDataRange().getValues().slice(1);
    if (rows.some(r => String(r[2]).toLowerCase() === email)) return json_({ok:false,error:"duplicate"});

    // Send first: if Gmail refuses the address, nothing is saved.
    const msg = confirmationEmail_(name);
    try {
      MailApp.sendEmail({to: email, subject: `You're confirmed: ${FILM} premiere`, body: msg.text, htmlBody: msg.html, name: HOST, replyTo: ORGANIZERS});
    } catch (err) {
      return json_({ok:false,error:"bad_email"});
    }

    s.appendRow([new Date(), name, email, ""]);
    SpreadsheetApp.flush();
    MailApp.sendEmail(ORGANIZERS, `New RSVP: ${name}`, `Name: ${name}\nEmail: ${email}\n\nFull list is in the "${TAB}" sheet. Mark "Checked in" at the door.`);
    return json_({ok:true});
  } finally { lock.releaseLock(); }
}
