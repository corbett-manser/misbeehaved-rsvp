// Paste into your Apps Script project as Code.gs.
// Add a second file named "Email" (+ > HTML) and paste Email.html into it.
// Then run setup() once, and deploy: Deploy > Manage deployments > edit > New version.
const ORGANIZERS = "theuntraditionallosers@gmail.com"; // get a note for every sign-up; guest replies go here
const HOST = "The Untraditional Losers";
const FILM = "Misbeehaved";
const DATES = "January 14th and 15th"; // edit me
const VENUE = "FAU Theater #2";         // edit me
const HANDLE = "@theuntraditionallosers";
const TAB = "Reservations"; // columns: Time | Name | Email | Checked in
const EMAIL_RE = /^[A-Za-z0-9.!#$%&'*+\/=?^_`{|}~-]+@(?:[A-Za-z0-9](?:[A-Za-z0-9-]{0,61}[A-Za-z0-9])?\.)+[A-Za-z]{2,}$/;

// Optional: paste a Google Sheet's ID (the long part of its URL between /d/ and /edit) to use
// an existing sheet. Leave blank and the script creates "Misbeehaved RSVPs" in your Drive.
const SHEET_ID = "1Uqsh4_iefpMytlI4LkhFDH6GKp5XhK2uUp3p5EUaalY";

function spreadsheet_() {
  const bound = SpreadsheetApp.getActiveSpreadsheet(); // set only if the script was opened from a Sheet
  if (bound) return bound;
  const props = PropertiesService.getScriptProperties();
  const id = SHEET_ID || props.getProperty("SHEET_ID");
  if (id) return SpreadsheetApp.openById(id);
  const ss = SpreadsheetApp.create(`${FILM} RSVPs`);
  props.setProperty("SHEET_ID", ss.getId());
  return ss;
}

function sheet_() {
  const ss = spreadsheet_();
  let s = ss.getSheetByName(TAB);
  if (!s) { s = ss.insertSheet(TAB); format_(s); }
  return s;
}

function guestCount_(s) {
  const last = s.getLastRow();
  if (last < 2) return 0;
  const names = s.getRange(2, 2, last - 1, 1).getValues();
  let n = names.length;
  while (n > 0 && names[n - 1][0] === "") n--;
  return n;
}

// Guest list layout: A Time | B Name | C Email | D Checked in (checkbox), plus a live
// headcount in F1:G3. Safe to re-run; setup() calls it on an existing sheet.
function format_(s) {
  s.getRange("A1:D1").setValues([["Time","Name","Email","Checked in"]]).setFontWeight("bold").setBackground("#ffd21f");
  s.setFrozenRows(1);
  s.getRange("A2:A").setNumberFormat("mmm d, h:mm am/pm");
  s.getRange("F1:G3").setValues([
    ["RSVPs", '=COUNTA(B2:B)'],
    ["Checked in", '=COUNTIF(D2:D,TRUE)'],
    ["Not here yet", '=G1-G2']
  ]);
  s.getRange("F1:F3").setFontWeight("bold");
  s.setColumnWidth(1, 140); s.setColumnWidth(2, 200); s.setColumnWidth(3, 260); s.setColumnWidth(4, 100); s.setColumnWidth(6, 110);
  const n = guestCount_(s);
  if (n > 0) s.getRange(2, 4, n, 1).insertCheckboxes();
  // Unchecked guests stand out in light yellow so the door team can spot who's missing.
  s.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=AND($B2<>"",$D2<>TRUE)')
      .setBackground("#fff6cc").setRanges([s.getRange("A2:D")]).build()
  ]);
}

// Run this once from the editor (select "setup" > Run). It asks for all permissions
// the site needs, formats the guest list, and prints the link to your RSVP spreadsheet.
function setup() {
  const s = sheet_();
  format_(s);
  domainAcceptsMail_("gmail.com");
  MailApp.getRemainingDailyQuota();
  confirmationEmail_("Test Guest");
  Logger.log("RSVP sheet: " + s.getParent().getUrl());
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
    `Guest: ${name}\nWhen: ${DATES}\nWhere: ${VENUE}\n\n` +
    `On arrival: show this email at the door and we'll check you in.\n` +
    `Can't make it? Reply to this email so we can give your spot to someone else.\n\n` +
    `Hosted by ${HOST}\nFollow us: ${HANDLE}\n`;
  return {html, text};
}

function doGet() {
  return json_({ ok: true });
}

// Any crash is returned to the site as {error:"server", detail} (and logged), instead of
// Google's HTML error page, which the site can only report as "couldn't reach the server".
function doPost(e) {
  try {
    return handleRsvp_(e);
  } catch (err) {
    console.error(err && err.stack || err);
    return json_({ok:false, error:"server", detail: String(err && err.message || err)});
  }
}

function handleRsvp_(e) {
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
    const opts = {to: email, subject: `Your RSVP for the ${FILM} premiere`, body: msg.text, htmlBody: msg.html, name: HOST};
    // A Reply-To that differs from the sending account is a spam signal, so only add it when needed.
    if (Session.getEffectiveUser().getEmail().toLowerCase() !== ORGANIZERS.toLowerCase()) opts.replyTo = ORGANIZERS;
    try {
      MailApp.sendEmail(opts);
    } catch (err) {
      return json_({ok:false,error:"bad_email"});
    }

    const row = guestCount_(s) + 2; // next empty row under the names (the headcount in F:G is ignored)
    s.getRange(row, 1, 1, 4).setValues([[new Date(), name, email, false]]);
    s.getRange(row, 4).insertCheckboxes();
    SpreadsheetApp.flush();
    MailApp.sendEmail(ORGANIZERS, `New RSVP: ${name}`, `Name: ${name}\nEmail: ${email}\n\nGuest list: ${s.getParent().getUrl()}\nTick "Checked in" at the door.`);
    return json_({ok:true});
  } finally { lock.releaseLock(); }
}
