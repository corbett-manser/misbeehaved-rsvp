// Paste into your Apps Script project as Code.gs.
// Add a second file named "Email" (+ > HTML) and paste Email.html into it.
// Then run setup() once, and deploy: Deploy > Manage deployments > edit > New version.
const ORGANIZERS = "theuntraditionallosers@gmail.com"; // gets a note for every sign-up
const HOST = "The Untraditional Losers";
const FILM = "Misbeehaved";
const DATES = "January 14th and 15th"; // edit me
const VENUE = "CU109 · FAU Theater #2"; // edit me
const TIME = "7:15 PM";
// The map pin for the email's directions links. Keep it the same as mapLocation in index.html.
const MAP_LOCATION = "1844-1856 Brevard Ct, Boca Raton, FL 33431";
const APPLE_MAPS_URL = "https://maps.apple.com/?daddr=" + encodeURIComponent(MAP_LOCATION);
const GOOGLE_MAPS_URL = "https://www.google.com/maps/dir/?api=1&destination=" + encodeURIComponent(MAP_LOCATION);
const PERKS = "Free popcorn and drinks for every guest!";
const HANDLE = "@theuntraditionallosers";
const DAYS = ["January 14th", "January 15th"]; // must match the picker values in index.html
const TAB = "Reservations"; // columns: Time | Name | Email | Day | Checked in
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

// Guest list layout: A Time | B Name | C Email | D Day | E Checked in (checkbox), plus a
// live headcount in G1:H5. Safe to re-run; setup() calls it on an existing sheet.
function format_(s) {
  // Older sheets had "Checked in" in column D: insert the Day column before it so
  // existing rows and check-ins shift right intact.
  if (s.getRange("D1").getValue() === "Checked in") {
    s.insertColumnBefore(4);
    s.getRange("D:D").clearDataValidations().clearFormat();
  }
  s.getRange("A1:E1").setValues([["Time","Name","Email","Day","Checked in"]]).setFontWeight("bold").setBackground("#ffd21f");
  s.setFrozenRows(1);
  s.getRange("A2:A").setNumberFormat("mmm d, h:mm am/pm");
  s.getRange("G1:H5").setValues([
    ["RSVPs", '=COUNTA(B2:B)'],
    [DAYS[0], `=COUNTIF(D2:D,"${DAYS[0]}")`],
    [DAYS[1], `=COUNTIF(D2:D,"${DAYS[1]}")`],
    ["Checked in", '=COUNTIF(E2:E,TRUE)'],
    ["Not here yet", '=H1-H4']
  ]);
  s.getRange("G1:G5").setFontWeight("bold");
  s.setColumnWidth(1, 140); s.setColumnWidth(2, 200); s.setColumnWidth(3, 260); s.setColumnWidth(4, 130); s.setColumnWidth(5, 100); s.setColumnWidth(7, 120);
  // Day is a dropdown so organizers can change a guest's day by hand.
  s.getRange("D2:D").setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(DAYS, true).setAllowInvalid(true).build());
  const n = guestCount_(s);
  if (n > 0) s.getRange(2, 5, n, 1).insertCheckboxes();
  // Unchecked guests stand out in light yellow so the door team can spot who's missing.
  s.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=AND($B2<>"",$E2<>TRUE)')
      .setBackground("#fff6cc").setRanges([s.getRange("A2:E")]).build()
  ]);
}

// Run this once from the editor (select "setup" > Run). It asks for all permissions
// the site needs, formats the guest list, and prints the link to your RSVP spreadsheet.
function setup() {
  const s = sheet_();
  format_(s);
  domainAcceptsMail_("gmail.com");
  MailApp.getRemainingDailyQuota();
  const test = confirmationEmail_("Test Guest", DAYS[0]);
  Logger.log("Map image in email: " + (test.inlineImages ? "yes" : "NO (check the address in MAP_LOCATION)"));
  Logger.log("RSVP sheet: " + s.getParent().getUrl());
}

// Run from the editor (select "sendTestEmail" > Run) to get the guest confirmation email
// at the ORGANIZERS address, built from the code saved in the editor right now. Nothing is
// added to the guest list. The log says whether the email template has the map section.
function sendTestEmail() {
  const msg = confirmationEmail_("Test Guest", DAYS[0]);
  const templateHasMap = msg.html.indexOf("Apple Maps") !== -1;
  Logger.log("Email template has the address + map buttons: " + (templateHasMap ? "yes" : "NO (paste the new Email.html into the Email file)"));
  Logger.log("Map picture made: " + (msg.inlineImages ? "yes" : "NO (see the error above, or check MAP_LOCATION)"));
  const opts = {to: ORGANIZERS, subject: `[TEST] Your RSVP for the ${FILM} premiere`, body: msg.text, htmlBody: msg.html, name: HOST};
  if (msg.inlineImages) opts.inlineImages = msg.inlineImages;
  MailApp.sendEmail(opts);
  Logger.log("Test email sent to " + ORGANIZERS);
}

// Run once from the editor (select "resetList" > Run) to wipe the guest list so everyone
// can RSVP again. The old list is first copied to a "Backup <date>" tab, so nothing is lost.
function resetList() {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const s = sheet_(), ss = s.getParent(), n = guestCount_(s);
    if (n === 0) { Logger.log("Guest list is already empty."); return; }
    const stamp = Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), "MMM d h:mm a");
    s.copyTo(ss).setName(`Backup ${stamp}`);
    const last = s.getLastRow();
    s.getRange(2, 1, last - 1, 5).clearContent();
    s.getRange(2, 5, last - 1, 1).removeCheckboxes();
    format_(s);
    Logger.log(`Cleared ${n} RSVPs. Old list saved to the "Backup ${stamp}" tab.`);
  } finally { lock.releaseLock(); }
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

// A map picture with a pin on MAP_LOCATION, made by Apps Script's built-in Maps service
// (no API key needed) and embedded in the email. It's cached for 6 hours so each RSVP
// doesn't make a new one. Returns null if it can't be made; the email then goes out without it.
function mapImage_() {
  const cache = CacheService.getScriptCache(), key = "map:" + MAP_LOCATION;
  try {
    const hit = cache.get(key);
    if (hit) return Utilities.newBlob(Utilities.base64Decode(hit), "image/jpeg", "map.jpg");
    const blob = Maps.newStaticMap()
      .setSize(560, 280).setZoom(16).setFormat(Maps.StaticMap.Format.JPG)
      .addMarker(MAP_LOCATION)
      .getBlob().setName("map.jpg");
    try { cache.put(key, Utilities.base64Encode(blob.getBytes()), 21600); } catch (err) {} // too big to cache: fine
    return blob;
  } catch (err) {
    console.error("Map image failed: " + err);
    return null;
  }
}

function confirmationEmail_(name, day) {
  const when = `${day || DATES}, ${TIME}`;
  const map = mapImage_();
  const t = HtmlService.createTemplateFromFile("Email");
  Object.assign(t, {name, first: name.split(/\s+/)[0], film: FILM, dates: when, venue: VENUE, address: MAP_LOCATION,
    hasMap: !!map, appleMaps: APPLE_MAPS_URL, googleMaps: GOOGLE_MAPS_URL, perks: PERKS, host: HOST, handle: HANDLE});
  const html = t.evaluate().getContent();
  const text =
    `Hi ${name},\n\nYou're confirmed for the ${FILM} premiere. Your name is on the guest list.\n\n` +
    `Guest: ${name}\nWhen: ${when}\nWhere: ${VENUE}\nAddress: ${MAP_LOCATION}\n` +
    `Directions (Apple Maps): ${APPLE_MAPS_URL}\nDirections (Google Maps): ${GOOGLE_MAPS_URL}\n${PERKS}\n\n` +
    `On arrival: show this email at the door and we'll check you in.\n\n` +
    `Hosted by ${HOST}\nFollow us: ${HANDLE}\n`;
  return {html, text, inlineImages: map ? {map} : null};
}

// Bump this whenever you change the code. Open the web app URL (the ENDPOINT in index.html)
// in a browser: if it doesn't show this version, the live site is still on an older deployment.
const CODE_VERSION = "email-map-2";

function doGet() {
  return json_({ ok: true, version: CODE_VERSION });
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
  const day = String(d.day||"").trim();
  if (!name || !EMAIL_RE.test(email) || !DAYS.includes(day)) return json_({ok:false,error:"invalid"});
  if (domainAcceptsMail_(email.split("@")[1]) === false) return json_({ok:false,error:"bad_email"});

  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const s = sheet_(), rows = s.getDataRange().getValues().slice(1);
    if (rows.some(r => String(r[2]).toLowerCase() === email)) return json_({ok:false,error:"duplicate"});

    // Send first: if Gmail refuses the address, nothing is saved.
    const msg = confirmationEmail_(name, day);
    const opts = {to: email, subject: `Your RSVP for the ${FILM} premiere`, body: msg.text, htmlBody: msg.html, name: HOST};
    if (msg.inlineImages) opts.inlineImages = msg.inlineImages;
    try {
      MailApp.sendEmail(opts);
    } catch (err) {
      return json_({ok:false,error:"bad_email"});
    }

    const row = guestCount_(s) + 2; // next empty row under the names (the headcount in G:H is ignored)
    s.getRange(row, 1, 1, 5).setValues([[new Date(), name, email, day, false]]);
    s.getRange(row, 5).insertCheckboxes();
    SpreadsheetApp.flush();
    MailApp.sendEmail(ORGANIZERS, `New RSVP: ${name} (${day})`, `Name: ${name}\nEmail: ${email}\nDay: ${day}\n\nGuest list: ${s.getParent().getUrl()}\nTick "Checked in" at the door.`);
    return json_({ok:true});
  } finally { lock.releaseLock(); }
}
