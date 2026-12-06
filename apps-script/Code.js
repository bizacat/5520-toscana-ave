/**
 * 5520 Toscana showings backend (Google Apps Script web app).
 * Lives in the Apps Script project of the Google Sheet, next to Emails.js. Setup steps: apps-script/SETUP.md.
 *
 * The website calls this script's web address:
 *   GET  ?action=slots              open times for the next week, with booking counts
 *   POST {action:"book", ...}       a showing request
 *   POST {action:"packet", email}   a buyer packet request from the website
 * Links in the confirmation email call:
 *   GET  ?action=cancel&id=&t=      cancel page (asks to confirm first)
 *   GET  ?action=packet&id=&t=      send the packet to the email on the booking (asks to confirm first)
 *   GET  ?action=ics&id=&t=         calendar file for Apple Calendar
 */

var TZ = "America/Chicago";
var TAB = { showings: "Showings", packets: "Packet requests", windows: "Windows", closed: "Closed dates", settings: "Settings" };
var SHOW_COLS = ["Requested at", "Status", "Showing", "Name", "Email", "Phone", "Role", "Agent name", "Agent phone", "Brokerage",
  "TREC license", "Pre-approval", "File", "Notes", "ID", "Token", "Event ID"];
var PACKET_COLS = ["Requested at", "Email", "From", "Status", "Booking ID"];
var ROLES = { "buyer-agent": "Buying with an agent", "agent": "Agent", "own": "Buying without an agent" };
var DAY_NAMES = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"];

/* ---------- One-time setup: run this once from the Apps Script editor ---------- */

function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.setSpreadsheetTimeZone(TZ);
  var p = PropertiesService.getScriptProperties();
  p.setProperty("SHEET_ID", ss.getId());

  var sh = ensureTab_(ss, TAB.showings, SHOW_COLS);
  ["Phone", "Agent phone", "TREC license"].forEach(function (c) { sh.getRange(2, SHOW_COLS.indexOf(c) + 1, 999, 1).setNumberFormat("@"); });
  sh.getRange(2, 3, 999, 1).setNumberFormat("ddd mmm d, h:mm am/pm");
  sh.getRange(2, 1, 999, 1).setNumberFormat("mmm d, h:mm am/pm");
  sh.getRange(2, 2, 999, 1).setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInList(["Requested", "Verified", "Code sent", "Canceled", "Done"], true).setAllowInvalid(true).build());
  ensureTab_(ss, TAB.packets, PACKET_COLS).getRange(2, 1, 999, 1).setNumberFormat("mmm d, h:mm am/pm");

  var w = ensureTab_(ss, TAB.windows, ["Day", "Start", "End"]);
  if (w.getLastRow() === 1) {
    w.getRange(2, 1, 4, 3).setNumberFormat("@").setValues([
      ["Tuesday", "5:00 PM", "7:00 PM"], ["Thursday", "5:00 PM", "7:00 PM"],
      ["Saturday", "10:00 AM", "12:00 PM"], ["Sunday", "1:00 PM", "3:00 PM"]]);
  }
  ensureTab_(ss, TAB.closed, ["Date", "Note"]);
  var st = ensureTab_(ss, TAB.settings, ["Setting", "Value", "Notes"]);
  if (st.getLastRow() === 1) {
    st.getRange(2, 1, 6, 3).setValues([
      ["Groups per half hour", 2, ""],
      ["Notice for an empty window (hours)", 2, "How far ahead a time must be booked when nobody has booked that day's window yet"],
      ["Notice once a window has a booking (hours)", 0.5, ""],
      ["Days shown ahead", 7, ""],
      ["Buyer packet link", "", "Link to the packet in Drive, shared as Anyone with the link can view. Until it is filled in, packet requests are emailed to you to send by hand."],
      ["Website", HOUSE.site, "Change this when the custom domain is live"]
    ]);
  }
  ["Sheet1"].forEach(function (n) { var s = ss.getSheetByName(n); if (s && ss.getSheets().length > 1 && s.getLastRow() === 0) ss.deleteSheet(s); });

  if (!p.getProperty("FOLDER_ID")) p.setProperty("FOLDER_ID", DriveApp.createFolder("5520 Toscana pre-approvals").getId());

  // Touch each service once so every permission is approved during setup.
  CalendarApp.getDefaultCalendar();
  MailApp.getRemainingDailyQuota();
  Logger.log("Setup finished. Next: Deploy > New deployment > Web app.");
}

function ensureTab_(ss, name, headers) {
  var sh = ss.getSheetByName(name) || ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight("bold");
    sh.setFrozenRows(1);
  }
  return sh;
}

/* ---------- Helpers ---------- */

function sheet_(name) { return SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty("SHEET_ID")).getSheetByName(name); }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function scriptUrl_() { return ScriptApp.getService().getUrl(); }
function pad_(n) { return (n < 10 ? "0" : "") + n; }
function f_(d, pattern) { return Utilities.formatDate(d, TZ, pattern); }

function settings_() {
  var rows = sheet_(TAB.settings).getDataRange().getValues(), o = {};
  rows.slice(1).forEach(function (r) { o[String(r[0]).trim()] = r[1]; });
  var s = {
    capacity: +o["Groups per half hour"] || 2,
    lead: +o["Notice for an empty window (hours)"] || 2,
    shortLead: (o["Notice once a window has a booking (hours)"] === "" || o["Notice once a window has a booking (hours)"] == null) ? 0.5 : +o["Notice once a window has a booking (hours)"],
    ahead: +o["Days shown ahead"] || 7,
    packet: String(o["Buyer packet link"] || "").trim(),
    site: String(o["Website"] || HOUSE.site).trim()
  };
  if (!/\/$/.test(s.site)) s.site += "/";
  HOUSE.site = s.site;
  HOUSE.logo = s.site + "assets/email-plant.png";
  return s;
}

/** "5:00 PM" or "17:00" -> 17; "5:30 PM" -> 17.5 */
function hourOf_(v) {
  var m = String(v).trim().match(/^(\d{1,2})(?::(\d{2}))?\s*(am|pm)?$/i);
  if (!m) return null;
  var h = +m[1] % 12 + (m[3] && /pm/i.test(m[3]) ? 12 : 0);
  if (!m[3]) h = +m[1];
  return h + (m[2] ? +m[2] / 60 : 0);
}

/** A moment on a calendar day in Austin time. ymd: "2026-12-08", h: 17.5 */
function at_(ymd, h) {
  var offset = Utilities.formatDate(new Date(ymd + "T12:00:00Z"), TZ, "XXX");
  return new Date(ymd + "T" + pad_(Math.floor(h)) + ":" + pad_(Math.round((h % 1) * 60)) + ":00" + offset);
}

function addDays_(ymd, n) {
  var p = ymd.split("-");
  var d = new Date(Date.UTC(+p[0], +p[1] - 1, +p[2] + n));
  return { ymd: d.toISOString().slice(0, 10), dow: d.getUTCDay() };
}

/** Pre-approval deadline: 12 p.m. the same day for weekday showings after 12 p.m., else 12 p.m. the business day before. */
function deadline_(ymd, dow, firstHour) {
  if (dow > 0 && dow < 6 && firstHour >= 13) return at_(ymd, 12);
  var back = 1;
  while ([0, 6].indexOf(addDays_(ymd, -back).dow) > -1) back++;
  return at_(addDays_(ymd, -back).ymd, 12);
}

function timeText_(d) { return f_(d, "h:mm a").toLowerCase(); }

/** Active bookings per slot start (ms). */
function counts_() {
  var sh = sheet_(TAB.showings), n = sh.getLastRow() - 1, out = {};
  if (n < 1) return out;
  sh.getRange(2, 2, n, 2).getValues().forEach(function (r) {
    if (String(r[0]) === "Canceled" || !(r[1] instanceof Date)) return;
    var k = r[1].getTime(); out[k] = (out[k] || 0) + 1;
  });
  return out;
}

/* ---------- Open times ---------- */

function slotsData_() {
  var S = settings_(), counts = counts_(), now = new Date();
  var windows = {};
  sheet_(TAB.windows).getDataRange().getDisplayValues().slice(1).forEach(function (r) {
    var dow = DAY_NAMES.indexOf(String(r[0]).trim().replace(/^\w/, function (c) { return c.toUpperCase(); }));
    var a = hourOf_(r[1]), b = hourOf_(r[2]);
    if (dow > -1 && a != null && b != null && b > a && !windows[dow]) windows[dow] = [a, b];
  });
  var closed = {};
  sheet_(TAB.closed).getDataRange().getValues().slice(1).forEach(function (r) {
    if (r[0] instanceof Date) closed[f_(r[0], "yyyy-MM-dd")] = true;
  });
  var today = f_(now, "yyyy-MM-dd"), days = [];
  for (var i = 0; i <= S.ahead; i++) {
    var d = addDays_(today, i), w = windows[d.dow];
    if (!w || closed[d.ymd]) continue;
    var slots = [];
    for (var h = w[0]; h < w[1]; h += 0.5) {
      var start = at_(d.ymd, h);
      slots.push({ start: start.getTime(), time: f_(start, "h:mm"), ap: f_(start, "a").toLowerCase(), n: counts[start.getTime()] || 0 });
    }
    var a = at_(d.ymd, w[0]), z = at_(d.ymd, w[1]);
    var range = (f_(a, "a") === f_(z, "a") ? f_(a, w[0] % 1 ? "h:mm" : "h") : f_(a, w[0] % 1 ? "h:mm a" : "h a").toLowerCase()) +
      "–" + f_(z, w[1] % 1 ? "h:mm a" : "h a").toLowerCase();
    days.push({
      date: d.ymd, label: f_(a, "EEEE, MMM d"), rel: i === 0 ? "Today" : i === 1 ? "Tomorrow" : "",
      range: range, weekend: d.dow === 0 || d.dow === 6, deadline: deadline_(d.ymd, d.dow, w[0]).getTime(), slots: slots
    });
  }
  return { ok: true, capacity: S.capacity, leadHours: S.lead, shortLeadHours: S.shortLead, days: days };
}

/* ---------- Web app entry points ---------- */

function doGet(e) {
  var a = (e && e.parameter.action) || "slots";
  try {
    settings_();
    if (a === "slots") return json_(slotsData_());
    if (a === "cancel") return cancelPage_(e.parameter);
    if (a === "packet") return packetPage_(e.parameter);
    if (a === "ics") return icsFile_(e.parameter);
  } catch (err) {
    console.error(err);
    if (a === "slots") return json_({ ok: false, error: "server" });
    return page_("Something went wrong", "<p>Please text " + HOUSE.phone + ".</p>");
  }
  return json_({ ok: false, error: "unknown" });
}

function doPost(e) {
  try {
    settings_();
    var body = JSON.parse(e.postData.contents);
    if (body.website) return json_({ ok: true });            // hidden field only bots fill in
    if (body.action === "book") return json_(book_(body));
    if (body.action === "packet") {
      var email = String(body.email || "").trim();
      if (!/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(email)) return json_({ ok: false, error: "invalid" });
      if (limited_("p:" + email.toLowerCase(), 3)) return json_({ ok: true });
      packetRequest_(email, "Website", "");
      return json_({ ok: true });
    }
  } catch (err) {
    console.error(err);
    return json_({ ok: false, error: "server" });
  }
  return json_({ ok: false, error: "unknown" });
}

/** True when this key has been used max times in the last hour. */
function limited_(key, max) {
  var c = CacheService.getScriptCache(), n = +(c.get(key) || 0);
  if (n >= max) return true;
  c.put(key, String(n + 1), 3600);
  return false;
}

/* ---------- Booking ---------- */

function book_(b) {
  var NAME = /^[A-Za-zÀ-ɏ'.\-’]+( [A-Za-zÀ-ɏ'.\-’]+)+$/, PHONE = /^[2-9]\d{2}-\d{3}-\d{4}$/, EMAIL = /^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/;
  var v = {
    name: String(b.name || "").trim(), email: String(b.email || "").trim(), phone: String(b.phone || "").trim(), role: b.role,
    agentName: String(b.agentName || "").trim(), agentPhone: String(b.agentPhone || "").trim(),
    brokerage: String(b.brokerage || "").trim(), license: String(b.license || "").trim(),
    proofHow: b.proofHow === "upload" ? "upload" : "email", start: +b.start
  };
  var bad = !NAME.test(v.name) || !EMAIL.test(v.email) || !PHONE.test(v.phone) || !ROLES[v.role] ||
    (v.role === "buyer-agent" && (!NAME.test(v.agentName) || !PHONE.test(v.agentPhone))) ||
    (v.role === "agent" && (!v.brokerage || !v.license)) ||
    (v.role === "own" && v.proofHow === "upload" && !(b.file && b.file.data));
  if (bad) return { ok: false, error: "invalid" };
  if (limited_("b:" + v.email.toLowerCase(), 4)) return { ok: false, error: "limit" };

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var data = slotsData_(), now = Date.now(), day = null, slot = null;
    data.days.forEach(function (d) { d.slots.forEach(function (s) { if (s.start === v.start) { day = d; slot = s; } }); });
    if (!slot) return { ok: false, error: "gone" };
    var booked = day.slots.some(function (s) { return s.n > 0; });
    if (slot.start - now < (booked ? data.shortLeadHours : data.leadHours) * 36e5) return { ok: false, error: "gone" };
    if (slot.n >= data.capacity) return { ok: false, error: "full" };
    if (v.role === "own" && now >= day.deadline) return { ok: false, error: "deadline" };

    var start = new Date(v.start), end = new Date(v.start + HOUSE.minutes * 60000);
    var id = Utilities.getUuid().slice(0, 8), token = Utilities.getUuid().replace(/-/g, "");

    var fileUrl = "";
    if (v.role === "own" && v.proofHow === "upload") {
      var ext = (String(b.file.name || "").match(/\.(pdf|jpe?g|png|heic)$/i) || [".pdf"])[0].toLowerCase();
      var blob = Utilities.newBlob(Utilities.base64Decode(b.file.data), b.file.type || "application/octet-stream",
        f_(start, "yyyy-MM-dd HHmm") + " " + v.name + " pre-approval" + ext);
      if (blob.getBytes().length > 10 * 1024 * 1024) return { ok: false, error: "invalid" };
      fileUrl = DriveApp.getFolderById(PropertiesService.getScriptProperties().getProperty("FOLDER_ID")).createFile(blob).getUrl();
    }

    var who = v.role === "buyer-agent" ? v.name + " with " + v.agentName : v.role === "agent" ? v.name + " (agent)" : v.name + " (no agent)";
    var ev = CalendarApp.getDefaultCalendar().createEvent("Showing: " + who, start, end, {
      location: HOUSE.address,
      description: [v.email, v.phone, ROLES[v.role], v.agentPhone && "Agent: " + v.agentPhone, v.brokerage, v.license && "TREC " + v.license].filter(Boolean).join("\n")
    });

    sheet_(TAB.showings).appendRow([new Date(), "Requested", start, v.name, v.email, v.phone, ROLES[v.role], v.agentName, v.agentPhone,
      v.brokerage, v.license, v.role === "own" ? (v.proofHow === "upload" ? "Uploaded" : "Will email") : "", fileUrl, "", id, token, ev.getId()]);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }

  var base = scriptUrl_() + "?id=" + id + "&t=" + token;
  var msg = buildConfirmation({
    id: id, role: v.role, name: v.name, email: v.email, phone: v.phone, agentName: v.agentName, agentPhone: v.agentPhone,
    brokerage: v.brokerage, license: v.license, proofHow: v.proofHow, start: start,
    cancelUrl: base + "&action=cancel", icsUrl: base + "&action=ics", packetUrl: base + "&action=packet"
  });
  MailApp.sendEmail({
    to: v.email, subject: msg.subject, body: msg.text, htmlBody: msg.html, name: "5520 Toscana",
    attachments: [Utilities.newBlob(msg.ics, "text/calendar", "showing.ics")]
  });
  notifyOwner_("New showing: " + f_(start, "EEE MMM d") + " at " + timeText_(start) + ", " + who, [
    "Showing: " + f_(start, "EEEE, MMMM d") + " at " + timeText_(start),
    "Name: " + v.name, "Email: " + v.email, "Phone: " + v.phone, "Type: " + ROLES[v.role],
    v.agentName && "Agent: " + v.agentName + ", " + v.agentPhone,
    v.brokerage && "Brokerage: " + v.brokerage, v.license && "TREC license: " + v.license,
    v.role === "own" && ("Pre-approval: " + (fileUrl ? "uploaded, " + fileUrl : "will be emailed")),
    "Sheet: " + SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty("SHEET_ID")).getUrl()
  ]);
  return { ok: true };
}

function notifyOwner_(subject, lines) {
  MailApp.sendEmail({ to: Session.getEffectiveUser().getEmail(), subject: subject, body: lines.filter(Boolean).join("\n"), name: "5520 Toscana site" });
}

/** Finds a booking row by id and token. Returns { row, values } or null. */
function findBooking_(id, token) {
  var sh = sheet_(TAB.showings), n = sh.getLastRow() - 1;
  if (n < 1 || !id || !token) return null;
  var vals = sh.getRange(2, 1, n, SHOW_COLS.length).getValues();
  for (var i = 0; i < vals.length; i++) {
    if (String(vals[i][SHOW_COLS.indexOf("ID")]) === String(id) && String(vals[i][SHOW_COLS.indexOf("Token")]) === String(token)) return { row: i + 2, values: vals[i] };
  }
  return null;
}
function col_(rec, name) { return rec.values[SHOW_COLS.indexOf(name)]; }

/* ---------- Cancel, packet and calendar links from the confirmation email ---------- */

function cancelPage_(q) {
  var rec = findBooking_(q.id, q.t);
  if (!rec) return page_("Link not found", "<p>This link doesn't match a showing. Text " + HOUSE.phone + " for help.</p>");
  var start = col_(rec, "Showing"), when = f_(start, "EEEE, MMMM d") + " at " + timeText_(start);
  var again = '<p><a class="btn solid" href="' + HOUSE.site + '#visit" target="_top">Request a new time</a></p>';
  if (col_(rec, "Status") === "Canceled") return page_("Already canceled", "<p>The showing on " + when + " is canceled.</p>" + again);
  if (q.confirm !== "1") {
    return page_("Cancel this showing?",
      "<p><strong>" + when + "</strong><br>" + esc(HOUSE.address) + "</p>" +
      '<form method="get" action="' + scriptUrl_() + '" target="_top">' +
      '<input type="hidden" name="action" value="cancel"><input type="hidden" name="id" value="' + esc(q.id) + '"><input type="hidden" name="t" value="' + esc(q.t) + '"><input type="hidden" name="confirm" value="1">' +
      '<button class="btn" type="submit">Cancel this showing</button></form>' +
      '<p class="soft">To reschedule, cancel first. A link to request a new time appears after canceling.</p>');
  }
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = sheet_(TAB.showings);
    sh.getRange(rec.row, SHOW_COLS.indexOf("Status") + 1).setValue("Canceled");
    var notes = col_(rec, "Notes");
    sh.getRange(rec.row, SHOW_COLS.indexOf("Notes") + 1).setValue((notes ? notes + " " : "") + "Canceled by visitor " + f_(new Date(), "MMM d h:mm a") + ".");
    try { var ev = CalendarApp.getDefaultCalendar().getEventById(col_(rec, "Event ID")); if (ev) ev.setTitle("Canceled: " + ev.getTitle().replace(/^Canceled: /, "")); } catch (err) { console.error(err); }
  } finally { lock.releaseLock(); }
  notifyOwner_("Canceled: " + f_(start, "EEE MMM d") + " at " + timeText_(start) + ", " + col_(rec, "Name"),
    ["Canceled by the visitor.", "Showing: " + when, "Name: " + col_(rec, "Name"), "Email: " + col_(rec, "Email"), "Phone: " + col_(rec, "Phone")]);
  return page_("Your showing is canceled.", "<p>The showing on " + when + " is canceled.</p>" + again);
}

function packetPage_(q) {
  var rec = findBooking_(q.id, q.t);
  if (!rec) return page_("Link not found", "<p>This link doesn't match a request. You can ask for the packet on the website.</p>" +
    '<p><a class="btn" href="' + HOUSE.site + '#packet" target="_top">Go to the website</a></p>');
  var email = col_(rec, "Email");
  if (q.confirm !== "1") {
    return page_("Send the buyer information packet?",
      "<p>It will go to <strong>" + esc(email) + "</strong>.</p>" +
      '<form method="get" action="' + scriptUrl_() + '" target="_top">' +
      '<input type="hidden" name="action" value="packet"><input type="hidden" name="id" value="' + esc(q.id) + '"><input type="hidden" name="t" value="' + esc(q.t) + '"><input type="hidden" name="confirm" value="1">' +
      '<button class="btn solid" type="submit">Send the packet</button></form>');
  }
  if (!limited_("p:" + String(email).toLowerCase(), 3)) packetRequest_(email, "Confirmation email", q.id);
  return page_("Request received.", "<p>The buyer information packet is on its way to " + esc(email) + ".</p>");
}

function packetRequest_(email, from, bookingId) {
  var S = settings_();
  sheet_(TAB.packets).appendRow([new Date(), email, from, S.packet ? "Sent" : "Needs sending", bookingId || ""]);
  if (S.packet) {
    var m = buildPacketEmail(S.packet);
    MailApp.sendEmail({ to: email, subject: m.subject, body: m.text, htmlBody: m.html, name: "5520 Toscana" });
  } else {
    notifyOwner_("Packet request: " + email, ["A buyer information packet was requested by " + email + " (" + from + ").",
      "Add the packet link in the Settings tab to send these automatically. Until then, reply with the packet by hand."]);
  }
}

function icsFile_(q) {
  var rec = findBooking_(q.id, q.t);
  if (!rec) return ContentService.createTextOutput("Not found");
  return ContentService.createTextOutput(buildIcs({ id: q.id, start: col_(rec, "Showing") }))
    .setMimeType(ContentService.MimeType.ICAL).downloadAsFile("5520-toscana-showing.ics");
}

/** A small page in the site's style for the cancel and packet links. */
function page_(title, body) {
  var html = '<!doctype html><html><head><meta charset="utf-8">' +
    '<link href="https://fonts.googleapis.com/css2?family=Young+Serif&family=Instrument+Sans:wght@400;600&display=swap" rel="stylesheet">' +
    '<style>body{margin:0;background:#fff;color:#17251D;font:16px/1.55 "Instrument Sans","Helvetica Neue",Arial,sans-serif}' +
    'main{max-width:520px;margin:0 auto;padding:48px 20px}h1{font:400 30px/1.2 "Young Serif",Georgia,serif;margin:0 0 16px}' +
    '.top{display:flex;justify-content:space-between;align-items:center;margin-bottom:28px}.top a{font:400 20px "Young Serif",Georgia,serif;color:#1D3A2B;text-decoration:none}' +
    '.btn{display:inline-block;margin-top:8px;padding:12px 22px;border-radius:999px;border:1.5px solid #1D3A2B;background:#fff;color:#1D3A2B;font:600 15px "Instrument Sans",Arial,sans-serif;text-decoration:none;cursor:pointer}' +
    '.btn.solid{background:#1D3A2B;color:#fff}.soft{color:#5B6A60;font-size:14px;margin-top:20px}</style></head><body><main>' +
    '<div class="top"><a href="' + HOUSE.site + '" target="_top">5520 Toscana</a><img src="' + HOUSE.logo + '" width="80" height="60" alt=""></div>' +
    "<h1>" + esc(title) + "</h1>" + body + "</main></body></html>";
  return HtmlService.createHtmlOutput(html).setTitle(title).addMetaTag("viewport", "width=device-width, initial-scale=1");
}
