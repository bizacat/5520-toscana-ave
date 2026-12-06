/**
 * 5520 Toscana showings backend (Google Apps Script web app).
 * Lives in the Apps Script project of the Google Sheet, next to Emails.js. Setup steps: apps-script/SETUP.md.
 *
 * Everything goes through the website, which calls this script's web address in the background.
 * (Opening a script.google.com link directly fails for anyone signed into several Google accounts.)
 *   GET  ?action=slots                          open times, with booking counts
 *   POST {action:"book", ...}                   a showing request
 *   POST {action:"packet", email}               a buyer packet request from the website form
 *   GET  ?action=cancel&id=&t=[&confirm=1]      cancel from the confirmation email (the site asks first)
 *   GET  ?action=packet&id=&t=                  packet request from the confirmation email
 *   GET  ?action=ics&id=&t=                     calendar file for Apple Calendar
 *
 * Columns are found by their header names, so columns can be moved around in the sheet.
 */

var TZ = "America/Chicago";
var TAB = { showings: "Showings", packets: "Packet requests", windows: "Windows", closed: "Closed dates", settings: "Settings" };
var SHOW_COLS = ["Requested at", "Status", "Showing", "Door code", "Code sent", "Name", "Email", "Phone", "Role", "Agent name", "Agent phone",
  "Brokerage", "TREC license", "Pre-approval", "File", "Notes", "ID", "Token", "Event ID"];
var PACKET_COLS = ["Requested at", "Email", "From", "Replied", "Status", "Booking ID"];
var STATUSES = ["Requested", "Verified", "Done", "Canceled", "Blocked"];
var ROLES = { "buyer-agent": "Buying with an agent", "agent": "Agent", "own": "Buying without an agent" };
var DAY_NAMES = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"];

/* ---------- Setup: run from the Apps Script editor. Safe to run again after updates; it only adds what's missing. ---------- */

function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.setSpreadsheetTimeZone(TZ);
  var p = PropertiesService.getScriptProperties();
  p.setProperty("SHEET_ID", ss.getId());

  var sh = ensureTab_(ss, TAB.showings, SHOW_COLS);
  var c = cols_(sh);
  ["Phone", "Agent phone", "TREC license", "Door code"].forEach(function (n) { colRange_(sh, c[n]).setNumberFormat("@"); });
  colRange_(sh, c["Showing"]).setNumberFormat("ddd mmm d, h:mm am/pm");
  colRange_(sh, c["Requested at"]).setNumberFormat("mmm d, h:mm am/pm");
  colRange_(sh, c["Status"]).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(STATUSES, true).setAllowInvalid(true).build());
  colRange_(sh, c["Code sent"]).setDataValidation(SpreadsheetApp.newDataValidation().requireCheckbox().build());

  var pk = ensureTab_(ss, TAB.packets, PACKET_COLS), pc = cols_(pk);
  colRange_(pk, pc["Requested at"]).setNumberFormat("mmm d, h:mm am/pm");
  colRange_(pk, pc["Replied"]).setDataValidation(SpreadsheetApp.newDataValidation().requireCheckbox().build());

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
  var s1 = ss.getSheetByName("Sheet1");
  if (s1 && ss.getSheets().length > 1 && s1.getLastRow() === 0) ss.deleteSheet(s1);

  if (!p.getProperty("FOLDER_ID")) p.setProperty("FOLDER_ID", DriveApp.createFolder("5520 Toscana pre-approvals").getId());

  // Touch each service once so every permission is approved during setup.
  CalendarApp.getDefaultCalendar();
  MailApp.getRemainingDailyQuota();
  Logger.log("Setup finished.");
}

/** Creates the tab if needed and adds any missing columns in their intended place. */
function ensureTab_(ss, name, headers) {
  var sh = ss.getSheetByName(name) || ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight("bold");
    sh.setFrozenRows(1);
    return sh;
  }
  headers.forEach(function (h, i) {
    var have = cols_(sh);
    if (have[h]) return;
    var after = 0;
    for (var k = i - 1; k >= 0; k--) if (have[headers[k]]) { after = have[headers[k]]; break; }
    if (after) sh.insertColumnAfter(after); else sh.insertColumnBefore(1);
    sh.getRange(1, after + 1).setValue(h).setFontWeight("bold");
  });
  return sh;
}

/* ---------- Helpers ---------- */

function sheet_(name) { return SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty("SHEET_ID")).getSheetByName(name); }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function pad_(n) { return (n < 10 ? "0" : "") + n; }
function f_(d, pattern) { return Utilities.formatDate(d, TZ, pattern); }

/** Header name -> 1-based column number. */
function cols_(sh) {
  var w = Math.max(sh.getLastColumn(), 1), out = {};
  sh.getRange(1, 1, 1, w).getValues()[0].forEach(function (h, i) { if (h !== "") out[String(h).trim()] = i + 1; });
  return out;
}
function colRange_(sh, col) { return sh.getRange(2, col, 999, 1); }

/** All data rows as objects keyed by header, each with its sheet row number in _row. */
function records_(sh) {
  var n = sh.getLastRow() - 1, w = sh.getLastColumn();
  if (n < 1) return [];
  var heads = sh.getRange(1, 1, 1, w).getValues()[0];
  return sh.getRange(2, 1, n, w).getValues().map(function (r, i) {
    var o = { _row: i + 2 }; heads.forEach(function (h, j) { if (h !== "") o[String(h).trim()] = r[j]; }); return o;
  });
}

/** Appends a row from an object keyed by header names. */
function addRecord_(sh, obj) {
  var heads = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  sh.appendRow(heads.map(function (h) { var v = obj[String(h).trim()]; return v === undefined ? "" : v; }));
}

function setField_(sh, row, name, value) { sh.getRange(row, cols_(sh)[name]).setValue(value); }

function settings_() {
  var rows = sheet_(TAB.settings).getDataRange().getValues(), o = {};
  rows.slice(1).forEach(function (r) { o[String(r[0]).trim()] = r[1]; });
  var sl = o["Notice once a window has a booking (hours)"];
  var s = {
    capacity: +o["Groups per half hour"] || 2,
    lead: +o["Notice for an empty window (hours)"] || 2,
    shortLead: (sl === "" || sl == null) ? 0.5 : +sl,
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
  var h = m[3] ? +m[1] % 12 + (/pm/i.test(m[3]) ? 12 : 0) : +m[1];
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

/** Per slot start (ms): real bookings (n), and whether a Blocked row closes it. Canceled rows don't count. */
function occupancy_() {
  var out = {};
  records_(sheet_(TAB.showings)).forEach(function (r) {
    var s = String(r["Status"]).trim(), t = r["Showing"];
    if (s === "Canceled" || !(t instanceof Date)) return;
    var k = t.getTime(), o = out[k] || (out[k] = { n: 0, blocked: false });
    if (s === "Blocked") o.blocked = true; else o.n++;
  });
  return out;
}

/* ---------- Open times ---------- */

function slotsData_() {
  var S = settings_(), occ = occupancy_(), now = new Date();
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
      var start = at_(d.ymd, h), o = occ[start.getTime()] || { n: 0, blocked: false };
      slots.push({ start: start.getTime(), time: f_(start, "h:mm"), ap: f_(start, "a").toLowerCase(), n: o.n, full: o.blocked || o.n >= S.capacity });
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
  var q = (e && e.parameter) || {}, a = q.action || "slots";
  try {
    settings_();
    if (a === "slots") return json_(slotsData_());
    if (a === "cancel") return json_(cancel_(q));
    if (a === "packet") return json_(packetFromEmail_(q));
    if (a === "ics") return json_(ics_(q));
  } catch (err) {
    console.error(err);
    return json_({ ok: false, error: "server" });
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
      if (!limited_("p:" + email.toLowerCase(), 3)) packetRequest_(email, "Website", "");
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
    if (slot.full) return { ok: false, error: "full" };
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

    addRecord_(sheet_(TAB.showings), {
      "Requested at": new Date(), "Status": "Requested", "Showing": start, "Code sent": false, "Name": v.name, "Email": v.email, "Phone": v.phone,
      "Role": ROLES[v.role], "Agent name": v.agentName, "Agent phone": v.agentPhone, "Brokerage": v.brokerage, "TREC license": v.license,
      "Pre-approval": v.role === "own" ? (v.proofHow === "upload" ? "Uploaded" : "Will email") : "", "File": fileUrl,
      "ID": id, "Token": token, "Event ID": ev.getId()
    });
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }

  var link = HOUSE.site + "?id=" + id + "&t=" + token + "&do=";
  var msg = buildConfirmation({
    id: id, role: v.role, name: v.name, email: v.email, phone: v.phone, agentName: v.agentName, agentPhone: v.agentPhone,
    brokerage: v.brokerage, license: v.license, proofHow: v.proofHow, start: start,
    cancelUrl: link + "cancel", icsUrl: link + "calendar", packetUrl: link + "packet"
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

/** The booking matching an id and token from an email link, or null. */
function findBooking_(id, token) {
  if (!id || !token) return null;
  return records_(sheet_(TAB.showings)).filter(function (r) { return String(r["ID"]) === String(id) && String(r["Token"]) === String(token); })[0] || null;
}

/* ---------- Links from the confirmation email (opened on the website, which calls these) ---------- */

function cancel_(q) {
  var rec = findBooking_(q.id, q.t);
  if (!rec || !(rec["Showing"] instanceof Date)) return { ok: false, error: "notfound" };
  var start = rec["Showing"], when = f_(start, "EEEE, MMMM d") + " at " + timeText_(start);
  if (String(rec["Status"]) === "Canceled") return { ok: true, state: "already", when: when };
  if (q.confirm !== "1") return { ok: true, state: "ask", when: when, address: HOUSE.address };
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = sheet_(TAB.showings);
    setField_(sh, rec._row, "Status", "Canceled");
    setField_(sh, rec._row, "Notes", (rec["Notes"] ? rec["Notes"] + " " : "") + "Canceled by visitor " + f_(new Date(), "MMM d h:mm a") + ".");
    try { var ev = CalendarApp.getDefaultCalendar().getEventById(rec["Event ID"]); if (ev) ev.setTitle("Canceled: " + ev.getTitle().replace(/^Canceled: /, "")); } catch (err) { console.error(err); }
  } finally { lock.releaseLock(); }
  notifyOwner_("Canceled: " + f_(start, "EEE MMM d") + " at " + timeText_(start) + ", " + rec["Name"],
    ["Canceled by the visitor.", "Showing: " + when, "Name: " + rec["Name"], "Email: " + rec["Email"], "Phone: " + rec["Phone"],
      rec["Door code"] && "Door code to remove: " + rec["Door code"]]);
  return { ok: true, state: "canceled", when: when };
}

function packetFromEmail_(q) {
  var rec = findBooking_(q.id, q.t);
  if (!rec) return { ok: false, error: "notfound" };
  var email = String(rec["Email"]);
  if (!limited_("p:" + email.toLowerCase(), 3)) packetRequest_(email, "Confirmation email", q.id);
  return { ok: true, email: email };
}

function packetRequest_(email, from, bookingId) {
  var S = settings_();
  addRecord_(sheet_(TAB.packets), { "Requested at": new Date(), "Email": email, "From": from, "Replied": false,
    "Status": S.packet ? "Sent automatically" : "Needs sending", "Booking ID": bookingId || "" });
  if (S.packet) {
    var m = buildPacketEmail(S.packet);
    MailApp.sendEmail({ to: email, subject: m.subject, body: m.text, htmlBody: m.html, name: "5520 Toscana" });
  }
  notifyOwner_("Packet request: " + email, ["A buyer information packet was requested by " + email + " (" + from + ").",
    S.packet ? "It was sent automatically." : "Reply with the packet, then tick Replied in the Packet requests tab."]);
}

function ics_(q) {
  var rec = findBooking_(q.id, q.t);
  if (!rec || !(rec["Showing"] instanceof Date)) return { ok: false, error: "notfound" };
  return { ok: true, ics: buildIcs({ id: q.id, start: rec["Showing"] }) };
}
