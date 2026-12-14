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
 *   GET  ?action=feedback&id=&t=&q=&a=          one-tap survey answer from the follow-up email
 *   POST {action:"comment", id, t, comment}     optional comment after a survey answer
 *
 * sendFollowUps runs every hour (setup installs the trigger). The morning after a showing marked
 * "Code sent" or "Done", it emails the visitor two one-tap questions, the packet link and offer instructions.
 *
 * Columns are found by their header names, so columns can be moved around in the sheet.
 */

var TZ = "America/Chicago";
var TAB = { showings: "Showings", packets: "Packet requests", feedback: "Feedback", windows: "Windows", closed: "Closed dates", settings: "Settings" };
var SHOW_COLS = ["Requested at", "Status", "Date", "Time", "Role", "Buyer name", "Buyer email", "Buyer phone",
  "Agent name", "Agent email", "Agent phone", "Brokerage", "TREC license", "Door code", "Text to send", "Pre-approval", "File", "Notes",
  "Follow-up sent", "ID", "Token", "Event ID"];
var PACKET_COLS = ["Requested at", "Email", "From", "Replied", "Status", "Booking ID"];
var FEEDBACK_COLS = ["Received at", "Showing", "Name", "Email", "Role", "Compared to listing", "Interest", "Comments", "Booking ID"];
var FOLLOW_UP_HOUR = 10;          // 10 a.m. the day after the showing
var FOLLOW_UP_STATUSES = ["Code sent", "Done"];
var STATUSES = ["Requested", "Verified", "Code sent", "Done", "Canceled", "Blocked"];
var ROLES = { "buyer-agent": "Buying with an agent", "agent": "Agent", "own": "Buying without an agent" };
var DAY_NAMES = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"];

/* ---------- Setup: run from the Apps Script editor. Safe to run again after updates; it only adds what's missing. ---------- */

function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.setSpreadsheetTimeZone(TZ);
  var p = PropertiesService.getScriptProperties();
  p.setProperty("SHEET_ID", ss.getId());

  splitShowing_(ss.getSheetByName(TAB.showings));
  dropColumn_(ss.getSheetByName(TAB.showings), "Code sent"); // briefly a checkbox column; Status has "Code sent" instead
  splitPeople_(ss.getSheetByName(TAB.showings));
  var sh = ensureTab_(ss, TAB.showings, SHOW_COLS);
  var c = cols_(sh);
  ["Buyer phone", "Agent phone", "TREC license", "Door code"].forEach(function (n) { colRange_(sh, c[n]).setNumberFormat("@"); });
  colRange_(sh, c["Date"]).setNumberFormat("ddd, mmm d");
  colRange_(sh, c["Time"]).setNumberFormat("h:mm am/pm");
  colRange_(sh, c["Requested at"]).setNumberFormat("mmm d, h:mm am/pm");
  colRange_(sh, c["Follow-up sent"]).setNumberFormat("mmm d, h:mm am/pm");
  fillTexts_(sh, 2, lastDataRow_(sh));
  colRange_(sh, c["Text to send"]).setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP);
  colRange_(sh, c["Status"]).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(STATUSES, true).setAllowInvalid(true).build());

  var pk = ensureTab_(ss, TAB.packets, PACKET_COLS), pc = cols_(pk);
  compact_(sh); compact_(pk);
  var fb = ensureTab_(ss, TAB.feedback, FEEDBACK_COLS);
  colRange_(fb, cols_(fb)["Received at"]).setNumberFormat("mmm d, h:mm am/pm");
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
      ["Website", HOUSE.site, "The site that email links point to"]
    ]);
  }
  ensureSetting_(st, "Follow-up emails", "On", "On or Off. The morning after a showing marked Code sent or Done, the visitor gets two quick questions, the packet link and offer instructions.");
  if (!ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === "sendFollowUps"; })) {
    ScriptApp.newTrigger("sendFollowUps").timeBased().everyHours(1).create();
  }
  var s1 = ss.getSheetByName("Sheet1");
  if (s1 && ss.getSheets().length > 1 && s1.getLastRow() === 0) ss.deleteSheet(s1);

  if (!p.getProperty("FOLDER_ID")) p.setProperty("FOLDER_ID", DriveApp.createFolder("5520 Toscana pre-approvals").getId());

  // Touch each service once so every permission is approved during setup.
  CalendarApp.getDefaultCalendar();
  MailApp.getRemainingDailyQuota();
  Logger.log("Setup finished.");
}

/** First version kept date and time together in one "Showing" column. Splits it into Date and Time. */
function splitShowing_(sh) {
  if (!sh || sh.getLastRow() === 0) return;
  var c = cols_(sh);
  if (!c["Showing"] || c["Date"]) return;
  var col = c["Showing"], n = lastDataRow_(sh) - 1;
  sh.insertColumnAfter(col);
  sh.getRange(1, col).setValue("Date");
  sh.getRange(1, col + 1).setValue("Time").setFontWeight("bold");
  if (n < 1) return;
  var rows = sh.getRange(2, col, n, 1).getValues().map(function (r) {
    var d = r[0];
    return d instanceof Date ? [at_(f_(d, "yyyy-MM-dd"), 0), f_(d, "h:mm a")] : [d, ""];
  });
  sh.getRange(2, col, n, 2).setValues(rows);
}

/**
 * One-time move from shared Name / Email / Phone columns to separate buyer and agent columns.
 * Rows booked by an agent move to the agent columns; everyone else's stay as the buyer's.
 * Then the columns are put in the new order, with Role near the front. Later runs change nothing.
 */
function splitPeople_(sh) {
  if (!sh || sh.getLastRow() === 0) return;
  var c = cols_(sh);
  if (!c["Name"] || c["Buyer name"]) return;
  ["Name", "Email", "Phone"].forEach(function (h) { sh.getRange(1, c[h]).setValue("Buyer " + h.toLowerCase()); });
  if (!c["Agent email"] && c["Agent name"]) { sh.insertColumnAfter(c["Agent name"]); sh.getRange(1, c["Agent name"] + 1).setValue("Agent email").setFontWeight("bold"); }
  c = cols_(sh);
  var n = lastDataRow_(sh) - 1;
  if (n > 0 && c["Role"] && c["Agent name"] && c["Agent phone"]) {
    var w = sh.getLastColumn(), vals = sh.getRange(2, 1, n, w).getValues(), moved = false;
    vals.forEach(function (r) {
      if (String(r[c["Role"] - 1]).trim() !== ROLES.agent) return;
      ["name", "email", "phone"].forEach(function (k) { var from = c["Buyer " + k] - 1, to = c["Agent " + k] - 1; r[to] = r[from]; r[from] = ""; });
      moved = true;
    });
    if (moved) sh.getRange(2, 1, n, w).setValues(vals);
  }
  var pos = 1;
  SHOW_COLS.forEach(function (h) {
    var at = cols_(sh)[h];
    if (!at) return;
    if (at !== pos) sh.moveColumns(sh.getRange(1, at), pos);
    pos++;
  });
}

/* ---------- Door code text ---------- */

/**
 * Sheets runs this on every edit made by hand. When a door code (or anything else in the row) changes,
 * "Text to send" is rewritten to match. Editing the text cell itself is left alone.
 */
function onEdit(e) {
  var rng = e && e.range, sh = rng && rng.getSheet();
  if (!sh || sh.getName() !== TAB.showings) return;
  var c = cols_(sh);
  if (!c["Text to send"] || (rng.getNumColumns() === 1 && rng.getColumn() === c["Text to send"])) return;
  var r0 = Math.max(2, rng.getRow()), r1 = rng.getLastRow();
  if (r1 >= r0 && r1 - r0 < 500) fillTexts_(sh, r0, r1);
}

/** Rewrites "Text to send" for rows r0..r1. Blank until the row has a door code. */
function fillTexts_(sh, r0, r1) {
  var col = cols_(sh)["Text to send"];
  if (!col || r1 < r0) return;
  records_(sh).forEach(function (rec) {
    if (rec._row < r0 || rec._row > r1) return;
    var text = codeText_(rec);
    if (String(rec["Text to send"] || "") !== text) sh.getRange(rec._row, col).setValue(text);
  });
}

/**
 * The text that goes with the door code. When there is an agent (an agent booked, or a buyer booked with one),
 * it goes to the agent: their first name, the buyer's full name, and thanks for showing the house.
 * A buyer without an agent gets it addressed to them by first name.
 */
function codeText_(rec) {
  var code = String(rec["Door code"] || "").trim(), start = rec._start;
  if (!code || !(start instanceof Date) || isNaN(start)) return "";
  var role = String(rec["Role"] || "").trim(), agent = role === ROLES.agent || (role === ROLES["buyer-agent"] && String(rec["Agent name"] || "").trim());
  var first = String((agent ? rec["Agent name"] : rec["Name"]) || "").trim().split(/\s+/)[0];
  var other = agent ? String(rec["Buyer name"] || "").trim() : "";
  return [
    "Hi" + (first ? " " + first : "") + ", this is Tina, the owner at 5520 Toscana Ave. Here is the door code for your showing" +
      (other ? " with " + other : "") + " on " + f_(start, "EEE, MMM d") + " at " + f_(start, "h:mm a") + ":",
    "", code, "",
    "Just enter the code on the front door smart lock and then press the unlock button (bottom right).",
    "",
    "You'll have " + HOUSE.minutes + " minutes in the house, with a 5 minute buffer if you arrive early or need a few extra minutes. " +
      "The door locks automatically after a few minutes, so please make sure it's fully shut behind you when you leave.",
    "",
    (agent ? "Thanks for showing the house" : "Thanks for coming to see the house") + ", and let me know if you have any questions."
  ].join("\n");
}

function ensureSetting_(st, name, value, note) {
  var have = st.getDataRange().getValues().some(function (r) { return String(r[0]).trim() === name; });
  if (!have) st.getRange(lastDataRow_(st) + 1, 1, 1, 3).setValues([[name, value, note]]);
}

function dropColumn_(sh, name) {
  if (!sh || sh.getLastRow() === 0) return;
  var c = cols_(sh)[name];
  if (c) sh.deleteColumn(c);
}

/** Moves rows that ended up far below the others (after an empty stretch) back up under them. */
function compact_(sh) {
  var last = lastDataRow_(sh);
  if (last < 3) return;
  var w = sh.getLastColumn(), vals = sh.getRange(2, 1, last - 1, w).getValues();
  var keep = vals.filter(function (r) { return !blank_(r); });
  if (keep.length === vals.length) return;
  while (keep.length < vals.length) keep.push(vals[0].map(function () { return ""; }));
  sh.getRange(2, 1, vals.length, w).setValues(keep);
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
function colRange_(sh, col) { return sh.getRange(2, col, Math.max(sh.getMaxRows() - 1, 1), 1); }

/** Empty cells and unticked checkboxes both count as blank. */
function blank_(r) { return r.every(function (v) { return v === "" || v === false || v == null; }); }

/** The last row with real content. Unticked checkboxes run to the bottom of the sheet, so getLastRow alone isn't enough. */
function lastDataRow_(sh) {
  var n = sh.getLastRow();
  if (n < 2) return n;
  var vals = sh.getRange(1, 1, n, Math.max(sh.getLastColumn(), 1)).getValues();
  while (n > 1 && blank_(vals[n - 1])) n--;
  return n;
}

/** All data rows as objects keyed by header, each with its sheet row number in _row.
 *  Showings rows also get _start: the showing's date and time as one moment, or null. */
function records_(sh) {
  var n = lastDataRow_(sh) - 1, w = sh.getLastColumn();
  if (n < 1) return [];
  var heads = sh.getRange(1, 1, 1, w).getValues()[0], rng = sh.getRange(2, 1, n, w), shown = rng.getDisplayValues();
  return rng.getValues().map(function (r, i) {
    var o = { _row: i + 2 }, d = {};
    heads.forEach(function (h, j) { if (h !== "") { o[String(h).trim()] = r[j]; d[String(h).trim()] = shown[i][j]; } });
    o._start = startOf_(o, d);
    /* Showings rows: Name, Email and Phone mean whoever booked, the agent when an agent booked. */
    if (!("Name" in o) && "Buyer name" in o) { var p = String(o["Role"]).trim() === ROLES.agent ? "Agent " : "Buyer ";
      o["Name"] = o[p + "name"]; o["Email"] = o[p + "email"]; o["Phone"] = o[p + "phone"]; }
    return o;
  });
}

/** Combines the Date and Time cells. Accepts real dates and times, or typed text like "12/8" and "5:00 PM". */
function startOf_(o, shown) {
  if (o["Showing"] instanceof Date) return o["Showing"];
  var d = o["Date"], ymd = null;
  if (d instanceof Date) ymd = f_(d, "yyyy-MM-dd");
  else if (String(d).trim()) {
    var txt = String(d).trim().replace(/^[A-Za-z]{3,9},?\s+/, ""), now = new Date(), t;
    if (/\d{4}/.test(txt)) t = new Date(txt);
    else { // No year typed: this year, or next year if that date has already passed by months (typing 1/5 in December)
      t = new Date(txt.replace(/^(\d{1,2})[\/\-](\d{1,2})$/, "$1/$2") + "/" + now.getFullYear());
      if (isNaN(t)) t = new Date(txt + " " + now.getFullYear());
      if (!isNaN(t) && now - t > 180 * 864e5) t.setFullYear(t.getFullYear() + 1);
    }
    if (t && !isNaN(t)) ymd = t.getFullYear() + "-" + pad_(t.getMonth() + 1) + "-" + pad_(t.getDate());
  }
  var h = hourOf_(shown["Time"] || "");
  return ymd && h != null ? at_(ymd, h) : null;
}

/** Writes a row under the last real row, from an object keyed by header names. */
function addRecord_(sh, obj) {
  var w = sh.getLastColumn(), heads = sh.getRange(1, 1, 1, w).getValues()[0];
  sh.getRange(lastDataRow_(sh) + 1, 1, 1, w).setValues([heads.map(function (h) { var v = obj[String(h).trim()]; return v === undefined ? "" : v; })]);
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
    // The old GitHub Pages address only forwards now, so links never point there even if the sheet still has it.
    site: /github\.io/i.test(String(o["Website"] || "")) ? HOUSE.site : String(o["Website"] || HOUSE.site).trim(),
    followUp: !/^(off|no|false)$/i.test(String(o["Follow-up emails"] == null ? "On" : o["Follow-up emails"]).trim())
  };
  if (!/\/$/.test(s.site)) s.site += "/";
  HOUSE.site = s.site;
  HOUSE.logo = s.site + "assets/email-plant.png";
  return s;
}

/** "5:00 PM" or "17:00" -> 17; "5:30 PM" -> 17.5 */
function hourOf_(v) {
  var m = String(v).trim().match(/^(\d{1,2})(?::(\d{2}))?(?::\d{2})?\s*(am|pm|a\.m\.|p\.m\.)?$/i);
  if (!m) return null;
  var h = m[3] ? +m[1] % 12 + (/p/i.test(m[3]) ? 12 : 0) : +m[1];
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
    var s = String(r["Status"]).trim(), t = r._start;
    if (s === "Canceled" || !t) return;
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
    if (a === "feedback") return json_(feedback_(q));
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
    // Bots: they fill in the hidden "website" field, or send a form within seconds of the page loading.
    // Real people see nothing unusual; the bot is told it worked, and nothing is saved or emailed.
    var tooFast = typeof body.elapsed === "number" && body.elapsed < (body.action === "book" ? 4000 : 1500);
    if ((body.action === "book" || body.action === "packet") && (body.website || tooFast)) {
      console.log("Screened out a likely bot: " + (body.website ? "hidden field filled" : "sent " + body.elapsed + " ms after loading") + ", " + body.action + ", " + (body.email || ""));
      return json_({ ok: true });
    }
    if (body.action === "book") return json_(book_(body));
    if (body.action === "packet") {
      var email = String(body.email || "").trim();
      if (!/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(email)) return json_({ ok: false, error: "invalid" });
      if (!limited_("p:" + email.toLowerCase(), 3)) packetRequest_(email, "Website", "");
      return json_({ ok: true });
    }
    if (body.action === "comment") return json_(comment_(body));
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
    agentName: String(b.agentName || "").trim(), agentPhone: String(b.agentPhone || "").trim(), agentEmail: String(b.agentEmail || "").trim(),
    buyerName: String(b.buyerName || "").trim().slice(0, 80),
    brokerage: String(b.brokerage || "").trim(), license: String(b.license || "").trim(),
    proofHow: b.proofHow === "upload" ? "upload" : "email", start: +b.start
  };
  var bad = !NAME.test(v.name) || !EMAIL.test(v.email) || !PHONE.test(v.phone) || !ROLES[v.role] ||
    (v.role === "buyer-agent" && (!NAME.test(v.agentName) || !PHONE.test(v.agentPhone) || (v.agentEmail && !EMAIL.test(v.agentEmail)))) ||
    (v.role === "agent" && (!v.brokerage || !v.license)) ||
    (v.role === "own" && v.proofHow === "upload" && !(b.file && b.file.data));
  if (bad) return { ok: false, error: "invalid" };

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

    var who = v.role === "buyer-agent" ? v.name + " with " + v.agentName : v.role === "agent" ? (v.buyerName ? v.buyerName + " with " + v.name : v.name + " (agent)") : v.name + " (no agent)";
    var ev = CalendarApp.getDefaultCalendar().createEvent("Showing: " + who, start, end, {
      location: HOUSE.address,
      description: [v.email, v.phone, ROLES[v.role], v.agentPhone && "Agent: " + v.agentPhone, v.agentEmail, v.brokerage, v.license && "TREC " + v.license].filter(Boolean).join("\n")
    });

    addRecord_(sheet_(TAB.showings), {
      "Requested at": new Date(), "Status": "Requested", "Date": at_(f_(start, "yyyy-MM-dd"), 0), "Time": f_(start, "h:mm a"), "Role": ROLES[v.role],
      "Buyer name": v.role === "agent" ? v.buyerName : v.name, "Buyer email": v.role === "agent" ? "" : v.email, "Buyer phone": v.role === "agent" ? "" : v.phone,
      "Agent name": v.role === "agent" ? v.name : v.agentName, "Agent email": v.role === "agent" ? v.email : v.agentEmail,
      "Agent phone": v.role === "agent" ? v.phone : v.agentPhone, "Brokerage": v.brokerage, "TREC license": v.license,
      "Pre-approval": v.role === "own" ? (v.proofHow === "upload" ? "Uploaded" : "Will email") : "", "File": fileUrl,
      "ID": id, "Token": token, "Event ID": ev.getId()
    });
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }

  var link = HOUSE.site + "?id=" + id + "&t=" + token + "&do=";
  var msg = buildConfirmation({
    id: id, role: v.role, name: v.name, email: v.email, phone: v.phone, agentName: v.agentName, agentPhone: v.agentPhone, agentEmail: v.agentEmail, buyerName: v.buyerName,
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
    v.agentName && "Agent: " + v.agentName + ", " + v.agentPhone + (v.agentEmail ? ", " + v.agentEmail : ""),
    v.buyerName && "Buyer: " + v.buyerName,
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
  if (!rec || !rec._start) return { ok: false, error: "notfound" };
  var start = rec._start, when = f_(start, "EEEE, MMMM d") + " at " + timeText_(start);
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
  if (!rec || !rec._start) return { ok: false, error: "notfound" };
  return { ok: true, ics: buildIcs({ id: q.id, start: rec._start }) };
}

/* ---------- Follow-up after a showing ---------- */

/** 10 a.m. the day after the showing. */
function followUpAt_(start) { return at_(addDays_(f_(start, "yyyy-MM-dd"), 1).ymd, FOLLOW_UP_HOUR); }

/** Why a Showings row would not get a follow-up right now, or "" when it is ready to send. */
function followUpSkip_(r, now) {
  var status = String(r["Status"]).trim();
  if (FOLLOW_UP_STATUSES.indexOf(status) < 0) return "Status is \"" + status + "\", not Code sent or Done";
  if (!r._start) return "Date or Time is missing or not readable";
  if (r["Follow-up sent"]) return "already sent " + (r["Follow-up sent"] instanceof Date ? f_(r["Follow-up sent"], "EEE MMM d, h:mm a") : r["Follow-up sent"]) + " (clear Follow-up sent to send again)";
  var due = followUpAt_(r._start);
  if (now < due.getTime()) return "not due until " + f_(due, "EEE MMM d, h:mm a");
  if (now - due.getTime() > 3 * 864e5) return "showing was more than 3 days ago (follow-ups only go out within 3 days of " + f_(due, "EEE MMM d, h:mm a") + ")";
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(String(r["Email"]).trim())) return "Email doesn't look valid";
  if (!r["ID"] || !r["Token"]) return "ID or Token is empty, so the answer links wouldn't work";
  return "";
}

/** Runs every hour. Sends each due follow-up once, and stamps "Follow-up sent".
 *  Run it by hand from the editor to send now; the execution log lists every row and why it was or wasn't sent. */
function sendFollowUps() {
  var S = settings_();
  if (!S.followUp) { console.log("Follow-up emails are Off in Settings."); return; }
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) { console.log("Another run is in progress. Try again in a minute."); return; }
  try {
    var sh = sheet_(TAB.showings), now = Date.now(), quota = MailApp.getRemainingDailyQuota();
    console.log("Emails left today: " + quota);
    records_(sh).forEach(function (r) {
      if ((!r["Name"] && !r["Status"]) || String(r["Status"]).trim() === "Blocked") return;
      var who = "Row " + r._row + " (" + (r["Name"] || "no name") + ")";
      var skip = followUpSkip_(r, now) || (quota < 5 ? "daily email limit almost used up" : "");
      if (skip) { console.log(who + ": skipped, " + skip + "."); return; }
      var link = HOUSE.site + "?id=" + r["ID"] + "&t=" + r["Token"] + "&do=";
      var m = buildFollowUp({ role: Object.keys(ROLES).filter(function (k) { return ROLES[k] === r["Role"]; })[0] || "", name: r["Name"], start: r._start,
        feedbackUrl: link + "feedback", packetUrl: link + "packet" });
      MailApp.sendEmail({ to: String(r["Email"]).trim(), subject: m.subject, body: m.text, htmlBody: m.html, name: "5520 Toscana" });
      setField_(sh, r._row, "Follow-up sent", new Date());
      quota--;
      console.log(who + ": sent to " + r["Email"] + ".");
    });
  } finally { lock.releaseLock(); }
}

/** The Feedback row for a booking, creating it on the first answer. */
function feedbackRow_(rec) {
  var fb = sheet_(TAB.feedback);
  var row = records_(fb).filter(function (r) { return String(r["Booking ID"]) === String(rec["ID"]); })[0];
  if (row) return { sh: fb, row: row };
  addRecord_(fb, { "Received at": new Date(), "Showing": f_(rec._start, "EEE MMM d") + ", " + timeText_(rec._start), "Name": rec["Name"],
    "Email": rec["Email"], "Role": rec["Role"], "Booking ID": rec["ID"] });
  return { sh: fb, row: records_(fb).filter(function (r) { return String(r["Booking ID"]) === String(rec["ID"]); })[0] };
}

/** What has been answered so far, as survey keys. */
function feedbackState_(row) {
  var out = {};
  Object.keys(SURVEY).forEach(function (k) {
    var hit = SURVEY[k].answers.filter(function (a) { return a[1] === String(row[SURVEY[k].col] || ""); })[0];
    out[k] = hit ? hit[0] : "";
  });
  return out;
}

function feedback_(q) {
  var rec = findBooking_(q.id, q.t);
  if (!rec || !rec._start) return { ok: false, error: "notfound" };
  var survey = SURVEY[q.q], ans = survey && survey.answers.filter(function (a) { return a[0] === q.a; })[0];
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  var fr, changed = false;
  try {
    fr = feedbackRow_(rec);
    if (ans && String(fr.row[survey.col] || "") !== ans[1]) {
      setField_(fr.sh, fr.row._row, survey.col, ans[1]);
      setField_(fr.sh, fr.row._row, "Received at", new Date());
      fr.row[survey.col] = ans[1];
      changed = true;
    }
  } finally { lock.releaseLock(); }
  if (changed) notifyOwner_("Feedback: " + rec["Name"] + ", " + ans[1], [
    survey.ask + " " + ans[1], "Showing: " + f_(rec._start, "EEEE, MMMM d") + " at " + timeText_(rec._start),
    "Name: " + rec["Name"], "Email: " + rec["Email"], "Phone: " + rec["Phone"], "Type: " + rec["Role"]]);
  return { ok: true, name: String(rec["Name"]).split(" ")[0], when: f_(rec._start, "EEEE, MMMM d"), agent: rec["Role"] === ROLES.agent,
    answers: feedbackState_(fr.row), commented: !!fr.row["Comments"] };
}

function comment_(b) {
  var rec = findBooking_(b.id, b.t), text = String(b.comment || "").trim().slice(0, 2000);
  if (!rec || !rec._start) return { ok: false, error: "notfound" };
  if (!text) return { ok: false, error: "invalid" };
  if (limited_("c:" + rec["ID"], 5)) return { ok: false, error: "limit" };
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var fr = feedbackRow_(rec), old = String(fr.row["Comments"] || "");
    setField_(fr.sh, fr.row._row, "Comments", old ? old + "\n" + text : text);
    setField_(fr.sh, fr.row._row, "Received at", new Date());
  } finally { lock.releaseLock(); }
  notifyOwner_("Feedback comment: " + rec["Name"], [text, "", "Showing: " + f_(rec._start, "EEEE, MMMM d") + " at " + timeText_(rec._start),
    "Email: " + rec["Email"], "Phone: " + rec["Phone"]]);
  return { ok: true };
}
