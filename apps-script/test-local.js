// Runs Code.js against stand-ins for Google's services, to catch bugs before setup.
// Run: node apps-script/test-local.js
const fs = require("fs"), path = require("path"), vm = require("vm"), assert = require("assert");

function parts(d, tz) {
  const o = {};
  new Intl.DateTimeFormat("en-US", { timeZone: tz, year: "numeric", month: "2-digit", day: "2-digit", hour: "numeric", hour12: false, minute: "2-digit",
    weekday: "long", timeZoneName: "longOffset" }).formatToParts(d).forEach(p => o[p.type] = p.value);
  return o;
}
function formatDate(d, tz, pat) {
  const p = parts(d, tz), H = +p.hour % 24, h12 = H % 12 || 12;
  const mon = new Intl.DateTimeFormat("en-US", { timeZone: tz, month: "long" }).format(d);
  const off = (p.timeZoneName.replace("GMT", "") || "+00:00");
  const map = { yyyy: p.year, MMMM: mon, MMM: mon.slice(0, 3), MM: p.month, dd: p.day, d: String(+p.day), EEEE: p.weekday, EEE: p.weekday.slice(0, 3),
    HH: String(H).padStart(2, "0"), h: String(h12), mm: p.minute, a: H < 12 ? "AM" : "PM", XXX: off };
  return pat.replace(/yyyy|MMMM|MMM|MM|dd|d|EEEE|EEE|HH|h|mm|a|XXX/g, t => map[t]);
}

class Sheet {
  constructor(name) { this.name = name; this.rows = []; }
  // Like Sheets: a cell holding FALSE (an unticked checkbox) counts as content.
  getLastRow() { let n = this.rows.length; while (n && !(this.rows[n - 1] || []).some(v => v !== "" && v != null)) n--; return n; }
  getMaxRows() { return Math.max(1000, this.rows.length); }
  getLastColumn() { return Math.max(0, ...this.rows.map(r => r.length)); }
  insertColumnAfter(c) { this.rows.forEach(r => r.splice(c, 0, "")); }
  deleteColumn(c) { this.rows.forEach(r => r.splice(c - 1, 1)); }
  insertColumnBefore(c) { this.rows.forEach(r => r.splice(c - 1, 0, "")); }
  // Like Sheets: dest is the column's index before the move.
  moveColumns(rng, dest) { const c = rng.getColumn(); this.rows.forEach(r => { while (r.length < c) r.push(""); const [x] = r.splice(c - 1, 1); r.splice(dest > c ? dest - 2 : dest - 1, 0, x); }); }
  getRange(r, c, nr = 1, nc = 1) {
    const sh = this;
    return {
      setValues(v) { v.forEach((row, i) => row.forEach((x, j) => { (sh.rows[r - 1 + i] ||= [])[c - 1 + j] = x; })); return this; },
      setValue(x) { (sh.rows[r - 1] ||= [])[c - 1] = x; return this; },
      getDisplayValues() { return this.getValues().map(r => r.map(v => v instanceof Date ? formatDate(v, "America/Chicago", "MM/dd/yyyy") : String(v))); },
      getValues() { return Array.from({ length: nr }, (_, i) => Array.from({ length: nc }, (_, j) => (sh.rows[r - 1 + i] || [])[c - 1 + j] ?? "")); },
      setFontWeight() { return this; }, setNumberFormat() { return this; }, setWrapStrategy() { return this; }, getColumn: () => c,
      getRow: () => r, getLastRow: () => r + nr - 1, getNumColumns: () => nc, getSheet: () => sh,
      setDataValidation(v) { if (v && v.checkbox) for (let i = 0; i < nr; i++) { const row = (sh.rows[r - 1 + i] ||= []); if (row[c - 1] == null || row[c - 1] === "") row[c - 1] = false; } return this; }
    };
  }
  getDataRange() { const w = Math.max(...this.rows.map(r => r.length), 1); const g = this.getRange(1, 1, this.rows.length, w);
    return { getValues: g.getValues, getDisplayValues: () => g.getValues().map(r => r.map(String)) }; }
  appendRow(r) { this.rows[this.getLastRow()] = r; }
  setFrozenRows() {}
  getName() { return this.name; }
}
const sheets = {};
const ss = { getId: () => "SHEET", getUrl: () => "https://sheet", setSpreadsheetTimeZone() {}, getSheetByName: n => sheets[n] || null,
  insertSheet: n => (sheets[n] = new Sheet(n)), getSheets: () => Object.values(sheets), deleteSheet: s => delete sheets[s.name] };
const props = {}, cache = {}, mail = [], events = [], files = [], triggers = [];
const ctx = {
  console, JSON, Math, Date, String, Number, Object, Array, RegExp, Intl, parseInt,
  SpreadsheetApp: { WrapStrategy: { CLIP: "clip" }, getActiveSpreadsheet: () => ss, openById: () => ss, newDataValidation: () => ({ requireValueInList() { return this; }, requireCheckbox() { this.cb = true; return this; }, setAllowInvalid() { return this; }, build() { return { checkbox: !!this.cb }; } }), flush() {} },
  PropertiesService: { getScriptProperties: () => ({ getProperty: k => props[k], setProperty: (k, v) => props[k] = v }) },
  DriveApp: { createFolder: () => ({ getId: () => "FOLDER" }), getFolderById: () => ({ createFile: b => (files.push(b), { getUrl: () => "https://drive/file" }) }) },
  CalendarApp: { getDefaultCalendar: () => ({ createEvent: (t, s, e, o) => (events.push({ t, s, e, o }), { getId: () => "EV" + events.length }),
    getEventById: id => ({ getTitle: () => events[+id.slice(2) - 1].t, setTitle: t => events[+id.slice(2) - 1].t = t }) }) },
  MailApp: { sendEmail: m => mail.push(m), getRemainingDailyQuota: () => 100 },
  Session: { getEffectiveUser: () => ({ getEmail: () => "owner@example.com" }) },
  LockService: { getScriptLock: () => ({ waitLock() {}, tryLock: () => true, releaseLock() {} }) },
  CacheService: { getScriptCache: () => ({ get: k => cache[k], put: (k, v) => cache[k] = v }) },
  Utilities: { formatDate, getUuid: () => Math.random().toString(16).slice(2) + "-abcd-ef01", base64Decode: s => Buffer.from(s, "base64"),
    newBlob: (bytes, type, name) => ({ getBytes: () => bytes, type, name }) },
  ContentService: { MimeType: { JSON: "json", ICAL: "ical" }, createTextOutput: t => ({ text: t, setMimeType() { return this; }, downloadAsFile() { return this; } }) },
  HtmlService: { createHtmlOutput: h => ({ html: h, setTitle() { return this; }, addMetaTag() { return this; } }) },
  ScriptApp: { getService: () => ({ getUrl: () => "https://script/exec" }), getProjectTriggers: () => triggers,
    newTrigger: fn => ({ timeBased() { return this; }, everyHours() { return this; }, create() { triggers.push({ getHandlerFunction: () => fn }); } }) },
  Logger: { log() {} }
};
vm.createContext(ctx);
for (const f of ["Emails.js", "Code.js"]) vm.runInContext(fs.readFileSync(path.join(__dirname, f), "utf8"), ctx, { filename: f });

// An existing sheet from the first version: one Showing column, and one row that landed far down below the checkboxes.
sheets.Showings = new Sheet("Showings");
const oldHead = ["Requested at", "Status", "Showing", "Door code", "Code sent", "Name", "Email", "Phone", "Role", "Agent name", "Agent phone", "Brokerage", "TREC license", "Pre-approval", "File", "Notes", "ID", "Token", "Event ID"];
const oldRow = oldHead.map(h => ({ "Requested at": new Date(), Status: "Canceled", Showing: new Date("2026-12-10T17:00:00-06:00"), "Code sent": false, Name: "Old Test", Email: "old@example.com", Phone: "512-555-0100", Role: "Agent", "Agent name": "", ID: "old1", Token: "tok" })[h] ?? "");
sheets.Showings.rows = [oldHead];
for (let i = 2; i <= 1000; i++) sheets.Showings.rows.push(oldHead.map(h => h === "Code sent" ? false : ""));
sheets.Showings.rows.push(oldRow);
ctx.setup();
assert.deepStrictEqual(sheets.Showings.rows[0].slice(0, 11), ["Requested at", "Status", "Date", "Time", "Role", "Buyer name", "Buyer email", "Buyer phone", "Agent name", "Agent email", "Agent phone"], "Showing split into Date and Time, Code sent removed, people split, Role moved up");
assert.deepStrictEqual(sheets.Showings.rows[0], ["Requested at", "Status", "Date", "Time", "Role", "Buyer name", "Buyer email", "Buyer phone", "Agent name", "Agent email", "Agent phone", "Brokerage", "TREC license", "Door code", "Text to send", "Pre-approval", "File", "Notes", "Follow-up sent", "ID", "Token", "Event ID"], "full new column order");
{ const H = sheets.Showings.rows[0], r = sheets.Showings.rows.find(x => x[H.indexOf("ID")] === "old1");
  assert.deepStrictEqual([r[H.indexOf("Agent name")], r[H.indexOf("Agent email")], r[H.indexOf("Agent phone")], r[H.indexOf("Buyer name")]], ["Old Test", "old@example.com", "512-555-0100", ""], "agent's own details moved to the agent columns"); }
const H0 = sheets.Showings.rows[0];
assert.strictEqual(sheets.Showings.rows[1][H0.indexOf("ID")], "old1", "stray row moved up to row 2");
assert.strictEqual(sheets.Showings.rows[1][H0.indexOf("Time")], "5:00 PM", "time copied out");
assert.strictEqual(formatDate(sheets.Showings.rows[1][H0.indexOf("Date")], "America/Chicago", "yyyy-MM-dd HH:mm"), "2026-12-10 00:00", "date kept, time dropped");
ctx.setup();
assert.strictEqual(sheets.Showings.rows[0].length, 22, "running setup twice adds nothing");
assert.ok(!sheets.Showings.rows.slice(1).some(r => r.includes(false)), "no checkboxes left in Showings");
assert.strictEqual(sheets["Packet requests"].rows[999][sheets["Packet requests"].rows[0].indexOf("Replied")], false, "Replied checkboxes fill the column, like in Sheets");
assert.deepStrictEqual(Object.keys(sheets).sort(), ["Closed dates", "Feedback", "Packet requests", "Settings", "Showings", "Windows"]);
assert.strictEqual(triggers.length, 1, "hourly follow-up trigger installed once");
assert.strictEqual(sheets.Settings.rows.filter(r => r[0] === "Follow-up emails").length, 1, "follow-up setting added once");

const slots = JSON.parse(ctx.doGet({ parameter: {} }).text);
assert.ok(slots.ok, "slots ok");
console.log("Days:", slots.days.map(d => d.label + " " + d.range + " (" + d.slots.length + " slots)").join(" | "));
assert.ok(slots.days.length >= 3, "at least three showing days in a week");
const later = slots.days.find(d => d.slots[0].start - Date.now() > 3 * 864e5);
const s0 = later.slots[0];

const post = b => JSON.parse(ctx.doPost({ postData: { contents: JSON.stringify(b) } }).text);
const person = { elapsed: 30000, action: "book", name: "Jane Doe", email: "jane@example.com", phone: "512-555-0123", role: "agent", brokerage: "Example Realty", license: "0123456", start: s0.start };
assert.deepStrictEqual(post({ ...person, name: "Jane" }), { ok: false, error: "invalid" }, "one-word name rejected");
assert.deepStrictEqual(post({ ...person, website: "spam" }), { ok: true }, "honeypot accepted silently");
assert.deepStrictEqual(post({ ...person, elapsed: 900 }), { ok: true }, "instant submit accepted silently");
assert.strictEqual(ctx.lastDataRow_(sheets.Showings), 2, "honeypot and instant submit did not book");
assert.deepStrictEqual(post(person), { ok: true });
assert.deepStrictEqual(post({ ...person, email: "sam@example.com", name: "Sam Lee" }), { ok: true });
assert.deepStrictEqual(post({ ...person, email: "kim@example.com", name: "Kim Ray" }), { ok: false, error: "full" }, "third group refused");
const own = { action: "book", name: "Pat Low", email: "pat@example.com", phone: "512-555-0144", role: "own", proofHow: "upload",
  file: { name: "letter.pdf", type: "application/pdf", data: Buffer.from("%PDF test").toString("base64") }, start: later.slots[1].start };
assert.deepStrictEqual(post(own), { ok: true });
assert.strictEqual(files.length, 1, "upload saved");

const again = JSON.parse(ctx.doGet({ parameter: { action: "slots" } }).text);
const day = again.days.find(d => d.date === later.date);
assert.strictEqual(day.slots[0].n, 2, "counts reflect bookings");

const confirm = mail.find(m => m.to === "pat@example.com");
assert.ok(/Showing requested/.test(confirm.subject) && confirm.attachments.length === 1, "confirmation with calendar file");
assert.ok(mail.some(m => m.to === "owner@example.com" && /New showing/.test(m.subject)), "owner notified");

const H = sheets.Showings.rows[0], col = n => H.indexOf(n);
const row = sheets.Showings.rows[2];
assert.strictEqual(row[col("Agent name")], "Jane Doe", "agent booking fills the agent columns");
assert.strictEqual(row[col("Agent email")], "jane@example.com");
assert.strictEqual(row[col("Buyer email")], "", "no buyer email for an agent booking");
assert.strictEqual(row[col("Agent name")], "Jane Doe", "new booking lands right under the last real row, not below the checkboxes");
const id = row[col("ID")], t = row[col("Token")];
const get = q => JSON.parse(ctx.doGet({ parameter: q }).text);
const m1 = mail.find(m => m.to === "jane@example.com");
assert.ok(m1.htmlBody.includes("https://www.5520toscana.com/?id=") && !m1.htmlBody.includes("script/exec"), "email links go to the website");
assert.strictEqual(get({ action: "cancel", id, t }).state, "ask", "cancel asks first");
assert.strictEqual(sheets.Showings.rows[2][col("Status")], "Requested", "not canceled before confirming");
assert.strictEqual(get({ action: "cancel", id, t, confirm: "1" }).state, "canceled");
assert.strictEqual(get({ action: "cancel", id, t, confirm: "1" }).state, "already");
assert.strictEqual(sheets.Showings.rows[2][col("Status")], "Canceled", "status updated, row kept");
assert.ok(/^Canceled: /.test(events[0].t), "calendar event marked");
const freed = JSON.parse(ctx.doGet({ parameter: {} }).text).days.find(d => d.date === later.date);
assert.strictEqual(freed.slots[0].n, 1, "canceled slot opens up");

assert.strictEqual(get({ action: "packet", id, t }).email, "jane@example.com");
assert.strictEqual(sheets["Packet requests"].rows[1][1], "jane@example.com", "packet request logged in row 2");
assert.ok(mail.some(m => m.to === "owner@example.com" && /Packet request/.test(m.subject)), "owner told about packet request");
assert.deepStrictEqual(post({ action: "packet", email: "lee@example.com" }), { ok: true });
assert.strictEqual(sheets["Packet requests"].rows[2][1], "lee@example.com", "website packet request in row 3");
assert.ok(/BEGIN:VCALENDAR/.test(get({ action: "ics", id, t }).ics));
assert.strictEqual(get({ action: "cancel", id, t: "wrong" }).error, "notfound", "bad token refused");

// A Blocked row closes a slot without showing as booked. Typed by hand: date as a real date or as text, time as text.
const lastDay = () => JSON.parse(ctx.doGet({ parameter: {} }).text).days.slice(-1)[0];
const bs = lastDay().slots[2], bs3 = lastDay().slots[3];
const typed = (date, time) => H.map(h => h === "Status" ? "Blocked" : h === "Date" ? date : h === "Time" ? time : "");
ctx.addRecord_(sheets.Showings, Object.fromEntries(typed(ctx.at_(formatDate(new Date(bs.start), "America/Chicago", "yyyy-MM-dd"), 0), formatDate(new Date(bs.start), "America/Chicago", "h:mm a")).map((v, i) => [H[i], v])));
ctx.addRecord_(sheets.Showings, Object.fromEntries(typed(formatDate(new Date(bs3.start), "America/Chicago", "MM/dd"), formatDate(new Date(bs3.start), "America/Chicago", "h:mm a").toLowerCase()).map((v, i) => [H[i], v])));
const after = lastDay().slots[2], after3 = lastDay().slots[3];
assert.deepStrictEqual([after.n, after.full], [0, true], "blocked slot is full with no bookings shown");
assert.deepStrictEqual([after3.n, after3.full], [0, true], "typed text date like 12/13 works too");
assert.deepStrictEqual(post({ ...person, start: bs.start, email: "zed@example.com", name: "Zed Ash" }), { ok: false, error: "full" }, "blocked slot refuses bookings");

// Follow-up: only for "Code sent" or "Done", the morning after, once.
const patRow = sheets.Showings.rows.find(r => r[col("Buyer name")] === "Pat Low"), patR = sheets.Showings.rows.indexOf(patRow) + 1;
{ // Door code text: typing a code fills "Text to send" for that row.
  const H = sheets.Showings.rows[0], ci = h => H.indexOf(h), sh = sheets.Showings;
  const textFor = (r, code) => { sh.rows[r - 1][ci("Door code")] = code; ctx.onEdit({ range: sh.getRange(r, ci("Door code") + 1) }); return sh.rows[r - 1][ci("Text to send")]; };
  const ownText = textFor(patR, "4821");
  assert.ok(/^Hi Pat, this is Tina, the owner at 5520 Toscana Ave\. Here is the door code for your showing on \w{3}, \w{3} \d+ at \d+:\d\d [AP]M:\n\n4821\n/.test(ownText), "own buyer: first name, no 'with'");
  assert.ok(/Thanks for coming to see the house/.test(ownText));
  const jr = sh.rows.findIndex(x => x[ci("Agent name")] === "Jane Doe") + 1;
  sh.rows[jr - 1][ci("Buyer name")] = "Chris Buyer";
  const agentText = textFor(jr, "1234");
  assert.ok(/^Hi Jane, .* your showing with Chris Buyer on /.test(agentText), "agent: greeted by first name, buyer named in full");
  assert.ok(/Thanks for showing the house/.test(agentText));
  const sr = sh.rows.findIndex(x => x[ci("Agent name")] === "Sam Lee") + 1;
  assert.ok(sr > 0 && /^Hi Sam, .* your showing on /.test(textFor(sr, "5555")), "agent with no buyer name: no 'with'");
  const keep = [sh.rows[patR - 1][ci("Role")], sh.rows[patR - 1][ci("Agent name")]];
  sh.rows[patR - 1][ci("Role")] = "Buying with an agent"; sh.rows[patR - 1][ci("Agent name")] = "Alex Agent";
  const baText = textFor(patR, "7777");
  assert.ok(/^Hi Alex, .* your showing with Pat Low on /.test(baText) && /Thanks for showing the house/.test(baText), "buyer with agent: goes to the agent, buyer named in full");
  [sh.rows[patR - 1][ci("Role")], sh.rows[patR - 1][ci("Agent name")]] = keep;
  assert.strictEqual(textFor(patR, ""), "", "clearing the code clears the text");
  sh.rows[jr - 1][ci("Door code")] = ""; sh.rows[sr - 1][ci("Door code")] = ""; ctx.onEdit({ range: sh.getRange(2, 1, sh.rows.length, 1) });
  console.log("\n" + agentText + "\n");
}
const pid = patRow[col("ID")], pt = patRow[col("Token")];
const due = ctx.followUpAt_(new Date(later.slots[1].start)).getTime();
const realNow = Date.now, at = t => { Date.now = () => t; };
const followUps = () => mail.filter(m => /Two quick questions/.test(m.subject)).length;
at(due + 36e5); ctx.sendFollowUps();
assert.strictEqual(followUps(), 0, "not sent while Status is Requested");
sheets.Showings.rows[patR - 1][col("Status")] = "Code sent";
at(due - 36e5); ctx.sendFollowUps();
assert.strictEqual(followUps(), 0, "not sent before 10 a.m. the next day");
at(due + 36e5); ctx.sendFollowUps(); ctx.sendFollowUps();
Date.now = realNow;
assert.strictEqual(followUps(), 1, "sent once");
const fu = mail.find(m => /Two quick questions/.test(m.subject));
assert.strictEqual(fu.to, "pat@example.com");
assert.ok(fu.htmlBody.includes("do=feedback&amp;q=interest&amp;a=offer") && fu.htmlBody.includes("Rise Title"), "answer links and offer steps");
assert.ok(sheets.Showings.rows[patR - 1][col("Follow-up sent")] instanceof Date, "stamped");

const fb1 = get({ action: "feedback", id: pid, t: pt, q: "interest", a: "offer" });
assert.deepStrictEqual([fb1.ok, fb1.answers.interest, fb1.answers.compare], [true, "offer", ""]);
get({ action: "feedback", id: pid, t: pt, q: "compare", a: "better" });
const fb2 = get({ action: "feedback", id: pid, t: pt, q: "compare", a: "better" });
assert.deepStrictEqual(fb2.answers, { compare: "better", interest: "offer" });
const FH = sheets.Feedback.rows[0];
assert.strictEqual(ctx.lastDataRow_(sheets.Feedback), 2, "one Feedback row per showing");
assert.strictEqual(sheets.Feedback.rows[1][FH.indexOf("Interest")], "Likely to make an offer");
assert.strictEqual(mail.filter(m => /^Feedback: Pat/.test(m.subject)).length, 2, "owner told once per new answer");
assert.deepStrictEqual(post({ action: "comment", id: pid, t: pt, comment: "Loved the yard." }), { ok: true });
assert.strictEqual(sheets.Feedback.rows[1][FH.indexOf("Comments")], "Loved the yard.");
assert.ok(get({ action: "feedback", id: pid, t: pt }).commented, "comment remembered");
assert.strictEqual(get({ action: "feedback", id: pid, t: "nope", q: "compare", a: "better" }).error, "notfound");

console.log("All checks passed.", mail.length, "emails would be sent.");
