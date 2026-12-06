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
  getLastRow() { return this.rows.length; }
  getRange(r, c, nr = 1, nc = 1) {
    const sh = this;
    return {
      setValues(v) { v.forEach((row, i) => row.forEach((x, j) => { (sh.rows[r - 1 + i] ||= [])[c - 1 + j] = x; })); return this; },
      setValue(x) { (sh.rows[r - 1] ||= [])[c - 1] = x; return this; },
      getValues() { return Array.from({ length: nr }, (_, i) => Array.from({ length: nc }, (_, j) => (sh.rows[r - 1 + i] || [])[c - 1 + j] ?? "")); },
      setFontWeight() { return this; }, setNumberFormat() { return this; }, setDataValidation() { return this; }
    };
  }
  getDataRange() { const w = Math.max(...this.rows.map(r => r.length), 1); const g = this.getRange(1, 1, this.rows.length, w);
    return { getValues: g.getValues, getDisplayValues: () => g.getValues().map(r => r.map(String)) }; }
  appendRow(r) { this.rows.push(r); }
  setFrozenRows() {}
}
const sheets = {};
const ss = { getId: () => "SHEET", getUrl: () => "https://sheet", setSpreadsheetTimeZone() {}, getSheetByName: n => sheets[n] || null,
  insertSheet: n => (sheets[n] = new Sheet(n)), getSheets: () => Object.values(sheets), deleteSheet: s => delete sheets[s.name] };
const props = {}, cache = {}, mail = [], events = [], files = [];
const ctx = {
  console, JSON, Math, Date, String, Number, Object, Array, RegExp, Intl, parseInt,
  SpreadsheetApp: { getActiveSpreadsheet: () => ss, openById: () => ss, newDataValidation: () => ({ requireValueInList() { return this; }, setAllowInvalid() { return this; }, build() {} }), flush() {} },
  PropertiesService: { getScriptProperties: () => ({ getProperty: k => props[k], setProperty: (k, v) => props[k] = v }) },
  DriveApp: { createFolder: () => ({ getId: () => "FOLDER" }), getFolderById: () => ({ createFile: b => (files.push(b), { getUrl: () => "https://drive/file" }) }) },
  CalendarApp: { getDefaultCalendar: () => ({ createEvent: (t, s, e, o) => (events.push({ t, s, e, o }), { getId: () => "EV" + events.length }),
    getEventById: id => ({ getTitle: () => events[+id.slice(2) - 1].t, setTitle: t => events[+id.slice(2) - 1].t = t }) }) },
  MailApp: { sendEmail: m => mail.push(m), getRemainingDailyQuota: () => 100 },
  Session: { getEffectiveUser: () => ({ getEmail: () => "owner@example.com" }) },
  LockService: { getScriptLock: () => ({ waitLock() {}, releaseLock() {} }) },
  CacheService: { getScriptCache: () => ({ get: k => cache[k], put: (k, v) => cache[k] = v }) },
  Utilities: { formatDate, getUuid: () => Math.random().toString(16).slice(2) + "-abcd-ef01", base64Decode: s => Buffer.from(s, "base64"),
    newBlob: (bytes, type, name) => ({ getBytes: () => bytes, type, name }) },
  ContentService: { MimeType: { JSON: "json", ICAL: "ical" }, createTextOutput: t => ({ text: t, setMimeType() { return this; }, downloadAsFile() { return this; } }) },
  HtmlService: { createHtmlOutput: h => ({ html: h, setTitle() { return this; }, addMetaTag() { return this; } }) },
  ScriptApp: { getService: () => ({ getUrl: () => "https://script/exec" }) },
  Logger: { log() {} }
};
vm.createContext(ctx);
for (const f of ["Emails.js", "Code.js"]) vm.runInContext(fs.readFileSync(path.join(__dirname, f), "utf8"), ctx, { filename: f });

ctx.setup();
assert.deepStrictEqual(Object.keys(sheets).sort(), ["Closed dates", "Packet requests", "Settings", "Showings", "Windows"]);

const slots = JSON.parse(ctx.doGet({ parameter: {} }).text);
assert.ok(slots.ok, "slots ok");
console.log("Days:", slots.days.map(d => d.label + " " + d.range + " (" + d.slots.length + " slots)").join(" | "));
assert.ok(slots.days.length >= 3, "at least three showing days in a week");
const later = slots.days.find(d => d.slots[0].start - Date.now() > 3 * 864e5);
const s0 = later.slots[0];

const post = b => JSON.parse(ctx.doPost({ postData: { contents: JSON.stringify(b) } }).text);
const person = { action: "book", name: "Jane Doe", email: "jane@example.com", phone: "512-555-0123", role: "agent", brokerage: "Example Realty", license: "0123456", start: s0.start };
assert.deepStrictEqual(post({ ...person, name: "Jane" }), { ok: false, error: "invalid" }, "one-word name rejected");
assert.deepStrictEqual(post({ ...person, website: "spam" }), { ok: true }, "honeypot accepted silently");
assert.strictEqual(sheets.Showings.rows.length, 1, "honeypot did not book");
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

const row = sheets.Showings.rows[1];
const id = row[ctx.SHOW_COLS.indexOf("ID")], t = row[ctx.SHOW_COLS.indexOf("Token")];
assert.ok(/Cancel this showing\?/.test(ctx.doGet({ parameter: { action: "cancel", id, t } }).html), "cancel asks first");
assert.strictEqual(row[1], "Requested", "not canceled before confirming");
assert.ok(/is canceled/.test(ctx.doGet({ parameter: { action: "cancel", id, t, confirm: "1" } }).html));
assert.strictEqual(sheets.Showings.rows[1][1], "Canceled", "status updated, row kept");
assert.ok(/^Canceled: /.test(events[0].t), "calendar event marked");
const freed = JSON.parse(ctx.doGet({ parameter: {} }).text).days.find(d => d.date === later.date);
assert.strictEqual(freed.slots[0].n, 1, "canceled slot opens up");

assert.ok(/Send the buyer information packet/.test(ctx.doGet({ parameter: { action: "packet", id, t } }).html));
ctx.doGet({ parameter: { action: "packet", id, t, confirm: "1" } });
assert.strictEqual(sheets["Packet requests"].rows.length, 2, "packet request logged");
assert.deepStrictEqual(post({ action: "packet", email: "lee@example.com" }), { ok: true });
assert.strictEqual(sheets["Packet requests"].rows.length, 3);
assert.ok(/BEGIN:VCALENDAR/.test(ctx.doGet({ parameter: { action: "ics", id, t } }).text));
assert.ok(/doesn't match/.test(ctx.doGet({ parameter: { action: "cancel", id, t: "wrong" } }).html), "bad token refused");

console.log("All checks passed.", mail.length, "emails would be sent.");
