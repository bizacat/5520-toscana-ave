/**
 * Confirmation emails for showing requests.
 * Plain JavaScript so it runs in Google Apps Script and in Node (for previews).
 * Wording is placeholder: edit freely. Keep it neutral, with no "I" or "me".
 */

var HOUSE = {
  address: "5520 Toscana Ave, Austin, TX 78724",
  short: "5520 Toscana Ave",
  site: "https://bizacat.github.io/5520-toscana-ave/",
  siteLabel: "View the listing",
  email: "5520ToscanaAvenue@gmail.com",
  phone: "(512) 920-0588",
  tz: "America/Chicago",
  minutes: 30
};
HOUSE.logo = HOUSE.site + "assets/email-plant.png";

var COLOR = { ink: "#17251D", oak: "#1D3A2B", forsythia: "#F2E7C2", line: "#E3E6DC", soft: "#5B6A60", paper: "#FBFBF5" };
var SERIF = "'Young Serif', Georgia, 'Times New Roman', serif";
var SANS = "'Instrument Sans', 'Helvetica Neue', Helvetica, Arial, sans-serif";

var ROLE_LABEL = {
  "buyer-agent": "Buying with an agent",
  "agent": "Agent",
  "own": "Buying without an agent"
};

function esc(v) {
  return String(v == null ? "" : v).replace(/[&<>"']/g, function (c) {
    return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c];
  });
}

function fmt(date, opts) {
  return new Intl.DateTimeFormat("en-US", Object.assign({ timeZone: HOUSE.tz }, opts)).format(date);
}

function whenText(start) {
  return {
    day: fmt(start, { weekday: "long", month: "long", day: "numeric" }),
    short: fmt(start, { weekday: "short", month: "short", day: "numeric" }),
    time: fmt(start, { hour: "numeric", minute: "2-digit" }).replace(" AM", " am").replace(" PM", " pm")
  };
}

/**
 * When a buyer without an agent must send their document.
 * Weekday showings after 12 p.m.: 12 p.m. the same day. Weekend (or morning) showings: 12 p.m. the business day before,
 * so Saturday and Sunday showings are due Friday at 12 p.m. Matches the rule on the website.
 */
function proofDeadline(start) {
  var dow = fmt(start, { weekday: "short" }), hour = +fmt(start, { hour: "numeric", hourCycle: "h23" });
  var weekday = ["Mon", "Tue", "Wed", "Thu", "Fri"].indexOf(dow) > -1;
  var d = new Date(start.getTime());
  if (!(weekday && hour >= 13)) {
    do { d = new Date(d.getTime() - 864e5); } while (["Sat", "Sun"].indexOf(fmt(d, { weekday: "short" })) > -1);
  }
  return fmt(d, { weekday: "long", month: "long", day: "numeric" }) + " at 12 p.m.";
}

function utcStamp(d) {
  return d.toISOString().replace(/[-:]/g, "").replace(/\.\d{3}/, "");
}

function eventTitle() { return "Showing at " + HOUSE.short; }

function eventDetails(b) {
  return "Showing at " + HOUSE.address + ".\nDetails: " + HOUSE.site;
}

function calendarLinks(b) {
  var end = new Date(b.start.getTime() + HOUSE.minutes * 60000);
  var q = function (o) { return Object.keys(o).map(function (k) { return k + "=" + encodeURIComponent(o[k]); }).join("&"); };
  return {
    google: "https://calendar.google.com/calendar/render?" + q({
      action: "TEMPLATE", text: eventTitle(), dates: utcStamp(b.start) + "/" + utcStamp(end),
      details: eventDetails(b), location: HOUSE.address
    }),
    outlook: "https://outlook.live.com/calendar/0/action/compose?" + q({
      subject: eventTitle(), startdt: b.start.toISOString(), enddt: end.toISOString(),
      body: eventDetails(b), location: HOUSE.address
    }),
    apple: b.icsUrl || "#"
  };
}

/** An .ics file for Apple Calendar and Outlook desktop. Also attached to the email. */
function buildIcs(b) {
  var end = new Date(b.start.getTime() + HOUSE.minutes * 60000);
  var line = function (s) { return s.replace(/([,;\\])/g, "\\$1").replace(/\n/g, "\\n"); };
  return [
    "BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//5520 Toscana//Showings//EN", "METHOD:PUBLISH",
    "BEGIN:VEVENT",
    "UID:" + b.id + "@5520toscana",
    "DTSTAMP:" + utcStamp(new Date()),
    "DTSTART:" + utcStamp(b.start),
    "DTEND:" + utcStamp(end),
    "SUMMARY:" + line(eventTitle()),
    "LOCATION:" + line(HOUSE.address),
    "DESCRIPTION:" + line(eventDetails(b)),
    "URL:" + HOUSE.site,
    "END:VEVENT", "END:VCALENDAR"
  ].join("\r\n");
}

/**
 * The Access box. Coral when the buyer still has to send something; blue otherwise.
 * Returns { tone, title, html, id } where id says whether to show the photo ID callout.
 */
function access(b) {
  var to = function (phone) { return "texted to " + esc(phone || "the phone number provided"); };
  if (b.role === "agent") {
    return { tone: "blue", title: "Access",
      html: "<p>The door code will be " + to(b.phone) + " once the time is confirmed.</p>" };
  }
  if (b.role === "buyer-agent") {
    return { tone: "blue", title: "Access",
      html: "<p>The door code will be texted to your agent, " + esc(b.agentName) + ", at " + esc(b.agentPhone || "the phone number provided") + " once the time is confirmed. Attending together is recommended. If your agent can't make it, just reply to this email.</p>" };
  }
  var idCard = { head: "Bring a photo ID.", body: "It is checked before entry, and the name has to match this request." };
  if (b.proofHow === "upload") {
    return { tone: "blue", title: "Access", cards: [idCard],
      html: "<p>Your pre-approval or proof of funds was received. The door code will be " + to(b.phone) + " once it is verified with the institution.</p>" };
  }
  return { tone: "coral", title: "Action needed before access",
    html: "<p>Buyers without an agent need a pre-approval letter or proof of funds from a verifiable institution before a showing is confirmed.</p>",
    cards: [
      { head: "Reply with your pre-approval or proof of funds.",
        body: "Attach it to a reply to this email, with sensitive details such as Social Security and account numbers redacted. Already sent it? No need to send it again.",
        due: "Needed by " + proofDeadline(b.start) },
      idCard
    ],
    after: "<p>The door code will be " + to(b.phone) + " once it is verified with the institution.</p>" };
}

var TONE = {
  blue: { bg: "#E6F1F3", label: "#2F5F68" },
  coral: { bg: "#FCE5DE", label: "#A8432C" },
  yellow: { bg: "#F2E7C2", label: "#7A5A14" }
};

function label(text, tone) {
  return '<div style="font:600 12px ' + SANS + ';letter-spacing:.1em;text-transform:uppercase;color:' + TONE[tone].label + ';margin-bottom:8px;">' + esc(text) + '</div>';
}

function card(c) {
  return '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="margin:4px 0 10px;background:#ffffff;border-radius:8px;"><tr><td style="padding:12px 14px;font-size:15px;">' +
    '<strong style="font-size:16px;">' + esc(c.head) + '</strong><br>' + esc(c.body) +
    (c.due ? '<div style="margin-top:10px;font-size:17px;font-weight:700;color:' + TONE.coral.label + ';">' + esc(c.due) + '</div>' : "") + '</td></tr></table>';
}

function accessBox(a) {
  var p = function (h) { return (h || "").replace(/<p>/g, '<p style="margin:0 0 10px;">'); };
  return '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="background:' + TONE[a.tone].bg + ';border-radius:10px;"><tr><td style="padding:20px 22px 12px;">' +
    label(a.title, a.tone) +
    '<div style="font-size:15px;color:' + COLOR.ink + ';">' + p(a.html) + (a.cards || []).map(card).join("") + p(a.after) + '</div>' +
  '</td></tr></table>';
}

function detailRows(b) {
  var rows = [
    ["Name", b.name],
    ["Email", b.email],
    ["Phone", b.phone],
    ["You are", ROLE_LABEL[b.role] || b.role]
  ];
  if (b.role === "buyer-agent") rows.push(["Agent", b.agentName], ["Agent's phone", b.agentPhone]);
  if (b.role === "agent") rows.push(["Brokerage", b.brokerage], ["TREC license", b.license]);
  if (b.role === "own") rows.push(["Pre-approval", b.proofHow === "upload" ? "Uploaded with the request" : "To be sent by reply"]);
  return rows;
}

function button(href, label, solid) {
  return '<a href="' + esc(href) + '" style="display:inline-block;margin:0 8px 8px 0;padding:10px 18px;border-radius:999px;font:600 14px ' + SANS + ";text-decoration:none;" +
    (solid ? "background:" + COLOR.oak + ";color:#ffffff;" : "border:1.5px solid " + COLOR.oak + ";color:" + COLOR.oak + ";") + '">' + esc(label) + "</a>";
}

/**
 * b: { id, role, name, email, phone, agentName, agentPhone, brokerage, license,
 *      proofHow: "upload" | "email", start: Date, cancelUrl, icsUrl, packetUrl }
 */
function buildConfirmation(b) {
  var w = whenText(b.start), cal = calendarLinks(b), acc = access(b);
  var mapUrl = "https://www.google.com/maps/search/?api=1&query=" + encodeURIComponent(HOUSE.address);
  var subject = (acc.tone === "coral" ? "Action needed: showing requested " : "Showing requested: ") + w.short + " at " + w.time + ", " + HOUSE.short;

  var rows = detailRows(b).map(function (r) {
    return '<tr><td style="padding:8px 16px 8px 0;color:' + COLOR.soft + ';font-size:14px;white-space:nowrap;vertical-align:top;">' + esc(r[0]) +
      '</td><td style="padding:8px 0;font-size:15px;color:' + COLOR.ink + ';">' + esc(r[1]) + "</td></tr>";
  }).join("");

  var html =
'<!doctype html><html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">' +
'<link href="https://fonts.googleapis.com/css2?family=Young+Serif&family=Instrument+Sans:wght@400;600&display=swap" rel="stylesheet">' +
'<title>' + esc(subject) + '</title></head>' +
'<body style="margin:0;padding:0;background:#ffffff;">' +
'<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="background:#ffffff;"><tr><td align="center" style="padding:32px 16px;">' +
'<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="max-width:560px;font-family:' + SANS + ';color:' + COLOR.ink + ';line-height:1.5;">' +

  '<tr><td style="padding:0 0 8px;">' +
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0"><tr>' +
      '<td style="vertical-align:bottom;"><h1 style="margin:0;font:400 30px/1.2 ' + SERIF + ';color:' + COLOR.ink + ';">Thanks for your interest in <a href="' + HOUSE.site + '" style="color:' + COLOR.oak + ';text-decoration:underline;text-underline-offset:4px;white-space:nowrap;">5520 Toscana</a>.</h1></td>' +
      '<td align="right" width="96" style="vertical-align:bottom;padding-left:16px;"><img src="' + esc(HOUSE.logo) + '" width="80" height="60" alt="" style="display:block;border:0;"></td>' +
    '</tr></table>' +
  '</td></tr>' +

  '<tr><td style="padding:20px 0;">' +
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="background:' + COLOR.forsythia + ';border-radius:10px;"><tr><td style="padding:20px 22px;">' +
      label("Your showing", "yellow") +
      '<div style="font:400 22px/1.25 ' + SERIF + ';color:' + COLOR.ink + ';">' + esc(w.day) + '</div>' +
      '<div style="font-size:17px;font-weight:600;margin-top:2px;">' + esc(w.time) + ' &middot; ' + HOUSE.minutes + ' minutes</div>' +
      '<div style="margin-top:10px;font-size:15px;"><a href="' + mapUrl + '" style="color:' + COLOR.ink + ';">' + esc(HOUSE.address) + '</a></div>' +
    '</td></tr></table>' +
  '</td></tr>' +

  '<tr><td style="padding:4px 0 20px;">' + accessBox(acc) + '</td></tr>' +

  '<tr><td style="padding:0 0 24px;">' +
    '<div style="font-size:13px;color:' + COLOR.soft + ';margin-bottom:10px;">Add to calendar</div>' +
    button(cal.google, "Google") + button(cal.outlook, "Outlook") + button(cal.apple, "Apple") +
  '</td></tr>' +


  '<tr><td style="padding:24px 0;border-top:1px solid ' + COLOR.line + ';font-size:15px;">' +
    '<h2 style="margin:0 0 8px;font:400 20px/1.3 ' + SERIF + ';">Before your visit</h2>' +
    '<p style="margin:0 0 14px;">The buyer information packet has the seller\'s disclosure, survey, tax bill, utility costs and offer instructions.</p>' +
    button(b.packetUrl || HOUSE.site + "#packet", "Request the packet") +
  '</td></tr>' +

  '<tr><td style="padding:24px 0;border-top:1px solid ' + COLOR.line + ';">' +
    '<h2 style="margin:0 0 6px;font:400 20px/1.3 ' + SERIF + ';">Your request</h2>' +
    '<table role="presentation" cellpadding="0" cellspacing="0">' + rows + '</table>' +
  '</td></tr>' +

  '<tr><td style="padding:24px 0;border-top:1px solid ' + COLOR.line + ';font-size:15px;">' +
    '<h2 style="margin:0 0 8px;font:400 20px/1.3 ' + SERIF + ';">Need a different time?</h2>' +
    '<p style="margin:0 0 14px;">To reschedule, cancel this showing first. A link to request a new time appears after canceling. Requesting another time does not cancel this one.' + (b.role === "own" ? " A pre-approval already sent doesn't need to be sent again." : "") + '</p>' +
    button(b.cancelUrl || "#", "Cancel this showing") +
  '</td></tr>' +

  '<tr><td style="padding:24px 0 0;border-top:1px solid ' + COLOR.line + ';font-size:13px;color:' + COLOR.soft + ';">' +
    'Questions? Reply to this email or text ' + HOUSE.phone + '.<br>' +
    '<a href="' + HOUSE.site + '" style="color:' + COLOR.soft + ';">' + HOUSE.siteLabel + '</a> &middot; ' + esc(HOUSE.address) +
  '</td></tr>' +

'</table></td></tr></table></body></html>';

  var text = [
    "Thanks for your interest in 5520 Toscana.",
    "",
    w.day + ", " + w.time + " (" + HOUSE.minutes + " minutes)",
    HOUSE.address,
    "",
    acc.title.toUpperCase(),
    [acc.html].concat((acc.cards || []).map(function (c) { return "<p>" + c.head + " " + c.body + (c.due ? " " + c.due + "." : "") + "</p>"; }), [acc.after || ""]).join("").replace(/<\/p>/g, "\n").replace(/<[^>]+>/g, "").trim(),
    "",
    "YOUR REQUEST",
    detailRows(b).map(function (r) { return r[0] + ": " + r[1]; }).join("\n"),
    "",
    "Add to Google Calendar: " + cal.google,
    "Add to Outlook: " + cal.outlook,
    "",
    "To reschedule, cancel this showing first: " + (b.cancelUrl || ""),
    "A link to request a new time appears after canceling. Requesting another time does not cancel this one.",
    "",
    "Questions? Reply to this email or text " + HOUSE.phone + "."
  ].join("\n");

  return { subject: subject, html: html, text: text, ics: buildIcs(b) };
}

/** The buyer information packet email. link: where the packet lives (a shared Drive folder or file). */
function buildPacketEmail(link) {
  var subject = "Buyer information packet: " + HOUSE.short;
  var html =
'<!doctype html><html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">' +
'<link href="https://fonts.googleapis.com/css2?family=Young+Serif&family=Instrument+Sans:wght@400;600&display=swap" rel="stylesheet">' +
'<title>' + esc(subject) + '</title></head><body style="margin:0;padding:0;background:#ffffff;">' +
'<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="background:#ffffff;"><tr><td align="center" style="padding:32px 16px;">' +
'<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="max-width:560px;font-family:' + SANS + ';color:' + COLOR.ink + ';line-height:1.5;">' +
  '<tr><td style="padding:0 0 20px;"><table role="presentation" width="100%" cellpadding="0" cellspacing="0"><tr>' +
    '<td style="vertical-align:bottom;"><h1 style="margin:0;font:400 30px/1.2 ' + SERIF + ';">The buyer information packet for <a href="' + HOUSE.site + '" style="color:' + COLOR.oak + ';text-underline-offset:4px;white-space:nowrap;">5520 Toscana</a>.</h1></td>' +
    '<td align="right" width="96" style="vertical-align:bottom;padding-left:16px;"><img src="' + esc(HOUSE.logo) + '" width="80" height="60" alt="" style="display:block;border:0;"></td>' +
  '</tr></table></td></tr>' +
  '<tr><td style="padding:0 0 24px;font-size:15px;">' +
    '<p style="margin:0 0 14px;">It has the seller\'s disclosure, survey, tax bill, utility costs, service records and offer instructions.</p>' +
    button(link, "Open the packet", true) +
  '</td></tr>' +
  '<tr><td style="padding:24px 0 0;border-top:1px solid ' + COLOR.line + ';font-size:13px;color:' + COLOR.soft + ';">' +
    'Questions? Reply to this email or text ' + HOUSE.phone + '.<br>' +
    '<a href="' + HOUSE.site + '" style="color:' + COLOR.soft + ';">' + HOUSE.siteLabel + '</a> &middot; ' + esc(HOUSE.address) +
  '</td></tr>' +
'</table></td></tr></table></body></html>';
  var text = "The buyer information packet for 5520 Toscana.\n\nOpen the packet: " + link + "\n\nQuestions? Reply to this email or text " + HOUSE.phone + ".\n" + HOUSE.site;
  return { subject: subject, html: html, text: text };
}

/* ---------- Follow-up after a showing ---------- */

/** One-tap survey questions. Keys are stored in the Feedback tab as the label text. */
var SURVEY = {
  compare: { ask: "How did the home compare to the listing?", col: "Compared to listing",
    answers: [["better", "Better than expected"], ["expected", "As expected"], ["below", "Not as expected"]] },
  interest: { ask: "Where are you landing?", askAgent: "Where are your buyers landing?", col: "Interest",
    answers: [["offer", "Likely to make an offer"], ["considering", "Still considering"], ["no", "Not the right fit"]] }
};

/** Offer instructions, shared by the follow-up email. Edit here to change them. */
var OFFER_INTRO = "Texas offers use standard forms from the Texas Real Estate Commission (TREC), free at trec.texas.gov. An offer includes:";
var OFFER_FORMS = [
  "The One to Four Family Residential Contract (Resale), the main purchase contract.",
  "The Addendum for Property Subject to Mandatory Membership in a Property Owners Association, since the home is part of the Agave POA.",
  "The Third Party Financing Addendum, if a loan is involved.",
  "A pre-approval letter or proof of funds dated within the last 30 days."
];
var OFFER_TERMS = [
  "Title: Rise Title, 1317 W 6th St, Austin, TX 78703.",
  "Earnest money of at least 1% of the price is preferred.",
  "A strong offer includes an option fee of at least $300, with an option period of 7 days or fewer.",
  "The existing survey can be used, and a T-47 affidavit will be provided.",
  "Buyer's agents: include the requested compensation in the contract.",
  "Email the offer to " + HOUSE.email + " with the subject \"Offer: " + HOUSE.short + "\"."
];
var OFFER_TIMING = "Offers are reviewed with an attorney during business hours and get a response within 24 to 48 hours. Offers received after 12 p.m. Friday or on a weekend get a response by the end of the day Monday.";

function answerButton(href, text) {
  return '<a href="' + esc(href) + '" style="display:inline-block;margin:0 8px 8px 0;padding:10px 16px;border-radius:999px;background:#ffffff;border:1.5px solid ' + COLOR.oak +
    ';color:' + COLOR.oak + ';font:600 14px ' + SANS + ';text-decoration:none;">' + esc(text) + '</a>';
}

/**
 * b: { role, name, start: Date, feedbackUrl: base link ending in "&do=feedback", packetUrl }
 * Each answer is a link: one tap saves it on the website, which then offers the other question and a comment box.
 */
function buildFollowUp(b) {
  var w = whenText(b.start), agent = b.role === "agent", own = b.role === "own";
  // Which forms to use is only spelled out for buyers without an agent; the agent's note only matters to agents.
  var terms = OFFER_TERMS.filter(function (x) { return own ? !/^Buyer's agents/.test(x) : true; });
  var subject = "Two quick questions about " + HOUSE.short;
  var first = String(b.name || "").split(" ")[0];
  var list = function (xs) { return '<ul style="margin:0;padding:0 0 0 20px;">' + xs.map(function (x) { return '<li style="margin:0 0 6px;">' + esc(x) + '</li>'; }).join("") + '</ul>'; };
  var qs = ["compare", "interest"].map(function (k) {
    var q = SURVEY[k], ask = agent && q.askAgent ? q.askAgent : q.ask;
    return { ask: ask, links: q.answers.map(function (a) { return { href: b.feedbackUrl + "&q=" + k + "&a=" + a[0], text: a[1] }; }) };
  });

  var html =
'<!doctype html><html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">' +
'<link href="https://fonts.googleapis.com/css2?family=Young+Serif&family=Instrument+Sans:wght@400;600&display=swap" rel="stylesheet">' +
'<title>' + esc(subject) + '</title></head><body style="margin:0;padding:0;background:#ffffff;">' +
'<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="background:#ffffff;"><tr><td align="center" style="padding:32px 16px;">' +
'<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="max-width:560px;font-family:' + SANS + ';color:' + COLOR.ink + ';line-height:1.5;">' +
  '<tr><td style="padding:0 0 8px;"><table role="presentation" width="100%" cellpadding="0" cellspacing="0"><tr>' +
    '<td style="vertical-align:bottom;"><h1 style="margin:0;font:400 30px/1.2 ' + SERIF + ';">Thanks for visiting <a href="' + HOUSE.site + '" style="color:' + COLOR.oak + ';text-underline-offset:4px;white-space:nowrap;">5520 Toscana</a>.</h1></td>' +
    '<td align="right" width="96" style="vertical-align:bottom;padding-left:16px;"><img src="' + esc(HOUSE.logo) + '" width="80" height="60" alt="" style="display:block;border:0;"></td>' +
  '</tr></table></td></tr>' +
  '<tr><td style="padding:12px 0 18px;font-size:15px;">' +
    '<p style="margin:0;">' + (first ? "Hi " + esc(first) + ", t" : "T") + 'wo quick questions about the showing on <strong>' + esc(w.day) + '</strong>.</p>' +
  '</td></tr>' +
  '<tr><td style="padding:0 0 20px;">' +
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="background:' + COLOR.forsythia + ';border-radius:10px;"><tr><td style="padding:20px 22px 12px;">' +
      qs.map(function (q, i) {
        return '<div style="font:400 19px/1.3 ' + SERIF + ';margin:' + (i ? "14px" : "0") + ' 0 10px;">' + esc(q.ask) + '</div>' +
          q.links.map(function (l) { return answerButton(l.href, l.text); }).join("");
      }).join("") +
    '</td></tr></table>' +
  '</td></tr>' +
  '<tr><td style="padding:0 0 24px;font-size:15px;">Anything else on your mind? Just reply to this email.</td></tr>' +
  '<tr><td style="padding:24px 0;border-top:1px solid ' + COLOR.line + ';font-size:15px;">' +
    '<h2 style="margin:0 0 8px;font:400 20px/1.3 ' + SERIF + ';">Buyer information packet</h2>' +
    '<p style="margin:0 0 14px;">The seller\'s disclosure, survey, tax bill, utility costs and service records, in one place.</p>' +
    button(b.packetUrl || HOUSE.site + "#packet", "Request the packet") +
  '</td></tr>' +
  '<tr><td style="padding:24px 0;border-top:1px solid ' + COLOR.line + ';font-size:15px;">' +
    '<h2 style="margin:0 0 8px;font:400 20px/1.3 ' + SERIF + ';">Making an offer</h2>' +
    (own ? '<p style="margin:0 0 8px;">' + esc(OFFER_INTRO) + '</p>' + list(OFFER_FORMS) +
      '<div style="font:600 15px ' + SANS + ';margin:16px 0 8px;">Terms and next steps</div>' : "") + list(terms) +
    '<p style="margin:14px 0 0;">' + esc(OFFER_TIMING) + '</p>' +
  '</td></tr>' +
  '<tr><td style="padding:24px 0 0;border-top:1px solid ' + COLOR.line + ';font-size:13px;color:' + COLOR.soft + ';">' +
    'Questions? Reply to this email or text ' + HOUSE.phone + '.<br>' +
    '<a href="' + HOUSE.site + '" style="color:' + COLOR.soft + ';">' + HOUSE.siteLabel + '</a> &middot; ' + esc(HOUSE.address) +
  '</td></tr>' +
'</table></td></tr></table></body></html>';

  var text = [
    "Thanks for visiting 5520 Toscana.",
    "",
    "Two quick questions about the showing on " + w.day + ":",
    ""
  ].concat(qs.map(function (q) { return q.ask + "\n" + q.links.map(function (l) { return "- " + l.text + ": " + l.href; }).join("\n") + "\n"; }), [
    "Anything else on your mind? Just reply to this email.",
    "",
    "Buyer information packet: " + (b.packetUrl || HOUSE.site + "#packet"),
    "",
    "MAKING AN OFFER",
    own ? OFFER_INTRO + "\n" + OFFER_FORMS.map(function (x) { return "- " + x; }).join("\n") + "\n\nTerms and next steps:" : "",
    terms.map(function (x) { return "- " + x; }).join("\n"), "", OFFER_TIMING,
    "",
    "Questions? Reply to this email or text " + HOUSE.phone + "."
  ]).join("\n");
  return { subject: subject, html: html, text: text };
}

if (typeof module !== "undefined") module.exports = { buildConfirmation: buildConfirmation, buildPacketEmail: buildPacketEmail, buildFollowUp: buildFollowUp, SURVEY: SURVEY, buildIcs: buildIcs, proofDeadline: proofDeadline, HOUSE: HOUSE };
