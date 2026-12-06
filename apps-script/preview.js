// Renders sample confirmation emails to apps-script/previews/ for review.
// Run: node apps-script/preview.js
const fs = require("fs");
const path = require("path");
const { buildConfirmation, buildFollowUp, HOUSE } = require("./Emails.js");
HOUSE.logo = "data:image/png;base64," + fs.readFileSync(path.join(__dirname, "../assets/email-plant.png")).toString("base64");

const start = new Date("2026-12-08T17:00:00-06:00");
const base = { start, name: "Jane Doe", email: "jane@example.com", phone: "512-555-0123", cancelUrl: "#cancel", icsUrl: "#ics" };
const samples = {
  "agent": { ...base, id: "s1", role: "agent", name: "Sam Lee", email: "sam@example.com", brokerage: "Example Realty", license: "0123456" },
  "buyer-with-agent": { ...base, id: "s2", role: "buyer-agent", agentName: "Sam Lee", agentPhone: "512-555-0199" },
  "own-email-later": { ...base, id: "s3", role: "own", proofHow: "email" },
  "own-uploaded": { ...base, id: "s4", role: "own", proofHow: "upload" }
};

const out = path.join(__dirname, "previews");
fs.mkdirSync(out, { recursive: true });
for (const [name, b] of Object.entries(samples)) {
  const m = buildConfirmation(b);
  fs.writeFileSync(path.join(out, name + ".html"), m.html);
  console.log(name + ": " + m.subject);
}
const fu = buildFollowUp({ role: "own", name: "Jane Doe", start, feedbackUrl: "#?do=feedback", packetUrl: "#packet" });
fs.writeFileSync(path.join(out, "follow-up.html"), fu.html);
fs.writeFileSync(path.join(out, "follow-up-agent.html"), buildFollowUp({ role: "agent", name: "Sam Lee", start, feedbackUrl: "#?do=feedback", packetUrl: "#packet" }).html);
console.log("follow-up: " + fu.subject);
