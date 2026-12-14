// Offline checks. They never call the API. Run: npm test
import assert from "node:assert/strict";
import { spawn } from "node:child_process";
import { PDFDocument } from "pdf-lib";
import { firstPages } from "../extract.js";
import { prepareInputs, parseLoose } from "../parseMail.js";
import { buildEml } from "../outlook.js";
import { fromOutlookItem, storedOutlookItem } from "../outlookItem.js";
import { createMemoryItemStore, newItemId } from "../itemStore.js";
import { publicOrigin, renderManifest } from "../scripts/write-manifest.js";
import { addBusinessDays, applyRules, formatPhone, mergeFacts, parseDate } from "../rules.js";

const SAMPLE = `From: David Garvey <David@smartindustrialroofing.com>
Sent: Tuesday, October 27, 2026 11:22 AM
To: Matt Weiss <matt.weiss@odonnellmetaldeck.com>; louis <louis@cailindev.com>; Declan Garvey <Declan@smartindustrialroofing.com>
Subject: Holly Spring Mississippi

Morning Matt,

Can we get a price for

1.5 B 22ga – G-60

4,000 sq ft of "B" decking Galvanized.

Job address for delivery.

820 Highway 7

Holly Springs

MS 38635

David Garvey
Director of Operations
Cell- 330-391-4623
Office- 330-810-5929
24 Hour Emergency- 216-504-5160`;

function value(result, label) {
  const row = result.rows.find((item) => item.label === label);
  assert.ok(row, label);
  return row.value;
}

async function blankPdf(n) {
  const doc = await PDFDocument.create();
  for (let i = 0; i < n; i++) doc.addPage([792, 612]);
  return Buffer.from(await doc.save());
}

// 1. A big plan set is cut to the first pages
const big = await firstPages(await blankPdf(12), 4);
assert.equal(big.total, 12);
assert.equal(big.sent, 4);
assert.equal((await PDFDocument.load(big.buf)).getPageCount(), 4);
assert.equal((await firstPages(await blankPdf(1), 4)).sent, 1);
assert.equal((await firstPages(Buffer.from("not a pdf"))).sent, null);

// 2. The sample email parses, and a made-up company name is dropped
const email = parseLoose(SAMPLE);
assert.equal(email.from.email, "david@smartindustrialroofing.com");
assert.equal(email.from.name, "David Garvey");
assert.equal(email.subject, "Holly Spring Mississippi");
assert.equal(email.to[0].name, "Matt Weiss");
assert.equal(email.to.length, 3);
assert.equal(email.isForward, false);
assert.match(email.body, /Morning Matt/);
assert.doesNotMatch(email.body, /^From:/);

const facts = mergeFacts(email, {
  company_name: "Smart Industrial Roofing",
  contact_phone: "999-999-9999",
  city: "Memphis",
  bid_date_text: "October 27, 2026",
  building_type: "Hospital",
}, { pdfCount: 0 });
assert.equal(facts.city, "Holly Springs");
assert.equal(facts.company_name, null);
assert.equal(facts.contact_phone, "330-391-4623");
assert.equal(facts.company_phone, "330-810-5929");
assert.equal(facts.bid_date_text, null);
assert.equal(facts.building_type, null);
assert.equal(facts.building_type_suggestion, "Hospital");
assert.equal(facts.quantities[0].unit, "sq_ft");
assert.equal(facts.quantities[0].amount, "4,000");
assert.equal(facts.depth, "1.5");
assert.equal(facts.type, "B");
assert.equal(facts.finish, "G-60");
assert.equal(facts.delivery, true);

const sample = applyRules({ email, facts, today: "2026-10-27" });
assert.equal(sample.order_type, "Special Order");
assert.equal(value(sample, "Sales Stage"), "Requested");
assert.equal(value(sample, "Sales Substage"), "Active");
assert.equal(value(sample, "Scope"), "Deck");
assert.equal(value(sample, "Job Is"), "Bidding");
assert.equal(value(sample, "Pick-Up / Delivery"), "Jobsite Delivery");
assert.equal(value(sample, "Job Name"), "Holly Spring Mississippi");
assert.equal(value(sample, "Contact"), "David Garvey");
assert.equal(value(sample, "Contact email"), "david@smartindustrialroofing.com");
assert.equal(value(sample, "Contact phone"), "330-391-4623");
assert.equal(value(sample, "Company phone"), "330-810-5929");
assert.equal(value(sample, "Company domain"), "smartindustrialroofing.com");
assert.equal(value(sample, "Company"), null);
assert.equal(value(sample, "Street"), "820 Highway 7");
assert.equal(value(sample, "City"), "Holly Springs");
assert.equal(value(sample, "State"), "MS");
assert.equal(value(sample, "Zip"), "38635");
assert.equal(value(sample, "Job State"), "MS");
assert.equal(value(sample, "Bid Date"), null);
assert.equal(value(sample, "Estimate Due"), null);
assert.equal(value(sample, "Sales Rep"), "Matt Weiss");
assert.match(value(sample, "Sales Notes"), /4,000 sq ft/);
assert.match(value(sample, "Material"), /4,000 SQ FT 1\.5 B 22 ga\. G-60/);

// 3. Order type conflicts
function typed(body, { pdf = false, model = {} } = {}) {
  const parsed = parseLoose(`Subject: Quote\n\n${body}`);
  const merged = mergeFacts(parsed, model, { pdfCount: pdf ? 1 : 0 });
  return applyRules({
    email: parsed,
    facts: merged,
    pdfNames: pdf ? ["plans.pdf"] : [],
    today: "2026-10-26",
  }).order_type;
}
assert.equal(typed("4,000 sq ft of deck"), "Special Order");
assert.equal(typed("4,000 sq ft of deck", { pdf: true }), "Special Order");
assert.equal(typed("20 sheets of B deck", { pdf: true }), "Yard Order");
assert.equal(typed("Need joists and 4,000 sq ft"), "Contract Order");
assert.equal(typed("Can you price this?"), "Contract Order");
assert.equal(typed("", { pdf: true }), "Contract Order");

// A PDF must not replace the yard or special job name. Subject, then street, then material.
const namedEmail = parseLoose("From: Ada <ada@builder.com>\nTo: Matt Weiss <matt.weiss@odonnellmetaldeck.com>\nSubject: Holly Spring Mississippi\n\n4,000 sq ft of B deck\n820 Highway 7");
const namedFacts = mergeFacts(namedEmail, { street: "820 Highway 7" }, { pdfCount: 1 });
namedFacts.pdf = { ...namedFacts.pdf, job_name: "Warehouse Title Block" };
const named = applyRules({ email: namedEmail, facts: namedFacts, pdfNames: ["plans.pdf"], today: "2026-10-27" });
assert.equal(named.order_type, "Special Order");
assert.equal(value(named, "Job Name"), "Holly Spring Mississippi");

const streetEmail = parseLoose("From: Ada <ada@builder.com>\nTo: Matt Weiss <matt.weiss@odonnellmetaldeck.com>\nSubject: RFQ\n\n20 sheets of 1.5 B 22ga G90\n820 Highway 7\nHolly Springs\nMS 38635");
const streetFacts = mergeFacts(streetEmail, {}, { pdfCount: 1 });
streetFacts.pdf = { ...streetFacts.pdf, job_name: "Title Block Job" };
const streetJob = applyRules({ email: streetEmail, facts: streetFacts, pdfNames: ["plans.pdf"], today: "2026-10-27" });
assert.equal(streetJob.order_type, "Yard Order");
assert.equal(value(streetJob, "Job Name"), "820 Highway 7");

const matPdfEmail = parseLoose("Subject: Quote\n\n20 pcs of 1.5 B 22ga G90 20'");
const matPdfFacts = mergeFacts(matPdfEmail, { length: "20'" }, { pdfCount: 1 });
matPdfFacts.pdf = { ...matPdfFacts.pdf, job_name: "Drawing Name" };
const matPdf = applyRules({ email: matPdfEmail, facts: matPdfFacts, pdfNames: ["plans.pdf"], today: "2026-10-27" });
assert.equal(matPdf.order_type, "Yard Order");
assert.equal(value(matPdf, "Job Name"), "20 PCS 1.5 B 22 ga. G90 20'");

// 4. Yard job name falls through subject, then street, then material
const yardEmail = parseLoose("Subject: Quote\n\n20 pcs of 1.5 B 22ga G90\n820 Highway 7\nHolly Springs MS");
const yardFacts = mergeFacts(yardEmail, { street: "820 Highway 7", city: "Holly Springs", state: "MS" }, { pdfCount: 0 });
const yard = applyRules({ email: yardEmail, facts: yardFacts, today: "2026-10-27" });
assert.equal(yard.order_type, "Yard Order");
assert.equal(value(yard, "Job Name"), "820 Highway 7");
assert.equal(value(yard, "Pick-Up / Delivery"), "Pick-Up");

const materialEmail = parseLoose("Subject: RFQ\n\n20 pcs of 1.5 B 22ga G90 20'");
const materialFacts = mergeFacts(materialEmail, { length: "20'" }, { pdfCount: 0 });
const material = applyRules({ email: materialEmail, facts: materialFacts, today: "2026-10-27" });
assert.equal(value(material, "Job Name"), "20 PCS 1.5 B 22 ga. G90 20'");

// 5. A forward: the rep is the O'Donnell sender, the customer is inside the message
const forwarded = parseLoose(`From: Matt Weiss <matt.weiss@odonnellmetaldeck.com>
Subject: FW: Holly Spring Mississippi

-----Original Message-----
From: David Garvey <David@smartindustrialroofing.com>
Subject: Holly Spring Mississippi

4,000 sq ft of deck
820 Highway 7
Holly Springs
MS 38635`);
assert.equal(forwarded.isForward, true);
const forwardedFacts = mergeFacts(forwarded, {
  street: "820 Highway 7", city: "Holly Springs", state: "MS", zip: "38635",
}, { pdfCount: 0 });
const forwardResult = applyRules({ email: forwarded, facts: forwardedFacts, today: "2026-10-27" });
assert.equal(value(forwardResult, "Sales Rep"), "Matt Weiss");
assert.equal(value(forwardResult, "Contact email"), "david@smartindustrialroofing.com");
assert.equal(value(forwardResult, "Job Name"), "Holly Spring Mississippi");
assert.doesNotMatch(value(forwardResult, "Sales Notes"), /Original Message/);

// 6. Contract dates, ASAP, and a PDF address winning over the email
assert.equal(parseDate("10/30/2026"), "2026-10-30");
assert.equal(addBusinessDays("2026-10-30", -3), "2026-10-27");
assert.equal(addBusinessDays("2026-10-26", 3), "2026-10-29");
assert.equal(addBusinessDays("2026-10-29", 3), "2026-11-03");
assert.equal(formatPhone("800-FLOWERS"), "800-356-9377");
assert.equal(formatPhone("330-391-4623"), "330-391-4623");

const bidEmail = parseLoose("From: Ada <ada@builder.com>\nTo: Matt Weiss <matt.weiss@odonnellmetaldeck.com>\nSubject: North Plant\n\nNeed joists. Bid date is 10/30/2026.");
const bidFacts = mergeFacts(bidEmail, { bid_date_text: "10/30/2026", bid_date_iso: "2026-10-30", project_name: "North Plant" }, { pdfCount: 0 });
const bid = applyRules({ email: bidEmail, facts: bidFacts, today: "2026-10-26" });
assert.equal(bid.order_type, "Contract Order");
assert.equal(value(bid, "Bid Date"), "10/30/2026");
assert.equal(value(bid, "Estimate Due"), "2026-10-27");
assert.equal(value(bid, "Job Name"), "North Plant");

const asapEmail = parseLoose("From: Ada <ada@builder.com>\nTo: Matt <matt.weiss@odonnellmetaldeck.com>\nSubject: Shop\n\nNeed joists ASAP.");
const asap = applyRules({
  email: asapEmail,
  facts: mergeFacts(asapEmail, {}, { pdfCount: 0 }),
  today: "2026-10-26",
});
assert.equal(value(asap, "Estimate Due"), "2026-10-29");
assert.equal(value(asap, "Bid Date"), "2026-11-03");

const conflictEmail = parseLoose("From: Ada <ada@gmail.com>\nTo: Matt <matt.weiss@odonnellmetaldeck.com>\nSubject: Plans\n\nSee attached. Ship to 1 Main, Akron.");
const conflictFacts = mergeFacts(conflictEmail, { street: "1 Main", city: "Akron" }, { pdfCount: 1 });
conflictFacts.pdf = { ...conflictFacts.pdf, job_name: "West Wing", street: "100 Mill Road", city: "Canton", state: "OH" };
const conflict = applyRules({ email: conflictEmail, facts: conflictFacts, pdfNames: ["A1.pdf"], today: "2026-10-26" });
assert.equal(conflict.order_type, "Contract Order");
assert.equal(value(conflict, "Job Name"), "West Wing");
assert.equal(value(conflict, "Street"), "100 Mill Road");
assert.equal(value(conflict, "Company domain"), null);
assert.ok(conflict.warnings.some((line) => /do not agree on street/i.test(line)));

// 7. A PDF attached to an .eml is pulled out with the message
const pdf = await blankPdf(1);
const eml = Buffer.from(`From: David Garvey <David@smartindustrialroofing.com>
To: Matt Weiss <matt.weiss@odonnellmetaldeck.com>
Subject: Holly Spring Mississippi
MIME-Version: 1.0
Content-Type: multipart/mixed; boundary="BOUND"

--BOUND
Content-Type: text/plain; charset="utf-8"

4,000 sq ft of B deck

--BOUND
Content-Type: application/pdf; name="plans.pdf"
Content-Disposition: attachment; filename="plans.pdf"
Content-Transfer-Encoding: base64

${pdf.toString("base64")}

--BOUND
Content-Type: text/plain; name="notes.txt"
Content-Disposition: attachment; filename="notes.txt"

hello
--BOUND--
`);
const prepared = await prepareInputs([{ originalname: "rfq.eml", mimetype: "message/rfc822", buffer: eml }]);
assert.equal(prepared.email.subject, "Holly Spring Mississippi");
assert.equal(prepared.email.from.email, "david@smartindustrialroofing.com");
assert.equal(prepared.pdfs.length, 1);
assert.equal(prepared.pdfs[0].name, "plans.pdf");
assert.equal(prepared.pdfs[0].buf.length, pdf.length);
assert.deepEqual(prepared.otherAttachments, ["notes.txt"]);

// A short text part must not hide the HTML message. Windows often saves .eml as UTF-16.
const htmlEml = Buffer.from(`From: David Garvey <David@smartindustrialroofing.com>
To: Matt Weiss <matt.weiss@odonnellmetaldeck.com>
Subject: Holly Spring Mississippi
MIME-Version: 1.0
Content-Type: multipart/alternative; boundary="ALT"

--ALT
Content-Type: text/plain; charset="utf-8"

See attached.

--ALT
Content-Type: text/html; charset="utf-8"

<html><body>
<div>1.5 B 22ga – G-60</div>
<div>4,000 sq ft of "B" decking Galvanized.</div>
<div>820 Highway 7</div>
<div>Holly Springs</div>
<div>MS 38635</div>
<div>Cell- 330-391-4623</div>
<div>Office- 330-810-5929</div>
</body></html>
--ALT--
`);
const rich = await prepareInputs([{ originalname: "quote.eml", mimetype: "message/rfc822", buffer: htmlEml }]);
assert.match(rich.email.body, /4,000 sq ft/);
assert.match(rich.email.body, /820 Highway 7/);
assert.doesNotMatch(rich.email.body, /^See attached\.$/);
const richFacts = mergeFacts(rich.email, {}, { pdfCount: 0 });
const richResult = applyRules({ email: rich.email, facts: richFacts, today: "2026-10-27" });
assert.equal(richResult.order_type, "Special Order");
assert.equal(value(richResult, "Job Name"), "Holly Spring Mississippi");
assert.equal(value(richResult, "Street"), "820 Highway 7");
assert.equal(value(richResult, "City"), "Holly Springs");
assert.equal(value(richResult, "Contact phone"), "330-391-4623");
assert.equal(value(richResult, "Company phone"), "330-810-5929");

const utf16 = Buffer.concat([Buffer.from([0xff, 0xfe]), Buffer.from(htmlEml.toString("utf8"), "utf16le")]);
const wide = await prepareInputs([{ originalname: "quote.eml", mimetype: "message/rfc822", buffer: utf16 }]);
assert.equal(wide.email.subject, "Holly Spring Mississippi");
assert.match(wide.email.body, /820 Highway 7/);
assert.equal(wide.email.from.email, "david@smartindustrialroofing.com");

const built = buildEml({
  from: { name: "David Garvey", email: "David@smartindustrialroofing.com" },
  to: [{ name: "Matt Weiss", email: "matt.weiss@odonnellmetaldeck.com" }],
  subject: "Holly Spring Mississippi",
  body: "4,000 sq ft of B deck\n820 Highway 7\nHolly Springs\nMS 38635",
  attachments: [{ filename: "plans.pdf", content: pdf }],
});
const round = await prepareInputs([{ originalname: "message.eml", mimetype: "message/rfc822", buffer: built }]);
assert.equal(round.email.subject, "Holly Spring Mississippi");
assert.match(round.email.body, /4,000 sq ft/);
assert.equal(round.pdfs.length, 1);
assert.equal(round.pdfs[0].name, "plans.pdf");
const roundFacts = mergeFacts(round.email, {}, { pdfCount: 1 });
roundFacts.pdf = { ...roundFacts.pdf, job_name: "Wrong From Title Block" };
const roundRules = applyRules({ email: round.email, facts: roundFacts, pdfNames: round.pdfs.map((item) => item.name), today: "2026-10-27" });
assert.equal(roundRules.order_type, "Special Order");
assert.equal(value(roundRules, "Job Name"), "Holly Spring Mississippi");

// The Outlook add-in sends the open message. A short plain body must not hide the HTML,
// and a PDF title block must not replace a special-order job name.
const item = fromOutlookItem({
  subject: "Holly Spring Mississippi",
  from: { name: "David Garvey", email: "David@smartindustrialroofing.com" },
  to: [{ name: "Matt Weiss", email: "matt.weiss@odonnellmetaldeck.com" }],
  text: "See attached.",
  html: `<div>4,000 sq ft of B deck</div><div>820 Highway 7</div><div>Holly Springs</div><div>MS 38635</div>`,
  attachments: [{ name: "plans.pdf", contentType: "application/pdf", base64: pdf.toString("base64") }],
});
assert.equal(item.email.subject, "Holly Spring Mississippi");
assert.match(item.email.body, /820 Highway 7/);
assert.equal(item.pdfs.length, 1);
const itemFacts = mergeFacts(item.email, {}, { pdfCount: 1 });
itemFacts.pdf = { ...itemFacts.pdf, job_name: "WAREHOUSE TITLE BLOCK" };
const itemRules = applyRules({ email: item.email, facts: itemFacts, pdfNames: ["plans.pdf"], today: "2026-10-27" });
assert.equal(itemRules.order_type, "Special Order");
assert.equal(value(itemRules, "Job Name"), "Holly Spring Mississippi");

const skipped = fromOutlookItem({
  subject: "Quote",
  text: "Please price the attached deck.",
  notes: ["deck.pdf is a link to a file stored in the cloud. The add-in cannot read the file from that link."],
  attachments: [
    { name: "logo.png", isInline: true, contentType: "image/png", base64: Buffer.from("not-a-pdf").toString("base64") },
  ],
});
assert.equal(skipped.pdfs.length, 0);
assert.equal(skipped.otherAttachments.length, 0);
assert.ok(skipped.warnings.some((line) => /No PDF was attached/.test(line)));
assert.ok(skipped.warnings.some((line) => /signature logo/.test(line)));
assert.ok(skipped.warnings.some((line) => /cloud/.test(line)));

const two = fromOutlookItem({
  subject: "Two plans",
  text: "20 sheets of B deck",
  attachments: [
    { name: "a.pdf", contentType: "application/pdf", base64: pdf.toString("base64") },
    { name: "b.pdf", contentType: "application/pdf", base64: pdf.toString("base64") },
  ],
});
assert.equal(two.pdfs.length, 2);
assert.match(two.warnings[0], /2 PDFs/);
assert.equal(item.pdfs.length, 1);

const stored = storedOutlookItem({
  subject: "Holly Spring Mississippi",
  from: { name: "David Garvey", email: "David@smartindustrialroofing.com" },
  to: [{ name: "Matt Weiss", email: "matt.weiss@odonnellmetaldeck.com" }],
  sent: "2026-10-27T15:22:00.000Z",
  text: "4,000 sq ft of B deck\n820 Highway 7",
  notes: ["logo.png is an image inside the message, such as a signature logo, and was ignored."],
  attachments: [{ name: "plans.pdf", contentType: "application/pdf", base64: pdf.toString("base64") }],
});
const loose = parseLoose(stored.emailText);
assert.equal(loose.subject, "Holly Spring Mississippi");
assert.equal(loose.from.email, "david@smartindustrialroofing.com");
assert.match(loose.body, /820 Highway 7/);
assert.equal(stored.pdfs.length, 1);
assert.match(stored.dropNote, /signature logo/);
assert.doesNotMatch(stored.dropNote, /No PDF was attached/);

const firstId = newItemId();
const secondId = newItemId();
assert.match(firstId, /^[A-Za-z0-9_-]{43}$/);
assert.notEqual(firstId, secondId);
let clock = 1_000_000;
let issued = 0;
const store = createMemoryItemStore({
  ttlMs: 15 * 60 * 1000,
  now: () => clock,
  createId: () => `id${String(++issued).padStart(41, "0")}`,
});
const kept = await store.put({ emailText: "From: a@b.com\n\nHello" });
clock += 15 * 60 * 1000;
assert.equal(await store.get(kept.id), null);
const fresh = await store.put({ emailText: "still here" });
assert.equal((await store.get(fresh.id)).emailText, "still here");
clock += 15 * 60 * 1000 + 1;
store.purge();
assert.equal(await store.get(fresh.id), null);

assert.throws(() => publicOrigin("http://rfq.example.com"), /https/);
assert.throws(() => publicOrigin("https://rfq.example.com/app"), /path/);
const manifestXml = renderManifest("https://rfq.example.com/");
assert.match(manifestXml, /https:\/\/rfq\.example\.com\/addin\/taskpane\.html/);
assert.doesNotMatch(manifestXml, /localhost|__PUBLIC_BASE_URL__/);
assert.equal(publicOrigin("https://rfq.example.com/"), "https://rfq.example.com");

// 9. An empty Outlook drop still uses the message text when the browser sent it
const fromOutlook = await prepareInputs(
  [{ originalname: "Holly Spring Mississippi.msg", mimetype: "application/vnd.ms-outlook", buffer: Buffer.alloc(0) }],
  SAMPLE,
);
assert.match(fromOutlook.email.body, /4,000 sq ft/);
assert.equal(fromOutlook.email.subject, "Holly Spring Mississippi");
assert.ok(fromOutlook.warnings.some((line) => /arrived empty/i.test(line)));
await assert.rejects(
  () => prepareInputs([{ originalname: "note.msg", mimetype: "application/vnd.ms-outlook", buffer: Buffer.alloc(0) }]),
  /arrived empty/,
);

// 8. The server rejects a request that is neither an email nor a PDF
const port = 3999;
const srv = spawn("node", ["server.js"], { env: { ...process.env, PORT: String(port) }, stdio: "pipe" });
await new Promise((resolve, reject) => {
  const timer = setTimeout(() => reject(new Error("server did not start")), 8000);
  srv.stdout.once("data", () => { clearTimeout(timer); resolve(); });
  srv.once("exit", (code) => reject(new Error(`server exited ${code}`)));
});
try {
  const none = await fetch(`http://localhost:${port}/extract`, { method: "POST", body: new FormData() });
  assert.equal(none.status, 400);
  const fd = new FormData();
  fd.append("file", new Blob(["not a pdf"], { type: "image/png" }), "pic.png");
  const png = await fetch(`http://localhost:${port}/extract`, { method: "POST", body: fd });
  assert.equal(png.status, 400);
  const health = await fetch(`http://localhost:${port}/health`);
  assert.equal(health.status, 200);
  const gone = await fetch(`http://localhost:${port}/extract/item`, {
    method: "POST",
    headers: { "content-type": "application/json" },
    body: "{}",
  });
  assert.equal(gone.status, 404);
  const emptyItem = await fetch(`http://localhost:${port}/items`, {
    method: "POST",
    headers: { "content-type": "application/json" },
    body: "{}",
  });
  assert.equal(emptyItem.status, 400);
  const saved = await fetch(`http://localhost:${port}/items`, {
    method: "POST",
    headers: { "content-type": "application/json" },
    body: JSON.stringify({
      subject: "Holly Spring Mississippi",
      from: { name: "David Garvey", email: "david@smartindustrialroofing.com" },
      text: "4,000 sq ft of B deck",
      notes: ["logo.png is an image inside the message, such as a signature logo, and was ignored."],
      attachments: [{ name: "plans.pdf", contentType: "application/pdf", base64: pdf.toString("base64") }],
    }),
  });
  assert.equal(saved.status, 200);
  const savedBody = await saved.json();
  const savedUrl = new URL(savedBody.url);
  const savedId = savedUrl.searchParams.get("item");
  assert.match(savedId, /^[A-Za-z0-9_-]{43}$/);
  assert.deepEqual([...savedUrl.searchParams.keys()], ["item"]);
  assert.doesNotMatch(savedBody.url, /Holly|sq ft|plans\.pdf|david@/i);
  assert.ok(savedBody.notices.some((line) => /signature logo/.test(line)));
  const loaded = await fetch(`http://localhost:${port}/items/${savedId}`);
  assert.equal(loaded.status, 200);
  const loadedBody = await loaded.json();
  assert.match(loadedBody.emailText, /Subject: Holly Spring Mississippi/);
  assert.match(loadedBody.emailText, /4,000 sq ft/);
  assert.equal(loadedBody.pdfs.length, 1);
  assert.equal(loadedBody.pdfs[0].name, "plans.pdf");
  assert.equal(Buffer.from(loadedBody.pdfs[0].base64, "base64").equals(pdf), true);
  assert.match(loadedBody.dropNote, /signature logo/);
  const missing = await fetch(`http://localhost:${port}/items/${"b".repeat(43)}`);
  assert.equal(missing.status, 404);
  const missingBody = await missing.json();
  assert.match(missingBody.error, /expired/i);
  assert.match(missingBody.error, /Open in tool/);
  const shortId = await fetch(`http://localhost:${port}/items/short`);
  assert.equal(shortId.status, 404);
} finally {
  srv.kill();
}

console.log("all tests passed");
