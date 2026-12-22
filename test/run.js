// Offline checks. They NEVER call the API. The model is replaced by fake answers. Run: npm test
import assert from "node:assert/strict";
import { spawn } from "node:child_process";
import { PDFDocument } from "pdf-lib";
import { firstPages } from "../extract.js";
import { splitForwarded, findCustomerEmail, findSalesRep, stripReplyPrefix, latestAsk } from "../src/forward.js";
import { buildMessage, parseEmailFile } from "../src/emailParser.js";
import { decideOrderType, addBusinessDays, normalizePhone, descriptiveSubject, materialString, computeDates, mergeJobAddress, shortState } from "../src/rules.js";
import { cleanFacts, EMPTY_FACTS } from "../src/facts.js";
import { processEmail } from "../src/pipeline.js";
import { buildJobForm, createRagicJob, dashedPhone, findCompany } from "../src/ragic.js";

let passed = 0;
const t = async (name, fn) => {
  try { await fn(); passed++; console.log("  ok  " + name); } catch (e) { console.log("FAIL  " + name + "\n      " + e.message); process.exitCode = 1; }
};
const field = (rec, name) => rec.job.concat(rec.contact).find((r) => r.field === name);
const val = (rec, name) => field(rec, name)?.value;

// ---------- fixtures ----------
async function blankPdf(n) {
  const d = await PDFDocument.create();
  for (let i = 0; i < n; i++) d.addPage([792, 612]);
  return Buffer.from(await d.save());
}
function makeEml({ from, subject, body, attachments = [] }) {
  const b = "BOUNDARY123";
  let s = `From: ${from}\r\nTo: AI-Sales@odonnellmetaldeck.com\r\nSubject: ${subject}\r\nMIME-Version: 1.0\r\nContent-Type: multipart/mixed; boundary="${b}"\r\n\r\n`;
  s += `--${b}\r\nContent-Type: text/plain; charset=utf-8\r\n\r\n${body}\r\n`;
  for (const a of attachments) {
    s += `--${b}\r\nContent-Type: ${a.type}; name="${a.name}"\r\nContent-Disposition: attachment; filename="${a.name}"\r\nContent-Transfer-Encoding: base64\r\n\r\n${a.buf.toString("base64").replace(/(.{76})/g, "$1\r\n")}\r\n`;
  }
  return Buffer.from(s + `--${b}--\r\n`);
}
const CUSTOMER_BODY = `Can we get a price for 1.5 B 22ga - G-60. 4,000 sq ft of "B" decking Galvanized. Job address for delivery. 820 Highway 7, Holly Springs, MS 38635.

David Garvey
Smart Industrial Roofing
Cell 330-391-4623
Office 330-810-5929`;
const FORWARD = (note = "Please quote.") => `${note}\n\n-----Original Message-----\nFrom: David Garvey <David@SmartIndustrialRoofing.com>\nSent: Monday, October 26, 2026 3:12 PM\nTo: Matt Weiss <matt.weiss@odonnellmetaldeck.com>\nSubject: Holly Spring Mississippi\n\n${CUSTOMER_BODY}`;

// What a good model answer looks like for Test Case 1 (spec Section 11)
const rawCase1 = () => ({
  asks_sheets_or_pieces: false, asks_square_feet_or_squares: true, asks_joist: false, urgent: false, delivery: null,
  evidence: { sheets_or_pieces: null, square_feet_or_squares: "4,000 sq ft", joist: null, urgent: null, delivery: null },
  bid_date: { text: null, iso: null }, project_name: null,
  job_address: { street: "820 Highway 7", city: "Holly Springs", state: "MS", zip: "38635" },
  material: { qty: "4,000", unit: "sq_ft", depth: "1.5", type: "B", gauge: "22", finish: "G-60", length: null },
  contact: { first_name: "David", last_name: "Garvey" }, company_name: "Smart Industrial Roofing",
  phones: [{ label: "cell", value: "330-391-4623" }, { label: "office", value: "330-810-5929" }],
  suggested_building_type: null,
});
const NOW = new Date(2026, 11, 14); // Monday, 14 Dec 2026
const noPdf = async () => { throw new Error("PDF reader must not be called"); };
const run = (msg, raw, readPdf = noPdf) => processEmail(msg, { readFacts: async () => ({ data: raw, usage: {} }), readPdf, now: NOW });

// ---------- email text ----------
console.log("Email text");
await t("splits the rep note from the forwarded customer email", () => {
  const f = splitForwarded(FORWARD());
  assert.equal(f.forwarded, true);
  assert.equal(f.repNote, "Please quote.");
  assert.match(f.headers.from, /David Garvey/);
  assert.equal(f.headers.subject, "Holly Spring Mississippi");
  assert.ok(f.customerText.startsWith("Can we get a price"));
});
await t("customer email is lowercase and from the forward header", () => {
  const c = findCustomerEmail(splitForwarded(FORWARD()));
  assert.equal(c.email, "david@smartindustrialroofing.com");
  assert.equal(c.name, "David Garvey");
});
await t("customer email never comes from an OMD address", () => {
  const f = splitForwarded("From: Matt Weiss <matt.weiss@odonnellmetaldeck.com>\nSent: x\nSubject: y\n\nHi\nBob bob@acme.com");
  assert.equal(findCustomerEmail(f).email, "bob@acme.com");
});
await t("sales rep = the odonnellmetaldeck From address", () => {
  const r = findSalesRep({ from: { name: "Matt Weiss", address: "matt.weiss@odonnellmetaldeck.com" } }, "");
  assert.equal(r.name, "Matt Weiss");
});
await t("sales rep from the text when there is no From address; shared mailbox is skipped", () => {
  const r = findSalesRep({}, "Reply to ai-sales@odonnellmetaldeck.com\nFrom: Weiss, Matt <matt@odonnellmetaldeck.com>");
  assert.equal(r.email, "matt@odonnellmetaldeck.com");
  assert.equal(r.name, "Matt Weiss");
});
await t("recipient email on the roster is the sales rep", () => {
  const r = findSalesRep({ recipients: ["ai-sales@odonnellmetaldeck.com", "josh@tombari.net"], from: { name: "Matt Weiss", address: "matt.weiss@odonnellmetaldeck.com" } }, "");
  assert.equal(r.name, "Josh Comfort");
  assert.equal(r.email, "josh@tombari.net");
});
await t("sales notes keep the latest ask and drop the signature and older thread", () => {
  const ask = latestAsk(`${CUSTOMER_BODY}\n\nOn Monday, Matt wrote:\n> old question`);
  assert.equal(ask, `Can we get a price for 1.5 B 22ga - G-60. 4,000 sq ft of "B" decking Galvanized. Job address for delivery. 820 Highway 7, Holly Springs, MS 38635.`);
  assert.equal(latestAsk("Please price the deck.\n\nThanks,\nDavid Garvey\nCell 330-391-4623"), "Please price the deck.\n\nThanks,");
  const forwarded = `--------- Forwarded message ---------
From: Matt Weiss <matt.weiss@odonnellmetaldeck.com>
Date: Thu, 17 Dec 2026 at 19:30
Subject: FW: Quote request
To: Muhammad Sultan <sultandogar2003@gmail.com>, Ali Hamza <ali946484@gmail.com>

Another example

From: Charles PIZANIAS <pizanias@att.net>
Sent: Wednesday, December 16, 2026 6:07 PM
To: Matt Weiss <matt.weiss@odonnellmetaldeck.com>
Subject: Quote request

Hi Matt,

Hope all is well.
Looking for a quote for 10,907 sq ft of 20 gauge galvanized b decking 3'x12'

This is for a job in Louisiana.

What would the leadtime be as well?

Thanks
Charlie Pizanias
P&L Metalcrafts, LLC
Cell-330-501-9622
Sent from my iPhone`;
  const want = "Looking for a quote for 10,907 sq ft of 20 gauge galvanized b decking 3'x12'\n\nThis is for a job in Louisiana.\n\nWhat would the leadtime be as well?\n\nThanks";
  assert.equal(latestAsk(forwarded), want);
  assert.equal(latestAsk(splitForwarded(forwarded).customerText), want);
  assert.equal(latestAsk(forwarded.replace(/\n/g, " ")).replace(/\s+/g, " "), want.replace(/\s+/g, " "));
  const dantzler = `Matt, I need a quote for the below. I need it delivered by 12/17/2026 or delivered on 01/04/2027 as we go on break at this jobsite for Christmas on the 18th until the 3rd. Thanks, 135 pieces of decking @ 25'-0" x 36"W 1.5" COMP 22 G-60 Kevin Dantzler Field Purchaser Bid Group kevin.dantzler@bidgroup.ca Office 843-563-7070 ext. 52102 St George SC 29477`;
  const dantzlerWant = `I need a quote for the below. I need it delivered by 12/17/2026 or delivered on 01/04/2027 as we go on break at this jobsite for Christmas on the 18th until the 3rd. Thanks, 135 pieces of decking @ 25'-0" x 36"W 1.5" COMP 22 G-60`;
  assert.equal(latestAsk(dantzler), dantzlerWant);
  assert.equal(latestAsk(`Matt,
I need a quote for the below. I need it delivered by 12/17/2026 or delivered on 01/04/2027 as we go on break at this jobsite for Christmas on the 18th until the 3rd.
Thanks,
135 pieces of decking @ 25'-0" x 36"W 1.5" COMP 22 G-60
Kevin Dantzler
Field Purchaser
Bid Group
kevin.dantzler@bidgroup.ca
Office 843-563-7070 ext. 52102
St George SC 29477`).replace(/\s+/g, " "), dantzlerWant);
});
await t("state names and abbreviations become the two-letter form", () => {
  assert.equal(shortState("Louisiana"), "LA");
  assert.equal(shortState("la"), "LA");
  assert.equal(shortState("Illinois"), "IL");
  assert.equal(shortState("oh"), "OH");
  assert.equal(shortState("Ontario"), "ON");
});
await t("FW: and RE: are removed from the subject", () => assert.equal(stripReplyPrefix("FW: RE: Holly Spring"), "Holly Spring"));

// ---------- email files ----------
console.log("Email files");
await t(".eml: reads From, subject, text and attachments", async () => {
  const eml = makeEml({ from: "Matt Weiss <matt.weiss@odonnellmetaldeck.com>", subject: "FW: Holly", body: FORWARD(), attachments: [{ name: "plans.pdf", type: "application/pdf", buf: await blankPdf(1) }] });
  const m = await buildMessage({ files: [{ originalname: "x.eml", buffer: eml }] });
  assert.equal(m.from.address, "matt.weiss@odonnellmetaldeck.com");
  assert.equal(m.attachments.length, 1);
  assert.equal(m.attachments[0].filename, "plans.pdf");
  assert.match(m.text, /Holly Springs/);
});
await t(".eml: 'Forward as attachment' (customer email inside) is opened and joined", async () => {
  const inner = makeEml({ from: "David Garvey <david@smartindustrialroofing.com>", subject: "Holly Spring Mississippi", body: CUSTOMER_BODY, attachments: [{ name: "spec.pdf", type: "application/pdf", buf: await blankPdf(1) }] });
  const outer = makeEml({ from: "Matt Weiss <matt.weiss@odonnellmetaldeck.com>", subject: "FW: Holly Spring Mississippi", body: "Please quote.", attachments: [{ name: "Holly.eml", type: "message/rfc822", buf: inner }] });
  const m = await buildMessage({ files: [{ originalname: "fw.eml", buffer: outer }] });
  const f = splitForwarded(m.text);
  assert.equal(f.repNote, "Please quote.");
  assert.equal(findCustomerEmail(f).email, "david@smartindustrialroofing.com");
  assert.deepEqual(m.attachments.map((a) => a.filename), ["spec.pdf"]);
});
await t("a broken .msg gives an error, not a crash", async () => {
  await assert.rejects(() => parseEmailFile(Buffer.from("junk"), "x.msg"));
});

// ---------- order type ----------
console.log("Order type (spec Section 4)");
await t("order type table", () => {
  const o = (x) => decideOrderType({ sheets: false, sqft: false, joist: false, plans: false, ...x }).type;
  assert.equal(o({ sheets: true }), "Yard Order");
  assert.equal(o({ sqft: true }), "Special Order");
  assert.equal(o({ plans: true }), "Contract Order");
  assert.equal(o({ joist: true }), "Contract Order");
  assert.equal(o({ sheets: true, plans: true }), "Yard Order"); // conflict rule
  assert.equal(o({}), "Contract Order"); // unclear
});

// ---------- dates ----------
console.log("Dates");
await t("business days skip weekends", () => {
  assert.equal(addBusinessDays("2026-12-18", -3), "2026-12-15"); // Fri -> Tue
  assert.equal(addBusinessDays("2026-12-14", -3), "2026-12-09"); // Mon -> Wed (skips the weekend)
  assert.equal(addBusinessDays("2026-12-14", 3), "2026-12-17");
});
await t("ASAP: estimate due +3 business days, bid date +3 more", () => {
  const d = computeDates({ bidIso: null, urgent: true, today: "2026-12-14" });
  assert.equal(d.est, "2026-12-17");
  assert.equal(d.bid, "2026-12-22");
});
await t("no date and no urgent words: both blank with a warning", () => {
  const d = computeDates({ bidIso: null, urgent: false, today: "2026-12-14" });
  assert.equal(d.bid, ""); assert.equal(d.est, ""); assert.equal(d.warnings.length, 1);
});

// ---------- small rules ----------
console.log("Small rules");
await t("phones: ###-###-####, vanity letters, extension, bad numbers", () => {
  assert.equal(normalizePhone("(330) 391-4623"), "330-391-4623");
  assert.equal(normalizePhone("1-800-FLOWERS"), "800-356-9377");
  assert.equal(normalizePhone("330.391.4623 ext 12"), "330-391-4623");
  assert.equal(normalizePhone("12345"), null);
});
await t("generic subjects are not used as a job name", () => {
  for (const s of ["RFQ", "Quote", "FW: Quote request", "Pricing", "RFQ 12345"]) assert.equal(descriptiveSubject(s), "", s);
  assert.equal(descriptiveSubject("FW: Holly Spring Mississippi"), "Holly Spring Mississippi");
});
await t("material format", () => {
  assert.equal(materialString({ qty: "20", unit: "pieces", depth: "1.5", type: "B", gauge: "22", finish: "G90", length: "20'" }), "20 PCS 1.5 B 22 ga. G90 20'");
});

// ---------- the AI answer is checked against the email ----------
console.log("Checks on the AI answer");
await t("a flag without a real quote is ignored", () => {
  const w = [];
  const raw = { ...rawCase1(), asks_joist: true, evidence: { ...rawCase1().evidence, joist: "we need joists" } };
  const f = cleanFacts(raw, FORWARD(), w);
  assert.equal(f.joist, false);
  assert.ok(w.some((x) => /joist/.test(x)));
  assert.equal(f.sqft, true);
});
await t("values that are not in the email are dropped", () => {
  const w = [];
  const raw = { ...rawCase1(), company_name: "Invented Corp", phones: [{ label: "cell", value: "999-999-9999" }, { label: "office", value: "330-810-5929" }] };
  const f = cleanFacts(raw, FORWARD(), w);
  assert.equal(f.company_name, null);
  assert.deepEqual(f.phones.map((p) => p.value), ["330-810-5929"]);
  assert.equal(w.length, 2);
});

// ---------- whole flow with a fake model ----------
console.log("Whole flow (fake model)");
const msg1 = () => ({ subject: "FW: Holly Spring Mississippi", from: { name: "Matt Weiss", address: "matt.weiss@odonnellmetaldeck.com" }, text: FORWARD(), attachments: [] });

await t("TEST CASE 1 from the spec (Holly Springs)", async () => {
  const r = await run(msg1(), rawCase1());
  assert.equal(r.order_type, "Special Order");
  assert.equal(val(r, "Sales Stage"), "Requested");
  assert.equal(val(r, "Sales Substage"), "Active");
  assert.equal(val(r, "Scope"), "Deck");
  assert.equal(val(r, "Job Is"), "Bidding");
  assert.equal(val(r, "Pick-Up / Delivery"), "Jobsite Delivery");
  assert.equal(val(r, "Job Name"), "Holly Spring Mississippi");
  assert.equal(val(r, "Contact First Name"), "David");
  assert.equal(val(r, "Contact Last Name"), "Garvey");
  assert.equal(val(r, "Contact Email"), "david@smartindustrialroofing.com");
  assert.equal(val(r, "Contact Phone"), "330-391-4623");
  assert.equal(val(r, "Company Phone"), "330-810-5929");
  assert.equal(val(r, "Company Domain"), "smartindustrialroofing.com");
  assert.equal(val(r, "Job Address: Street"), "820 Highway 7");
  assert.equal(val(r, "Job Address: City"), "Holly Springs");
  assert.equal(val(r, "Job State"), "MS");
  assert.equal(val(r, "Job Address: Zip"), "38635");
  assert.equal(val(r, "Bid Date"), "");
  assert.equal(val(r, "Estimate Due"), "");
  assert.equal(val(r, "Sales Rep"), "Matt Weiss");
  assert.equal(val(r, "Sales Notes"), "Can we get a price for 1.5 B 22ga - G-60. 4,000 sq ft of \"B\" decking Galvanized. Job address for delivery. 820 Highway 7, Holly Springs, MS 38635.");
  assert.doesNotMatch(val(r, "Sales Notes"), /David Garvey/);
  assert.equal(val(r, "Building Type"), ""); // never set by the agent
});

await t("contract order: job name = PDF title block, exact; dates from the stated bid date", async () => {
  const pdf = await blankPdf(1);
  const msg = { ...msg1(), attachments: [{ filename: "S000 plans.pdf", contentType: "application/pdf", content: pdf }] };
  const raw = { ...rawCase1(), asks_square_feet_or_squares: false, evidence: { ...rawCase1().evidence, square_feet_or_squares: null }, bid_date: { text: "Dec 18", iso: "2026-12-18" } };
  const text = msg.text.replace("Please quote.", "Bids due Dec 18.");
  const r = await run({ ...msg, text }, raw, async () => ({ title_block_found: true, job_name: { value: "SELF-RELIANCE FEDERAL CREDIT UNION", page: 1, evidence: "project", confidence: "high" } }));
  assert.equal(r.order_type, "Contract Order");
  assert.equal(val(r, "Job Name"), "SELF-RELIANCE FEDERAL CREDIT UNION");
  assert.equal(field(r, "Job Name").source, "pdf");
  assert.equal(val(r, "Sales Stage"), "Estimating");
  assert.equal(val(r, "Scope"), "Deck, Joist, Access");
  assert.equal(val(r, "Bid Date"), "2026-12-18 (Fri)");
  assert.equal(val(r, "Estimate Due"), "2026-12-15 (Tue)");
  assert.match(val(r, "Bid Documents"), /S000 plans\.pdf/);
});

await t("the PDF file name is never the job name", async () => {
  const msg = { ...msg1(), attachments: [{ filename: "Holly Plans.pdf", contentType: "application/pdf", content: await blankPdf(1) }] };
  const r = await run(msg, { ...rawCase1(), asks_square_feet_or_squares: false, evidence: { ...rawCase1().evidence, square_feet_or_squares: null } },
    async () => ({ title_block_found: true, job_name: { value: "Holly Plans", page: 1, evidence: "x", confidence: "high" } }));
  assert.equal(r.order_type, "Contract Order");
  assert.equal(val(r, "Job Name"), ""); // no project name in the email either
  assert.ok(r.warnings.some((w) => /file name/i.test(w)));
});

await t("yard order: no descriptive subject, no address: job name = material format; pick-up by default", async () => {
  const body = "Need 20 sheets 1.5 B 22 ga G90 20' please.";
  const msg = { subject: "Quote", from: { name: "", address: "matt@odonnellmetaldeck.com" }, text: `FW\n\nFrom: Bob <bob@acme.com>\nSent: x\nSubject: Quote\n\n${body}`, attachments: [] };
  const raw = { ...EMPTY_FACTS, asks_sheets_or_pieces: true, evidence: { sheets_or_pieces: "20 sheets" }, material: { qty: "20", unit: "pieces", depth: "1.5", type: "B", gauge: "22", finish: "G90", length: "20'" },
    contact: {}, job_address: {}, bid_date: {}, phones: [] };
  const r = await run(msg, raw);
  assert.equal(r.order_type, "Yard Order");
  assert.equal(val(r, "Job Name"), "20 PCS 1.5 B 22 ga. G90 20'");
  assert.equal(val(r, "Pick-Up / Delivery"), "Pick-Up");
  assert.equal(val(r, "Sales Stage"), "Requested");
});

await t("free mail domain: no company domain, warning shown", async () => {
  const msg = { ...msg1(), text: FORWARD().replace("David@SmartIndustrialRoofing.com", "david.g@gmail.com") };
  const r = await run(msg, rawCase1());
  assert.equal(val(r, "Contact Email"), "david.g@gmail.com");
  assert.equal(val(r, "Company Domain"), "");
  assert.ok(r.warnings.some((w) => /free mail/i.test(w)));
});

await t("empty email with a PDF: the facts call is skipped", async () => {
  let called = false;
  const msg = { subject: "", from: { name: "Matt Weiss", address: "matt@odonnellmetaldeck.com" }, text: "", attachments: [{ filename: "a.pdf", contentType: "application/pdf", content: await blankPdf(1) }] };
  const r = await processEmail(msg, { readFacts: async () => { called = true; }, readPdf: async () => ({ title_block_found: true, job_name: { value: "ACME WAREHOUSE", page: 1, evidence: "p", confidence: "high" } }), now: NOW });
  assert.equal(called, false);
  assert.equal(val(r, "Job Name"), "ACME WAREHOUSE");
});

// ---------- job address: PDF title block first, then the email ----------
console.log("Job address (PDF title block and email)");
const withPdf = async (m = msg1()) => ({ ...m, attachments: [{ filename: "S000 plans.pdf", contentType: "application/pdf", content: await blankPdf(1) }] });
const titleBlock = (addr = {}, over = {}) => async () => ({
  title_block_found: true,
  job_name: { value: "SELF-RELIANCE FEDERAL CREDIT UNION", page: 1, evidence: "PROJECT", confidence: "high" },
  job_address: { street: null, city: null, state: null, zip: null, page: 1, evidence: "PROJECT ADDRESS", confidence: "high", ...addr },
  ...over,
});
const addrOf = (r) => ({ street: val(r, "Job Address: Street"), city: val(r, "Job Address: City"), state: val(r, "Job State"), zip: val(r, "Job Address: Zip") });
const FULL_PDF_ADDR = { street: "1500 Parkway Dr", city: "Dublin", state: "oh", zip: "43017" };

await t("email address and a PDF: the PDF title block address is used", async () => {
  const r = await run(await withPdf(), rawCase1(), titleBlock(FULL_PDF_ADDR));
  assert.deepEqual(addrOf(r), { street: "1500 Parkway Dr", city: "Dublin", state: "OH", zip: "43017" }); // state upper-cased
  for (const f of ["Job Address: Street", "Job Address: City", "Job State", "Job Address: Zip"]) assert.equal(field(r, f).source, "pdf", f);
  assert.match(field(r, "Job Address: Street").note, /PDF title block/);
  assert.ok(r.warnings.some((w) => /email also gives an address/.test(w)), "must warn that the email address was not used");
});
await t("email address and no PDF: the email address is used (as before)", async () => {
  const r = await run(msg1(), rawCase1());
  assert.deepEqual(addrOf(r), { street: "820 Highway 7", city: "Holly Springs", state: "MS", zip: "38635" });
  assert.equal(field(r, "Job Address: Street").source, "stated");
  assert.ok(!r.warnings.some((w) => /email also gives an address/.test(w)));
});
await t("PDF address and no address in the email: the PDF address is used", async () => {
  const raw = { ...rawCase1(), job_address: { street: null, city: null, state: null, zip: null } };
  const r = await run(await withPdf(), raw, titleBlock(FULL_PDF_ADDR));
  assert.deepEqual(addrOf(r), { street: "1500 Parkway Dr", city: "Dublin", state: "OH", zip: "43017" });
  assert.ok(!r.warnings.some((w) => /email also gives an address/.test(w)));
});
await t("empty email and a PDF: the PDF address is used", async () => {
  const msg = { subject: "", from: { name: "Matt Weiss", address: "matt@odonnellmetaldeck.com" }, text: "", attachments: (await withPdf()).attachments };
  const r = await processEmail(msg, { readFacts: async () => { throw new Error("must not be called"); }, readPdf: titleBlock(FULL_PDF_ADDR), now: NOW });
  assert.equal(val(r, "Job Address: City"), "Dublin");
  assert.equal(val(r, "Job Name"), "SELF-RELIANCE FEDERAL CREDIT UNION");
});
await t("the job name is the same with or without an address in the PDF answer", async () => {
  const a = await run(await withPdf(), rawCase1(), titleBlock(FULL_PDF_ADDR));
  const b = await run(await withPdf(), rawCase1(), async () => ({ title_block_found: true, job_name: { value: "SELF-RELIANCE FEDERAL CREDIT UNION", page: 1, evidence: "PROJECT", confidence: "high" } })); // old answer shape
  for (const r of [a, b]) {
    assert.equal(val(r, "Job Name"), "SELF-RELIANCE FEDERAL CREDIT UNION");
    assert.equal(field(r, "Job Name").source, "pdf");
  }
  assert.equal(val(b, "Job Address: City"), "Holly Springs"); // no address in the PDF answer: the email address stays
});
await t("PDF gives only city and state, the email is the same place: the missing ZIP and street come from the email", async () => {
  const r = await run(await withPdf(), rawCase1(), titleBlock({ city: "Holly Springs", state: "MS" }));
  assert.deepEqual(addrOf(r), { street: "820 Highway 7", city: "Holly Springs", state: "MS", zip: "38635" });
  assert.equal(field(r, "Job Address: City").source, "pdf");
  assert.equal(field(r, "Job Address: Zip").source, "stated");
  assert.ok(!r.warnings.some((w) => /email also gives an address/.test(w)));
});
await t("PDF gives only city and state, the email is a different place: not mixed, with a warning", async () => {
  const r = await run(await withPdf(), rawCase1(), titleBlock({ city: "Dublin", state: "OH" }));
  assert.deepEqual(addrOf(r), { street: "", city: "Dublin", state: "OH", zip: "" });
  assert.ok(r.warnings.some((w) => /not mixed/.test(w)));
});
await t("a low-confidence PDF address is not used; the email address stays; a warning is shown", async () => {
  const r = await run(await withPdf(), rawCase1(), titleBlock({ ...FULL_PDF_ADDR, confidence: "low" }));
  assert.equal(val(r, "Job Address: City"), "Holly Springs");
  assert.ok(r.warnings.some((w) => /low confidence/.test(w)));
  assert.equal(val(r, "Job Name"), "SELF-RELIANCE FEDERAL CREDIT UNION");
});
await t("no title block found: an address in the answer is ignored", async () => {
  const r = await run(await withPdf(), rawCase1(), titleBlock(FULL_PDF_ADDR, { title_block_found: false }));
  assert.equal(val(r, "Job Address: City"), "Holly Springs");
});
await t("a PDF answer with all address parts null leaves the email address", async () => {
  const r = await run(await withPdf(), rawCase1(), titleBlock({}));
  assert.equal(val(r, "Job Address: City"), "Holly Springs");
});
await t("PDF answer has city, state and ZIP but no street: a warning says so, with what the model quoted", async () => {
  const raw = { ...rawCase1(), job_address: { street: null, city: null, state: null, zip: null } }; // no email address, so a blank street is clear
  const r = await run(await withPdf(), raw, titleBlock({ city: "Palatine", state: "Illinois", zip: "60067", evidence: "196 E ILLINOIS AVE, PALATINE, ILLINOIS, 60067" }));
  assert.deepEqual(addrOf(r), { street: "", city: "Palatine", state: "IL", zip: "60067" });
  const w = r.warnings.find((x) => /has no street/.test(x));
  assert.ok(w, "must warn about the missing street");
  assert.match(w, /196 E ILLINOIS AVE/); // the quote helps to see that the street was printed
  assert.equal(r.pdf.tried[0].address_raw.city, "Palatine"); // the model's own answer is kept
});
await t("PDF answer with no address at all: a warning says no project address was found", async () => {
  const r = await run(await withPdf(), rawCase1(), titleBlock({ evidence: "only office addresses" }));
  assert.ok(r.warnings.some((x) => /No project address was found/.test(x)));
});
await t("mergeJobAddress: ZIP+4 matches the same 5-digit ZIP; no address at all stays blank", () => {
  const m = mergeJobAddress({ street: null, city: "Dublin", state: "OH", zip: "43017-1234" }, { street: "1 Main St", city: "dublin", state: "OH", zip: "43017" });
  assert.deepEqual(m.addr, { street: "1 Main St", city: "Dublin", state: "OH", zip: "43017-1234" });
  assert.equal(m.warnings.length, 0);
  assert.deepEqual(mergeJobAddress(null, {}).addr, { street: "", city: "", state: "", zip: "" });
});

// ---------- PDF page trimming (unchanged) ----------
console.log("PDF page trimming");
await t("big plan set is cut to 4 pages; small PDFs and damaged files are safe", async () => {
  const big = await firstPages(await blankPdf(12), 4);
  assert.equal(big.sent, 4);
  assert.equal((await PDFDocument.load(big.buf)).getPageCount(), 4);
  assert.equal((await firstPages(await blankPdf(1), 4)).sent, 1);
  assert.equal((await firstPages(Buffer.from("not a pdf"))).sent, null);
});

// ---------- Ragic field mapping (no network) ----------
console.log("Ragic");
await t("sends only writable Jobs-sheet values and holds the rest", async () => {
  const { payload, sent, skipped } = buildJobForm({
    "Job Name": "Holly Spring",
    "Order Type": "Yard Order",
    "Sales Stage": "Requested",
    Scope: "Deck",
    "Sales Substage": "Active",
    "Sales Notes": "Please price this.",
    "Pick-Up / Delivery": "Delivery",
    "Job Address: Street": "820 Highway 7",
    "Job Address: City": "Holly Springs",
    "Job State": "Mississippi",
    "Job Address: Zip": "38635",
    "Bid Date": "2026-12-18 (Fri)",
    "Estimate Due": "2026-12-15 (Tue)",
    "Sales Rep": "Matt",
    "Sales Office": "LA",
    "Bid Documents": "1 file: plans.pdf",
  });
  assert.equal(payload["1000140"], "Holly Spring");
  assert.equal(payload["1000174"], "Yard Order");
  assert.equal(payload["1000175"], "Requested");
  assert.equal(payload["1000177"], "Requested|Active");
  assert.equal(payload["1000176"], "Jobsite Delivery");
  assert.equal(payload["1000194"], "Matt");
  assert.equal(payload["1003599"], "LA");
  assert.equal(payload["1004137"], "Deck");
  assert.equal(payload["1000236"], "Please price this.");
  assert.equal(payload["1001588"], "820 Highway 7");
  assert.equal(payload["1001953"], "Holly Springs");
  assert.equal(payload["1001954"], "MS");
  assert.equal(payload["1001955"], "38635");
  assert.equal(payload["1003879"], "2026/12/18");
  assert.equal(payload["1004943"], "2026/12/15");
  assert.deepEqual(sent, ["Job Name", "Order Type", "Sales Stage", "Scope", "Sales Notes", "Pick-Up / Delivery", "Job Address: Street", "Job Address: City", "Job State", "Job Address: Zip", "Bid Date", "Estimate Due", "Sales Rep", "Sales Office", "Sales Substage"]);
  assert.ok(skipped.some((item) => item.field === "Bid Documents"));
  assert.ok(!skipped.some((item) => item.field === "Job Address: Street"));
  assert.ok(!skipped.some((item) => item.field === "Sales Notes"));
});
await t("maps contract scope, takeoff substage, and filled building fields", () => {
  const { payload, sent, skipped } = buildJobForm({
    "Job Name": "Credit Union",
    "Order Type": "Contract Order",
    "Sales Stage": "Estimating",
    "Sales Substage": "0-Takeoff Needed",
    Scope: "Deck, Joist, Access",
    "Pick-Up / Delivery": "Customer Pick-Up",
    "Building Type": "Education",
    "Construction Type": "New Construction",
    "(D) Level / (J) Level": "Simple",
    "Job Is": "Lost",
  });
  assert.deepEqual(payload["1004137"], ["Deck", "Joist", "Access."]);
  assert.equal(payload["1000177"], "Estimating|0) Takeoff Strategy");
  assert.equal(payload["1000176"], "Pick-Up");
  assert.equal(payload["1005120"], "Education");
  assert.equal(payload["1008644"], "New Construction");
  assert.equal(payload["1004262"], "1-Simple");
  assert.equal(payload["1008177"], "1-Simple");
  assert.ok(sent.includes("Scope"));
  assert.ok(skipped.some((item) => item.field === "Job Is"));
  const deckJoist = buildJobForm({ Scope: "Deck & Joist" });
  assert.deepEqual(deckJoist.payload["1004137"], ["Deck", "Joist"]);
});
await t("returns the job URL from field 1001200", async () => {
  const reply = {
    status: "SUCCESS",
    ragicId: 99786,
    data: { "1001200": "https://na3.ragic.com/odonnellmetaldeck/sales2/2/99786" },
  };
  let createUrl = "";
  const out = await createRagicJob({ "Job Name": "API Test Job" }, {
    env: { RAGIC_JOBS_URL: "https://example.test/odonnellmetaldeck/toolkit/12", RAGIC_API_KEY: "test-key" },
    fetchImpl: async (url) => {
      createUrl = String(url);
      return { ok: true, status: 200, text: async () => JSON.stringify(reply) };
    },
  });
  assert.equal(out.ragicId, 99786);
  assert.equal(out.jobUrl, "https://na3.ragic.com/odonnellmetaldeck/sales2/2/99786");
  assert.match(createUrl, /doFormula=true/);
  assert.match(createUrl, /doDefaultValue=true/);
  assert.match(createUrl, /doLinkLoad=true/);
  const bad = await createRagicJob({ "Job Name": "API Test Job" }, {
    env: { RAGIC_JOBS_URL: "https://example.test/odonnellmetaldeck/toolkit/12", RAGIC_API_KEY: "test-key" },
    fetchImpl: async () => ({ ok: true, status: 200, text: async () => JSON.stringify({ status: "SUCCESS", ragicId: 1, data: { "1001200": "javascript:alert(1)" } }) }),
  });
  assert.equal(bad.jobUrl, "");
  await assert.rejects(() => createRagicJob({ "Job Name": "API Test Job" }, {
    env: { RAGIC_JOBS_URL: "https://example.test/odonnellmetaldeck/toolkit/12", RAGIC_API_KEY: "test-key" },
    fetchImpl: async () => ({ ok: true, status: 200, text: async () => JSON.stringify({ status: "INVALID", msg: "Field Pick-Up / Delivery contains empty value" }) }),
  }), /Pick-Up/);
});
await t("phone queries use dashes", () => {
  assert.equal(dashedPhone("8132287728"), "813-228-7728");
  assert.equal(dashedPhone("813-228-7728"), "813-228-7728");
  assert.equal(dashedPhone("1 (813) 228-7728"), "813-228-7728");
  assert.equal(dashedPhone("228-7728"), "");
});
await t("company lookup tries email, then dashed phones, and reads the company link", async () => {
  const calls = [];
  const contact = {
    _ragicId: 41034,
    "Company-ID": "Monarch Machine and Tool | C-39387",
    "(C) Name": "Monarch Machine and Tool",
    "(C) Ragic URL": "https://na3.ragic.com/odonnellmetaldeck/sales2/1/33718",
    "Contact-ID": "Leo Ramirez | 40848",
    "ContactURL": "https://na3.ragic.com/odonnellmetaldeck/sales2/3/41034",
    Email: "lramirez@monarchmachineandtool.com",
    Phone: "",
    ID: "C-39387",
    "Auto-ID": "40848",
    "Sales Office": "OMD Spokane",
  };
  const out = await findCompany({
    email: "lramirez@monarchmachineandtool.com",
    contactPhone: "8132287728",
    companyPhone: "5095477753",
  }, {
    env: { RAGIC_CONTACTS_URL: "https://example.test/odonnellmetaldeck/sales2/3", RAGIC_API_KEY: "test-key" },
    fetchImpl: async (url) => {
      calls.push(String(url));
      const hit = String(url).includes("1000127") ? { "41034": contact } : {};
      return { ok: true, status: 200, text: async () => JSON.stringify(hit) };
    },
  });
  assert.equal(out.found, true);
  assert.equal(out.matchedBy, "email");
  assert.equal(out.company.id, "Monarch Machine and Tool | C-39387");
  assert.equal(out.company.url, "https://na3.ragic.com/odonnellmetaldeck/sales2/1/33718");
  assert.equal(out.contact.id, "Leo Ramirez | 40848");
  assert.equal(out.salesOffice, "OMD Spokane");
  assert.equal(calls.length, 1);
  assert.match(calls[0], /where=1000127/);

  const phoneCalls = [];
  const byPhone = await findCompany({ contactPhone: "8132287728" }, {
    env: { RAGIC_CONTACTS_URL: "https://example.test/odonnellmetaldeck/sales2/3", RAGIC_API_KEY: "test-key" },
    fetchImpl: async (url) => {
      phoneCalls.push(decodeURIComponent(String(url)));
      return { ok: true, status: 200, text: async () => JSON.stringify({ "41034": { ...contact, Phone: "813-228-7728" } }) };
    },
  });
  assert.equal(byPhone.matchedBy, "contact phone");
  assert.match(phoneCalls[0], /813-228-7728/);
  assert.doesNotMatch(phoneCalls[0], /8132287728/);

  const { payload, sent } = buildJobForm({
    "Job Name": "Monarch job",
    "Company-ID": out.company.id,
    "Contact-ID": out.contact.id,
    "Company Name": "Monarch Machine and Tool",
  });
  assert.equal(payload["1000167"], "Monarch Machine and Tool | C-39387");
  assert.equal(payload["1000158"], "Leo Ramirez | 40848");
  assert.ok(sent.includes("Company-ID"));
  assert.ok(sent.includes("Contact-ID"));
});

// ---------- server ----------
console.log("Server");
await t("rejects empty and unsupported requests (never reaches the API)", async () => {
  const port = 3999;
  const srv = spawn("node", ["server.js"], { env: { ...process.env, PORT: port }, stdio: "pipe" });
  await new Promise((r) => srv.stdout.once("data", r));
  try {
    const none = await fetch(`http://localhost:${port}/process`, { method: "POST", body: new FormData() });
    assert.equal(none.status, 400);
    const fd = new FormData();
    fd.append("files", new Blob(["x"], { type: "application/zip" }), "a.zip");
    assert.equal((await fetch(`http://localhost:${port}/process`, { method: "POST", body: fd })).status, 400);
    assert.equal((await fetch(`http://localhost:${port}/health`)).status, 200);
  } finally { srv.kill(); }
});

console.log(`\n${passed} passed${process.exitCode ? ", some FAILED" : ""}`);
