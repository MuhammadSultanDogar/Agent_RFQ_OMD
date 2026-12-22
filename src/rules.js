// OMD rules from Matt's RFQ-AGENT-SPEC.md (Draft 1, 2026-12-03). Plain code. No AI.
// The AI only reports facts it found in the email. These rules decide what goes in each field.
import { stripReplyPrefix, latestAsk } from "./forward.js";

export const FREE_MAIL = new Set([
  "gmail.com", "googlemail.com", "yahoo.com", "ymail.com", "hotmail.com", "outlook.com", "live.com", "msn.com", "aol.com",
  "icloud.com", "me.com", "mac.com", "proton.me", "protonmail.com", "comcast.net", "att.net", "sbcglobal.net", "verizon.net",
  "bellsouth.net", "cox.net", "charter.net", "gmx.com", "mail.com", "zoho.com",
]);
export const domainOf = (email) => String(email || "").split("@")[1]?.toLowerCase() || "";
export const companyDomain = (email) => (FREE_MAIL.has(domainOf(email)) ? "" : domainOf(email));

// ---------- Section 4: order type ----------
export function decideOrderType({ sheets, sqft, joist, plans }) {
  const warnings = [];
  let type, reason;
  if (sheets && sqft) {
    type = "Contract Order";
    reason = "Sheets and square feet are both requested. The request is unclear, so Contract Order.";
    warnings.push("Sheets and square feet were both requested. Check the order type.");
  } else if (sheets && plans && !joist) {
    type = "Yard Order";
    reason = "Sheets requested and plans attached: Yard Order (spec Section 4).";
  } else if (sheets && joist) {
    type = "Contract Order";
    reason = "Sheets and joist both requested. The spec does not cover this. Contract Order.";
    warnings.push("Sheets and joist were both requested. The spec does not cover this. Check the order type.");
  } else if (sqft && (plans || joist)) {
    type = "Contract Order";
    reason = "Square feet requested with plans or joist. The spec does not cover this. Contract Order.";
    warnings.push("Square feet requested with plans or joist. The spec does not cover this. Check the order type.");
  } else if (sheets) {
    type = "Yard Order";
    reason = "Quantity in sheets or pieces: Yard Order.";
  } else if (sqft) {
    type = "Special Order";
    reason = "Quote in square feet or squares, no plans: Special Order.";
  } else if (plans || joist) {
    type = "Contract Order";
    reason = joist ? "Joist requested: Contract Order." : "Plans attached: Contract Order.";
  } else {
    type = "Contract Order";
    reason = "The request is unclear: Contract Order (spec Section 4).";
    warnings.push("The request is unclear. Contract Order was used. Check it.");
  }
  return { type, reason, warnings };
}

// ---------- dates (Monday to Friday only) ----------
const toDate = (iso) => new Date(`${iso}T00:00:00Z`);
const isoOf = (d) => d.toISOString().slice(0, 10);
const DAYS = ["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"];
export const todayIso = (now = new Date()) =>
  `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, "0")}-${String(now.getDate()).padStart(2, "0")}`;
export const isValidIso = (s) => /^\d{4}-\d{2}-\d{2}$/.test(s || "") && isoOf(toDate(s)) === s;
export const dayName = (iso) => DAYS[toDate(iso).getUTCDay()];
export function addBusinessDays(iso, n) {
  const d = toDate(iso);
  const step = n < 0 ? -1 : 1;
  for (let left = Math.abs(n); left > 0; ) {
    d.setUTCDate(d.getUTCDate() + step);
    if (d.getUTCDay() !== 0 && d.getUTCDay() !== 6) left--;
  }
  return isoOf(d);
}

/** Contract orders only. */
export function computeDates({ bidIso, urgent, today }) {
  const warnings = [];
  if (bidIso) {
    const est = addBusinessDays(bidIso, -3);
    if (bidIso < today) warnings.push(`The bid date ${bidIso} is in the past.`);
    if (urgent) warnings.push("Urgent words and a bid date were both found. The stated bid date was used.");
    return { bid: bidIso, est, bidSource: "stated", estSource: "inferred", how: "Estimate Due = Bid Date minus 3 business days.", warnings };
  }
  if (urgent) {
    const est = addBusinessDays(today, 3);
    const bid = addBusinessDays(est, 3);
    return { bid, est, bidSource: "inferred", estSource: "inferred", how: "ASAP request: Estimate Due = 3 business days from today. Bid Date = 3 business days after that.", warnings };
  }
  warnings.push("No date and no urgent words. Bid Date and Estimate Due are blank. Tell the rep.");
  return { bid: "", est: "", bidSource: "blank", estSource: "blank", how: "", warnings };
}
const fmtDate = (iso) => (iso ? `${iso} (${dayName(iso)})` : "");

// ---------- Section 6: phones ###-###-#### ----------
const KEYPAD = { a: 2, b: 2, c: 2, d: 3, e: 3, f: 3, g: 4, h: 4, i: 4, j: 5, k: 5, l: 5, m: 6, n: 6, o: 6, p: 7, q: 7, r: 7, s: 7, t: 8, u: 8, v: 8, w: 9, x: 9, y: 9, z: 9 };
export function normalizePhone(raw) {
  const s = String(raw || "")
    .replace(/\s*(ext\.?|extension|x)\s*\d+\s*$/i, "") // drop the extension
    .replace(/[a-z]/gi, (c) => KEYPAD[c.toLowerCase()]); // vanity letters to numbers
  let d = s.replace(/\D/g, "");
  if (d.length === 11 && d[0] === "1") d = d.slice(1);
  return d.length === 10 ? `${d.slice(0, 3)}-${d.slice(3, 6)}-${d.slice(6)}` : null;
}

/** Contact phone: prefer cell or direct. Company phone: office or main. Fax is never used. */
export function pickPhones(phones = []) {
  const warnings = [];
  const list = [];
  for (const p of phones) {
    if (p.label === "fax") continue;
    const n = normalizePhone(p.value);
    if (!n) { warnings.push(`Phone "${p.value}" could not be put in ###-###-#### format. Left out.`); continue; }
    list.push({ ...p, number: n });
  }
  const first = (labels) => list.find((p) => labels.includes(p.label));
  const contact = first(["cell", "direct"]) || first(["other"]);
  const company = first(["office", "main"]);
  return { contact: contact || null, company: company || null, warnings };
}

// ---------- Section 5: job name ----------
const GENERIC = new Set(("rfq rfp quote quotes quotation request requesting for pricing price prices bid bids please need needed new a an the and of to " +
  "deck decking steel metal material order inquiry info information urgent asap project job plans plan docs documents attached attachment quick question help").split(" "));

/** The email subject, if it is descriptive. A subject like "RFQ" or "Quote" is not. */
export function descriptiveSubject(subject) {
  const s = stripReplyPrefix(subject);
  const meaningful = s.toLowerCase().split(/[^a-z0-9]+/).filter((t) => t && !GENERIC.has(t) && !/^\d+$/.test(t));
  return meaningful.length ? s : "";
}

/** QTY + Deck Depth + Type + gauge (ga.) + Finish + Length. Example: 20 PCS 1.5 B 22 ga. G90 20' */
export function materialString(m) {
  if (!m || !m.qty) return "";
  const unit = { sheets: "PCS", pieces: "PCS", sq_ft: "SQ FT", squares: "SQ" }[m.unit] || "";
  const gauge = m.gauge ? `${String(m.gauge).replace(/\s*ga\.?$/i, "")} ga.` : "";
  const parts = [m.qty, unit, m.depth, m.type, gauge, m.finish, m.length].filter(Boolean);
  return parts.length >= 2 ? parts.join(" ") : "";
}

export const norm = (s) => String(s || "").toLowerCase().replace(/[^a-z0-9]/g, "");
export const stripExt = (f) => String(f || "").replace(/\.[a-z0-9]{2,4}$/i, "");

function pickJobName(orderType, { pdf, facts, subject }) {
  if (orderType === "Contract Order") {
    if (pdf?.jobName) return { value: pdf.jobName.value, source: "pdf", note: `PDF title block, exactly as printed (page ${pdf.jobName.page ?? "?"}, ${pdf.jobName.confidence} confidence). File: ${pdf.file}` };
    if (facts.project_name) return { value: facts.project_name, source: "stated", note: "Project name from the email. No PDF title block name." };
    return { value: "", source: "blank", note: "No title block name in a PDF and no project name in the email. The file name is never used as the job name." };
  }
  const subj = descriptiveSubject(subject);
  if (subj) return { value: subj, source: "stated", note: "Email subject (it is descriptive)." };
  const street = facts.job_address?.street;
  if (street && /^\d/.test(street)) return { value: street, source: "stated", note: "Street address with house number. The subject is generic or empty." };
  const mat = materialString(facts.material);
  if (mat) return { value: mat, source: "inferred", note: "Built from the material format. No descriptive subject and no street address." };
  return { value: "", source: "blank", note: "No descriptive subject, no street address, and no material details." };
}

// ---------- job address: PDF title block first, then the email ----------
const ADDR_KEYS = ["street", "city", "state", "zip"];
const STATE_NAME = {
  alabama: "AL", alaska: "AK", arizona: "AZ", arkansas: "AR", california: "CA", colorado: "CO", connecticut: "CT",
  delaware: "DE", florida: "FL", georgia: "GA", hawaii: "HI", idaho: "ID", illinois: "IL", indiana: "IN", iowa: "IA",
  kansas: "KS", kentucky: "KY", louisiana: "LA", maine: "ME", maryland: "MD", massachusetts: "MA", michigan: "MI",
  minnesota: "MN", mississippi: "MS", missouri: "MO", montana: "MT", nebraska: "NE", nevada: "NV", "new hampshire": "NH",
  "new jersey": "NJ", "new mexico": "NM", "new york": "NY", "north carolina": "NC", "north dakota": "ND", ohio: "OH",
  oklahoma: "OK", oregon: "OR", pennsylvania: "PA", "rhode island": "RI", "south carolina": "SC", "south dakota": "SD",
  tennessee: "TN", texas: "TX", utah: "UT", vermont: "VT", virginia: "VA", washington: "WA", "west virginia": "WV",
  wisconsin: "WI", wyoming: "WY", "district of columbia": "DC", "washington dc": "DC", "washington d c": "DC",
  "british columbia": "BC", ontario: "ON", quebec: "QC", "puerto rico": "PR",
};
/** Job State is always the two-letter form: "Louisiana" and "la" both become "LA". */
export function shortState(raw) {
  const s = String(raw || "").trim().replace(/\./g, "").replace(/\s+/g, " ");
  if (!s) return "";
  if (/^[a-z]{2}$/i.test(s)) return s.toUpperCase();
  return STATE_NAME[s.toLowerCase()] || s;
}
const addrNorm = (k, v) => (k === "zip" ? String(v || "").replace(/\D/g, "").slice(0, 5) : k === "state" ? shortState(v) : norm(v));
const addrText = (a) => ADDR_KEYS.map((k) => a?.[k]).filter(Boolean).join(", ");

/**
 * Pick the job address.
 *  - The PDF title block has an address: it wins (even if the email also has one).
 *  - Only the email has an address: the email address is used.
 * The PDF and the email are not mixed by guess. A part the PDF left blank is filled from the email only when
 * the email address is clearly the same place (every part that both give is equal, and at least one part is shared).
 * Returns { addr, from: {street|city|state|zip: "pdf"|"email"|""}, warnings }.
 */
export function mergeJobAddress(pdfAddr, emailAddr) {
  const e = { ...(emailAddr || {}), state: shortState(emailAddr?.state) };
  const pdfNorm = pdfAddr ? { ...pdfAddr, state: shortState(pdfAddr.state) } : null;
  const from = {};
  const warnings = [];
  const pdfHas = !!pdfNorm && ADDR_KEYS.some((k) => pdfNorm[k]);
  if (!pdfHas) {
    const addr = {};
    for (const k of ADDR_KEYS) { addr[k] = e[k] || ""; from[k] = e[k] ? "email" : ""; }
    return { addr, from, warnings };
  }
  const emailHas = ADDR_KEYS.some((k) => e[k]);
  const shared = ADDR_KEYS.filter((k) => pdfNorm[k] && e[k]);
  const sameCity = emailHas && shared.length > 0 && shared.every((k) => addrNorm(k, pdfNorm[k]) === addrNorm(k, e[k]));
  const addr = {};
  let emailLeft = false; // an email part that was not used
  for (const k of ADDR_KEYS) {
    if (pdfNorm[k]) { addr[k] = pdfNorm[k]; from[k] = "pdf"; }
    else if (sameCity && e[k]) { addr[k] = e[k]; from[k] = "email"; }
    else { addr[k] = ""; from[k] = ""; if (e[k]) emailLeft = true; }
  }
  // Tell the user when the email gave an address part that was not used.
  const differs = emailHas && shared.some((k) => addrNorm(k, pdfNorm[k]) !== addrNorm(k, e[k]));
  if (differs || emailLeft) {
    warnings.push(`The email also gives an address (${addrText(e)}). The PDF title block address (${addrText(pdfNorm)}) was used. The two were not mixed. Check the address.`);
  }
  return { addr, from, warnings };
}

// ---------- Section 5: build every field ----------
const row = (field, value, source, note = "") => ({ field, value: value || "", source: value ? source : "blank", note });

export function buildRecord({ orderType, facts, pdf, pdfAddress, msg, fwd, customer, salesRep, today }) {
  const warnings = [];
  const contract = orderType === "Contract Order";
  const yard = orderType === "Yard Order";
  // Address: the PDF title block first, then the email. (pickJobName below still reads the email address only.)
  const merged = mergeJobAddress(pdfAddress?.address, facts.job_address);
  const addr = merged.addr;
  warnings.push(...merged.warnings);
  const pdfAddrNote = pdfAddress
    ? `PDF title block, exactly as printed (page ${pdfAddress.page ?? "?"}, ${pdfAddress.confidence} confidence). File: ${pdfAddress.file}.${pdfAddress.evidence ? ` Printed: "${pdfAddress.evidence}"` : ""}`
    : "";
  const addrRow = (field, key, emailNote) => (merged.from[key] === "pdf"
    ? row(field, addr[key], "pdf", pdfAddrNote)
    : row(field, addr[key], "stated", merged.from[key] === "email" && pdfAddress ? "From the email. The PDF title block did not give this part. The email address matches the PDF address." : emailNote));

  const name = pickJobName(orderType, { pdf, facts, subject: customer.subject });
  if (!name.value) warnings.push(`No Job Name. ${name.note}`);

  // Pick-Up / Delivery
  let pud;
  if (yard) {
    if (facts.delivery === "delivery") pud = row("Pick-Up / Delivery", "Jobsite Delivery", "stated", "The email asks for delivery.");
    else if (facts.delivery === "pickup") pud = row("Pick-Up / Delivery", "Pick-Up", "stated", "The email asks for pick-up.");
    else pud = row("Pick-Up / Delivery", "Pick-Up", "rule", "Yard order: Pick-Up unless the email says otherwise.");
  } else pud = row("Pick-Up / Delivery", "Jobsite Delivery", "rule", "");

  // Dates (Contract Order only)
  let dates = { bid: "", est: "", bidSource: "blank", estSource: "blank", how: "", warnings: [] };
  if (contract) {
    dates = computeDates({ bidIso: facts.bid_date?.iso, urgent: facts.urgent, today });
    warnings.push(...dates.warnings);
    if (facts.bid_date?.text && !facts.bid_date?.iso) warnings.push(`A date was found ("${facts.bid_date.text}") but it could not be read as one clear date. Check it.`);
  }
  const blankDates = contract ? "" : "Blank for yard and special orders.";

  const bt = facts.suggested_building_type;
  const mat = materialString(facts.material);

  const files = msg.attachments.map((a) => a.filename);
  const job = [
    row("Job Is", "Bidding", "rule"),
    row("Sales Rep", salesRep?.name, "inferred", salesRep ? `${salesRep.how} (${salesRep.email}). Ragic user match comes later.` : "No OMD address found."),
    row("Sales Stage", contract ? "Estimating" : "Requested", "rule"),
    row("Sales Substage", contract ? "0-Takeoff Needed" : "Active", "rule"),
    row("Scope", contract ? "Deck, Joist, Access" : "Deck", "rule"),
    pud,
    row("Job Name", name.value, name.source, name.note),
    addrRow("Job Address: Street", "street", "From the email."),
    addrRow("Job Address: City", "city", ""),
    addrRow("Job State", "state", addr.state ? "From the email address." : (pdfAddress ? "No state in the email or the PDF title block. Company state needs Ragic." : "No state in the email. Company state needs Ragic.")),
    addrRow("Job Address: Zip", "zip", ""),
    row("Bid Date", fmtDate(dates.bid), dates.bidSource, contract ? (facts.bid_date?.text ? `Customer wrote: "${facts.bid_date.text}". ${dates.how}` : dates.how) : blankDates),
    row("Estimate Due", fmtDate(dates.est), dates.estSource, contract ? dates.how : blankDates),
    row("Building Type", "", "blank", bt ? `Left blank (not sure). Suggested: ${bt}` : "Left blank."),
    row("Sales Office", "", "blank", "Ragic sets a default."),
    row("Construction Type", "", "blank"),
    row("(D) Level / (J) Level", "", "blank"),
    row("Bid Documents", files.length ? `${files.length} file${files.length > 1 ? "s" : ""}: ${files.join(", ")}` : "", "rule", "All files. The sales team moves them later."),
    row("Sales Notes", latestAsk(fwd.customerText), "stated", "Latest ask from the email. Greeting, signature and older thread are left out."),
  ];
  if (mat && !contract) job.push(row("Material (for the sales team)", mat, "inferred", "Built from the email text in the material format."));

  // Contact and company (Section 6). Ragic is not connected yet, so there is no lookup.
  const phones = pickPhones(facts.phones);
  warnings.push(...phones.warnings);
  const cust = customer;
  const dom = companyDomain(cust.email);
  let first = facts.contact?.first_name, last = facts.contact?.last_name, nameSrc = "stated";
  if (!first && !last && cust.name) {
    const parts = cust.name.split(/\s+/);
    last = parts.length > 1 ? parts.pop() : "";
    first = parts.join(" ");
    nameSrc = "inferred";
  }
  const contact = [
    row("Company Name", facts.company_name, "stated", "From the email signature. Not checked against Ragic."),
    row("Company Domain", dom, "inferred", "From the customer email address."),
    row("Company Phone", phones.company?.number, "stated", phones.company ? `Marked ${phones.company.label}` : ""),
    row("Contact First Name", first, nameSrc, nameSrc === "inferred" ? "From the forward header name." : ""),
    row("Contact Last Name", last, nameSrc),
    row("Contact Email", cust.email, "stated", cust.source),
    row("Contact Phone", phones.contact?.number, "stated", phones.contact ? `Marked ${phones.contact.label}` : ""),
  ];
  if (!cust.email) warnings.push("No customer email address found. Ragic cannot match a contact or company.");
  else if (!dom) warnings.push("The customer uses a free mail domain. It is not used to find the company.");
  if (!salesRep) warnings.push("No OMD (odonnellmetaldeck) address found. Sales Rep is blank.");

  return { job, contact, warnings, jobName: name };
}
