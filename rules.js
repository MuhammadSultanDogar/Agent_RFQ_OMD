// Field rules from the RFQ spec. The model only reads words off the page.
// Order type, job name, dates, and sales rep are decided here, the same way every time.

export const OMD_DOMAIN = "odonnellmetaldeck.com";

const FREE_MAIL = new Set([
  "gmail.com", "googlemail.com", "yahoo.com", "yahoo.co.uk", "ymail.com",
  "hotmail.com", "outlook.com", "live.com", "msn.com", "aol.com",
  "icloud.com", "me.com", "mac.com", "proton.me", "protonmail.com",
  "gmx.com", "mail.com", "comcast.net", "sbcglobal.net", "att.net", "verizon.net",
]);

const GENERIC_SUBJECTS = new Set([
  "rfq", "quote", "quotes", "quotation", "pricing", "price", "request",
  "inquiry", "hi", "hello", "fyi", "info", "information", "question",
  "questions", "deck", "decking", "no subject", "(no subject)",
]);

const MONTHS = {
  january: 1, february: 2, march: 3, april: 4, may: 5, june: 6, july: 7,
  august: 8, september: 9, october: 10, november: 11, december: 12,
  jan: 1, feb: 2, mar: 3, apr: 4, jun: 6, jul: 7, aug: 8, sep: 9, sept: 9,
  oct: 10, nov: 11, dec: 12,
};

const UNIT_WORD = {
  sheets: /\bsheets?\b/i,
  pieces: /\b(?:pieces?|pcs)\b/i,
  sq_ft: /\b(?:sq\.?\s*ft\.?|sqft|square\s+feet|sf)\b/i,
  squares: /\bsquares?\b/i,
};

export function isOmd(email) {
  const host = String(email || "").toLowerCase().split("@")[1] || "";
  return host === OMD_DOMAIN || host.endsWith(`.${OMD_DOMAIN}`);
}

export function isFreeMail(email) {
  const host = String(email || "").toLowerCase().split("@")[1] || "";
  return FREE_MAIL.has(host);
}

export function domainOf(email) {
  const host = String(email || "").toLowerCase().split("@")[1] || "";
  return host || null;
}

export function formatPhone(raw) {
  if (!raw) return null;
  const letters = "22233344455566677778889999";
  const converted = String(raw).toUpperCase().replace(/[A-Z]/g, (ch) => letters[ch.charCodeAt(0) - 65] || "");
  const digits = converted.replace(/\D/g, "");
  const ten = digits.length === 11 && digits.startsWith("1") ? digits.slice(1) : digits;
  if (ten.length !== 10) return null;
  return `${ten.slice(0, 3)}-${ten.slice(3, 6)}-${ten.slice(6)}`;
}

export function parseDate(text) {
  if (!text) return null;
  const s = String(text).trim();
  let m;
  if ((m = s.match(/^(\d{4})-(\d{2})-(\d{2})$/))) return ymd(m[1], m[2], m[3]);
  if ((m = s.match(/^(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{2,4})$/))) {
    const year = m[3].length === 2 ? 2000 + Number(m[3]) : Number(m[3]);
    return ymd(year, m[1], m[2]);
  }
  if ((m = s.match(/^([A-Za-z]+)\s+(\d{1,2}),?\s+(\d{4})$/))) {
    const month = MONTHS[m[1].toLowerCase()];
    if (!month) return null;
    return ymd(m[3], month, m[2]);
  }
  if ((m = s.match(/^(\d{1,2})\s+([A-Za-z]+)\s+(\d{4})$/))) {
    const month = MONTHS[m[2].toLowerCase()];
    if (!month) return null;
    return ymd(m[3], month, m[1]);
  }
  return null;
}

function ymd(y, m, d) {
  const year = Number(y);
  const month = Number(m);
  const day = Number(d);
  const dt = new Date(Date.UTC(year, month - 1, day));
  if (dt.getUTCFullYear() !== year || dt.getUTCMonth() !== month - 1 || dt.getUTCDate() !== day) return null;
  return `${String(year).padStart(4, "0")}-${String(month).padStart(2, "0")}-${String(day).padStart(2, "0")}`;
}

/** Monday to Friday. n may be negative. Holidays are not skipped. */
export function addBusinessDays(iso, n) {
  const [y, m, d] = iso.split("-").map(Number);
  const date = new Date(Date.UTC(y, m - 1, d));
  let left = Math.abs(n);
  const step = n >= 0 ? 1 : -1;
  while (left > 0) {
    date.setUTCDate(date.getUTCDate() + step);
    const day = date.getUTCDay();
    if (day !== 0 && day !== 6) left--;
  }
  return date.toISOString().slice(0, 10);
}

export function todayInNewYork(now = new Date()) {
  return new Intl.DateTimeFormat("en-CA", {
    timeZone: "America/New_York",
    year: "numeric",
    month: "2-digit",
    day: "2-digit",
  }).format(now);
}

export function descriptiveSubject(subject) {
  if (!subject) return null;
  let s = String(subject).trim();
  let prev;
  do {
    prev = s;
    s = s.replace(/^\s*(re|fw|fwd)\s*:\s*/i, "").trim();
  } while (s !== prev);
  if (!s) return null;
  const key = s.toLowerCase().replace(/[.!]+$/g, "");
  if (GENERIC_SUBJECTS.has(key)) return null;
  return s;
}

export function sniffQuantities(text) {
  const rules = [
    { unit: "sheets", re: /\b(\d[\d,]*)\s*(sheets?)\b/gi },
    { unit: "pieces", re: /\b(\d[\d,]*)\s*(pieces?|pcs)\b/gi },
    { unit: "sq_ft", re: /\b(\d[\d,]*)\s*(sq\.?\s*ft\.?|sqft|square\s+feet|sf)\b/gi },
    { unit: "squares", re: /\b(\d[\d,]*)\s*(squares?)\b/gi },
  ];
  const found = [];
  for (const rule of rules) {
    for (const match of String(text || "").matchAll(rule.re)) {
      found.push({ amount: match[1], unit: rule.unit });
    }
  }
  return found;
}

/** Stacked or one-line US addresses. Used only when the model did not return that part. */
export function sniffPostal(text) {
  const src = String(text || "");
  const stacked = src.match(/(?:^|\n)[ \t]*(\d[^\n]{2,80})\n(?:[ \t]*\n)*[ \t]*([A-Za-z][A-Za-z .'-]{1,40})\n(?:[ \t]*\n)*[ \t]*([A-Z]{2})[ \t]+(\d{5}(?:-\d{4})?)/);
  if (stacked) return { street: stacked[1].trim(), city: stacked[2].trim(), state: stacked[3], zip: stacked[4] };
  const line = src.match(/(\d[^\n,]{2,80}),\s*([A-Za-z][A-Za-z .'-]{1,40}),\s*([A-Z]{2})\s+(\d{5}(?:-\d{4})?)/);
  if (line) return { street: line[1].trim(), city: line[2].trim(), state: line[3], zip: line[4] };
  const stateZip = src.match(/(?:^|[^A-Za-z])([A-Z]{2})\s+(\d{5}(?:-\d{4})?)(?!\d)/);
  if (stateZip) return { street: null, city: null, state: stateZip[1], zip: stateZip[2] };
  return {};
}

function sniffDeck(text) {
  const m = String(text || "").match(
    /(\d+(?:\.\d+)?|\d+\s+\d\/\d)\s+([A-Z])\s+(\d{1,2})\s*ga\.?\b(?:\s*[-–—]?\s*([A-Z]-?\d+))?/i,
  );
  if (!m) return {};
  return { depth: m[1], type: m[2].toUpperCase(), gauge: m[3], finish: m[4] || null };
}

function labeledPhone(text, labels) {
  const re = new RegExp(
    `(?:^|[^A-Za-z])(?:${labels})(?:\\s+(?:phone|line))?\\s*[-:]\\s*([+()0-9A-Za-z.][+()0-9A-Za-z.\\- ]{6,18})`,
    "i",
  );
  const m = String(text || "").match(re);
  return m ? m[1].trim() : null;
}

function clean(v) {
  if (v == null) return null;
  const s = String(v).trim();
  if (!s || s.toLowerCase() === "null" || s === "-") return null;
  return s;
}

function appears(hay, needle) {
  if (!hay || !needle) return false;
  const h = hay.toLowerCase().replace(/\s+/g, " ");
  const n = String(needle).toLowerCase().replace(/\s+/g, " ");
  return h.includes(n);
}

function keepToken(text, value) {
  const v = clean(value);
  if (!v) return null;
  const escaped = v.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  const m = String(text || "").match(new RegExp(`(^|[^A-Za-z])(${escaped})([^A-Za-z]|$)`, "i"));
  return m ? m[2] : null;
}

function amountAppears(text, amount) {
  const digits = String(amount || "").replace(/[^\d.]/g, "");
  if (!digits) return false;
  const plain = digits.replace(".", "\\.");
  const grouped = Number(digits).toLocaleString("en-US").replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  return new RegExp(`\\b${plain}\\b|\\b${grouped}\\b`).test(String(text || ""));
}

function usePhone(raw, body) {
  const printed = clean(raw);
  if (!printed) return null;
  const formatted = formatPhone(printed);
  const digits = printed.replace(/\D/g, "");
  const bodyDigits = String(body || "").replace(/\D/g, "");
  if (digits && !bodyDigits.includes(digits.length === 11 ? digits.slice(1) : digits)) return null;
  return formatted || printed;
}

/**
 * Keep model values only when they are written in the email.
 * Labeled phones, quantities, and deck marks are read here so a short email
 * does not depend on the model wording the same way twice.
 */
export function mergeFacts(email, model = {}, { pdfCount = 0 } = {}) {
  const body = email.body || "";
  const notes = [];
  const sniffed = sniffQuantities(body);
  let quantities = sniffed;
  if (!quantities.length && UNIT_WORD[model.quantity_unit] && UNIT_WORD[model.quantity_unit].test(body)) {
    const amount = clean(model.quantity_amount);
    quantities = [{
      amount: amount && amountAppears(body, amount) ? amount : null,
      unit: model.quantity_unit,
    }];
  }
  const families = new Set(quantities.map((q) => (q.unit === "sheets" || q.unit === "pieces" ? "count" : "area")));
  if (families.size > 1) notes.push("The email gives more than one quantity. Sheets or pieces decide the order type.");

  const deck = sniffDeck(body);
  const depth = deck.depth || (appears(body, model.deck_depth) ? clean(model.deck_depth) : null);
  const type = deck.type || keepToken(body, model.deck_type);
  const gauge = deck.gauge || (model.gauge && amountAppears(body, String(model.gauge).match(/\d+(\.\d+)?/)?.[0] || "") ? clean(model.gauge) : null);
  const finish = deck.finish || (appears(body, model.finish) ? clean(model.finish) : null);
  const length = appears(body, model.length) ? clean(model.length) : null;

  const cell = labeledPhone(body, "cell|mobile|direct") || clean(model.contact_phone);
  const office = labeledPhone(body, "office|main|phone|tel") || clean(model.company_phone);

  const postal = sniffPostal(body);
  const bidText = appears(body, model.bid_date_text) ? clean(model.bid_date_text) : null;
  let company = appears(body, model.company_name) ? clean(model.company_name) : null;
  const person = email.from?.name;
  if (company && person && company.toLowerCase() === person.toLowerCase()) company = null;

  let building = clean(model.building_type);
  let suggestion = clean(model.building_type_suggestion);
  if (building && !appears(body, building)) {
    if (pdfCount > 0) {
      /* a plan can name the building even when the email does not */
    } else {
      suggestion = suggestion || building;
      building = null;
    }
  }

  const pdf = pdfCount
    ? {
        found: !!model.title_block_found,
        location: clean(model.title_block_location),
        company_name: clean(model.pdf_company_name),
        job_number: clean(model.pdf_job_number),
        date: clean(model.pdf_date),
        job_name: clean(model.pdf_job_name),
        street: clean(model.pdf_street),
        city: clean(model.pdf_city),
        state: clean(model.pdf_state),
        zip: clean(model.pdf_zip),
        other_companies: Array.isArray(model.pdf_other_companies) ? model.pdf_other_companies : [],
        other_dates: Array.isArray(model.pdf_other_dates) ? model.pdf_other_dates : [],
      }
    : emptyPdf();

  return {
    quantities,
    depth,
    type,
    gauge,
    finish,
    length,
    joist: /\bjoists?\b/i.test(body) || (pdfCount > 0 && !!model.joist_requested),
    delivery: /\b(?:deliver|delivery|ship\s+to|jobsite|job\s+site)\b/i.test(body),
    pickup: /\b(?:pick\s?-?up|pickup|will\s+call)\b/i.test(body),
    asap: /\b(?:asap|a\.s\.a\.p\.?|rush|urgent|immediately|as\s+soon\s+as\s+possible)\b/i.test(body),
    street: appears(body, model.street) ? clean(model.street) : (postal.street || null),
    city: appears(body, model.city) ? clean(model.city) : (postal.city || null),
    state: keepToken(body, model.state) || postal.state || null,
    zip: keepToken(body, model.zip) || postal.zip || null,
    project_name: projectName(body, model.project_name),
    bid_date_text: bidText,
    bid_date_iso: bidText ? (parseDate(bidText) || clean(model.bid_date_iso)) : null,
    building_type: building,
    building_type_suggestion: suggestion,
    contact_phone: usePhone(cell, body),
    company_phone: usePhone(office, body),
    company_name: company,
    pdf,
    notes,
  };
}

function projectName(body, value) {
  const name = appears(body, value) ? clean(value) : null;
  if (!name || name.length > 120) return null;
  return name;
}

function emptyPdf() {
  return {
    found: false, location: null, company_name: null, job_number: null, date: null, job_name: null,
    street: null, city: null, state: null, zip: null, other_companies: [], other_dates: [],
  };
}

export function orderType({ quantities, plansAttached, joist }) {
  const units = new Set((quantities || []).map((q) => q.unit));
  const sheets = units.has("sheets") || units.has("pieces");
  const area = units.has("sq_ft") || units.has("squares");
  // A stated quantity decides the order. The PDF does not rename a yard or special order.
  if (sheets) {
    return {
      type: "Yard Order",
      reason: plansAttached
        ? "Quantity is in sheets or pieces. A PDF is attached, and sheets win over plans."
        : "Quantity is in sheets or pieces.",
    };
  }
  if (joist) return { type: "Contract Order", reason: "Joist was requested." };
  if (area) {
    return {
      type: "Special Order",
      reason: plansAttached
        ? "Quote is in square feet or squares. Job name comes from the email, not the PDF."
        : "Quote is in square feet or squares, and no plan PDF is attached.",
    };
  }
  if (plansAttached) return { type: "Contract Order", reason: "A plan PDF is attached." };
  return { type: "Contract Order", reason: "The request does not say sheets, pieces, square feet, or squares." };
}

function gaugeLabel(gauge) {
  const digits = String(gauge || "").match(/\d+(?:\.\d+)?/);
  return digits ? `${digits[0]} ga.` : null;
}

export function materialLine(facts, quantity) {
  if (!quantity?.amount || !quantity.unit) return null;
  const unitWord = quantity.unit === "sq_ft" ? "SQ FT"
    : quantity.unit === "squares" ? "SQ"
      : "PCS";
  const parts = [quantity.amount, unitWord];
  if (facts.depth) parts.push(facts.depth);
  if (facts.type) parts.push(facts.type);
  const gauge = gaugeLabel(facts.gauge);
  if (gauge) parts.push(gauge);
  if (facts.finish) parts.push(facts.finish);
  if (facts.length) parts.push(facts.length);
  if (!facts.depth && !facts.type && !gauge && !facts.finish && !facts.length) return null;
  return parts.join(" ");
}

function norm(s) {
  return String(s || "").toLowerCase().replace(/[^a-z0-9]+/g, " ").trim();
}

function pickPart(emailVal, pdfVal, preferPdf) {
  const primary = preferPdf ? pdfVal : emailVal;
  const fallback = preferPdf ? emailVal : pdfVal;
  const primarySource = preferPdf ? "PDF" : "email";
  const fallbackSource = preferPdf ? "email" : "PDF";
  if (primary && fallback && norm(primary) !== norm(fallback)) {
    return { value: primary, source: primarySource, conflict: fallbackSource };
  }
  if (primary) {
    const both = fallback && norm(primary) === norm(fallback);
    return { value: primary, source: both ? "email and PDF" : primarySource, conflict: null };
  }
  if (fallback) return { value: fallback, source: fallbackSource, conflict: null };
  return { value: null, source: "", conflict: null };
}

function splitName(name) {
  if (!name) return { first: null, last: null };
  const parts = name.trim().split(/\s+/);
  if (parts.length === 1) return { first: parts[0], last: null };
  return { first: parts[0], last: parts.slice(1).join(" ") };
}

function row(label, value, kind, source) {
  return { label, value: value || null, kind, source: source || "" };
}

function primaryQuantity(quantities, type) {
  if (type === "Yard Order") return quantities.find((q) => q.unit === "sheets" || q.unit === "pieces") || null;
  if (type === "Special Order") return quantities.find((q) => q.unit === "sq_ft" || q.unit === "squares") || null;
  return quantities[0] || null;
}

function jobNameYard(email, facts, quantity) {
  const subject = descriptiveSubject(email.subject);
  if (subject) return { value: subject, source: "Email subject" };
  const street = facts.street && /^\d/.test(facts.street.trim()) ? facts.street.trim() : null;
  if (street) return { value: street, source: "Street address" };
  const line = materialLine(facts, quantity);
  if (line) return { value: line, source: "Material line" };
  return { value: null, source: "" };
}

function jobNameContract(facts, email, fileName) {
  if (facts.pdf?.job_name) return { value: facts.pdf.job_name, source: "PDF title block" };
  if (facts.project_name) return { value: facts.project_name, source: "Email" };
  const subject = descriptiveSubject(email.subject);
  if (subject) return { value: subject, source: "Email subject" };
  if (fileName) return { value: fileName, source: "File name" };
  return { value: null, source: "" };
}

/**
 * @param {object} input
 * @param {object} input.email parsed email
 * @param {object} input.facts output of mergeFacts
 * @param {string[]} [input.pdfNames]
 * @param {string[]} [input.otherAttachments]
 * @param {string[]} [input.unread]
 * @param {string} [input.today] YYYY-MM-DD, America/New_York when omitted
 */
export function applyRules({
  email,
  facts,
  pdfNames = [],
  otherAttachments = [],
  unread = [],
  today,
} = {}) {
  const warnings = [...(facts.notes || [])];
  const plansAttached = pdfNames.length > 0;
  const decided = orderType({ quantities: facts.quantities, plansAttached, joist: facts.joist });
  if (facts.joist && decided.type !== "Contract Order") {
    warnings.push("Joist was also requested. Order type stayed " + decided.type + " because the email states a quantity.");
  }
  if (decided.reason.startsWith("The request does not say")) {
    warnings.push("Request is unclear. Order type set to Contract Order.");
  }

  const omd = [...(email.to || []), ...(email.cc || [])].filter((p) => isOmd(p.email));
  let salesRep = null;
  let salesRepSource = "";
  if (isOmd(email.from?.email)) {
    salesRep = email.from;
    salesRepSource = "From line. This person sent or forwarded the email.";
  } else if (omd.length) {
    salesRep = omd[0];
    salesRepSource = "First O'Donnell address on To or Cc.";
    if (omd.length > 1) warnings.push(`More than one O'Donnell recipient. Sales rep set to ${salesRep.name || salesRep.email}.`);
  } else {
    warnings.push("No sales rep. The email has no O'Donnell forwarder or recipient.");
  }

  const customer = customerOf(email);
  if (!customer?.email) warnings.push("No customer email address.");
  const free = customer?.email && isFreeMail(customer.email);
  if (free) warnings.push("Free mail address. Company was not taken from the domain.");
  const companyDomain = customer?.email && !free ? domainOf(customer.email) : null;
  const names = splitName(customer?.name);

  const preferPdf = decided.type === "Contract Order";
  const parts = {
    street: pickPart(facts.street, facts.pdf?.street, preferPdf),
    city: pickPart(facts.city, facts.pdf?.city, preferPdf),
    state: pickPart(facts.state, facts.pdf?.state, preferPdf),
    zip: pickPart(facts.zip, facts.pdf?.zip, preferPdf),
  };
  for (const [label, part] of Object.entries(parts)) {
    if (part.conflict) warnings.push(`PDF and email do not agree on ${label}. Used the ${part.source} value.`);
  }

  const quantity = primaryQuantity(facts.quantities || [], decided.type);
  const material = materialLine(facts, quantity);
  const named = decided.type === "Contract Order"
    ? jobNameContract(facts, email, pdfNames[0] || null)
    : jobNameYard(email, { ...facts, street: parts.street.value }, quantity);
  if (!named.value) warnings.push("Job name could not be set.");

  const dates = contractDates(decided.type, facts, today || todayInNewYork(), warnings);
  const delivery = deliveryField(decided.type, facts, warnings);

  const stage = decided.type === "Contract Order"
    ? { stage: "Estimating", sub: "0-Takeoff Needed", scope: "Deck, Joist, Access.", stageSource: "Contract Order rule" }
    : { stage: "Requested", sub: "Active", scope: "Deck", stageSource: `${decided.type} rule` };

  const phoneNote = (value, fallback) => (value ? "Email" : fallback);

  const rows = [
    row("Order Type", decided.type, "inferred", decided.reason),
    row("Job Is", "Bidding", "inferred", "Always Bidding."),
    row("Sales Rep", salesRep?.name || salesRep?.email || null, salesRep ? "inferred" : "blank", salesRep ? salesRepSource : "No O'Donnell forwarder or recipient."),
    row("Sales Stage", stage.stage, "inferred", stage.stageSource),
    row("Sales Substage", stage.sub, "inferred", stage.stageSource),
    row("Scope", stage.scope, "inferred", stage.stageSource),
    row("Pick-Up / Delivery", delivery.value, "inferred", delivery.source),
    row("Job Name", named.value, named.value ? (named.source.startsWith("PDF") || named.source.startsWith("Email") || named.source.startsWith("Street") || named.source.startsWith("File") || named.source.startsWith("Material") ? "stated" : "inferred") : "blank", named.value ? named.source : "No descriptive subject, street number, material line, or PDF job name."),
    row("Street", parts.street.value, parts.street.value ? "stated" : "blank", parts.street.value ? parts.street.source : "Not in the email or the PDF."),
    row("City", parts.city.value, parts.city.value ? "stated" : "blank", parts.city.value ? parts.city.source : "Not in the email or the PDF."),
    row("State", parts.state.value, parts.state.value ? "stated" : "blank", parts.state.value ? parts.state.source : "Not in the email or the PDF."),
    row("Zip", parts.zip.value, parts.zip.value ? "stated" : "blank", parts.zip.value ? parts.zip.source : "Not in the email or the PDF."),
    row("Job State", parts.state.value, parts.state.value ? "stated" : "blank", parts.state.value ? parts.state.source : "No state in the PDF or the email. Company state needs Ragic."),
    row("Bid Date", dates.bid.value, dates.bid.kind, dates.bid.source),
    row("Estimate Due", dates.due.value, dates.due.kind, dates.due.source),
    row("Building Type", facts.building_type, facts.building_type ? "stated" : "blank", facts.building_type ? "Email or PDF" : "Not stated. Left blank."),
    row("Material", material, material ? "stated" : "blank", material ? "Email" : "No deck line was stated."),
    row("Contact", customer?.name || null, customer?.name ? "stated" : "blank", customer?.name ? "Email" : "No contact name."),
    row("Contact email", customer?.email || null, customer?.email ? "stated" : "blank", customer?.email ? "Email, lowercase." : "No customer email address."),
    row("Contact phone", facts.contact_phone, facts.contact_phone ? "stated" : "blank", phoneNote(facts.contact_phone, "No cell or direct number.")),
    row("Company phone", facts.company_phone, facts.company_phone ? "stated" : "blank", phoneNote(facts.company_phone, "No office number.")),
    row("Company", facts.company_name, facts.company_name ? "stated" : "blank", facts.company_name ? "Email" : "Not in the email. Ragic lookup is not connected."),
    row("Company domain", companyDomain, companyDomain ? "inferred" : "blank", companyDomain ? "From the customer email address." : free ? "Free mail domain. Not used." : "No customer email address."),
    row("Sales Notes", customerMessage(email) || null, customerMessage(email) ? "stated" : "blank", "Customer email text."),
  ];
  if (facts.building_type_suggestion && !facts.building_type) {
    rows.splice(16, 0, row("Building Type suggestion", facts.building_type_suggestion, "inferred", "Not sure, so Building Type was left blank."));
  }

  if (otherAttachments.length) warnings.push(`These attachments are not PDFs, so they were not read: ${otherAttachments.join(", ")}.`);
  if (unread.length) warnings.push(`These files were not read: ${unread.join(", ")}. Drop an email (.eml, .msg, .txt) or a PDF.`);

  return {
    order_type: decided.type,
    order_type_reason: decided.reason,
    rows,
    blanks: [
      { label: "Sales Office", reason: "Left blank. Ragic sets a default." },
      { label: "Construction Type", reason: "Left blank." },
      { label: "(D) Level and (J) Level", reason: "Left blank." },
    ],
    contact: {
      name: customer?.name || null,
      first_name: names.first,
      last_name: names.last,
      email: customer?.email || null,
      phone: facts.contact_phone,
      company_phone: facts.company_phone,
      company_name: facts.company_name,
      company_domain: companyDomain,
    },
    warnings,
    pdf: facts.pdf,
    email: {
      subject: email.subject || "",
      from: email.from || null,
      to: email.to || [],
      cc: email.cc || [],
      sent: email.sent || null,
      is_forward: !!email.isForward,
    },
    attachments: { pdfs: pdfNames, other: otherAttachments, unread },
  };
}

function customerOf(email) {
  if (email.isForward || isOmd(email.from?.email)) {
    const inner = innerCustomers(email.body);
    return inner[0] || null;
  }
  if (email.from?.email && !isOmd(email.from.email)) return email.from;
  return null;
}

function innerCustomers(body) {
  const found = [];
  for (const match of String(body || "").matchAll(/^From:\s*(.+)$/gim)) {
    const person = parseOneAddress(match[1]);
    if (person?.email && !isOmd(person.email)) found.push(person);
  }
  return found;
}

function parseOneAddress(value) {
  const email = String(value || "").match(/([A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,})/i);
  if (!email) return null;
  let name = String(value).replace(email[0], "").replace(/[<>"']/g, " ").replace(/\s+/g, " ").trim();
  if (!name || name.toLowerCase() === email[1].toLowerCase()) name = null;
  return { name, email: email[1].toLowerCase() };
}

export function customerMessage(email) {
  const body = String(email.body || "").trim();
  if (!email.isForward) return body;
  const mark = body.match(/^-{5,}\s*original message\s*-{5,}\s*$|^_{10,}\s*$|^begin forwarded message:?\s*$/im);
  if (!mark) return body;
  const rest = body.slice(mark.index + mark[0].length).replace(/^\s+/, "");
  const lines = rest.split("\n");
  let i = 0;
  while (i < lines.length && /^(from|sent|to|cc|subject|date)\s*:/i.test(lines[i].trim())) i++;
  if (lines[i] && !lines[i].trim()) i++;
  return lines.slice(i).join("\n").trim() || body;
}

function deliveryField(type, facts, warnings) {
  if (type === "Yard Order") {
    if (facts.delivery) return { value: "Jobsite Delivery", source: "Yard Order is Pick-Up unless the email asks for delivery." };
    return { value: "Pick-Up", source: "Yard Order default." };
  }
  if (facts.pickup && !facts.delivery) {
    warnings.push(`The email says pick-up. ${type} still uses Jobsite Delivery.`);
  }
  return { value: "Jobsite Delivery", source: `${type} rule.` };
}

function contractDates(type, facts, today, warnings) {
  const blank = (source) => ({ value: null, kind: "blank", source });
  if (type !== "Contract Order") {
    if (facts.bid_date_text) {
      warnings.push(`The customer stated a date (${facts.bid_date_text}). Bid Date stays blank on a ${type}.`);
    }
    return {
      bid: blank(`Blank on a ${type}.`),
      due: blank(`Blank on a ${type}.`),
    };
  }
  if (facts.bid_date_text) {
    const iso = parseDate(facts.bid_date_text) || (parseDate(facts.bid_date_iso) ? facts.bid_date_iso : null);
    if (!iso) {
      warnings.push(`A date was stated but it could not be read: ${facts.bid_date_text}. Estimate Due was left blank.`);
      return {
        bid: { value: facts.bid_date_text, kind: "stated", source: "Email" },
        due: blank("The bid date could not be read, so Estimate Due was left blank."),
      };
    }
    return {
      bid: { value: facts.bid_date_text, kind: "stated", source: "The date the customer stated." },
      due: { value: addBusinessDays(iso, -3), kind: "inferred", source: "Bid Date minus 3 business days." },
    };
  }
  if (facts.asap) {
    const due = addBusinessDays(today, 3);
    const bid = addBusinessDays(due, 3);
    warnings.push(`ASAP request. Estimate Due is 3 business days out from ${today}. Bid Date is 3 business days after that.`);
    return {
      bid: { value: bid, kind: "inferred", source: `ASAP rule, counted from ${today}.` },
      due: { value: due, kind: "inferred", source: `3 business days out from ${today}.` },
    };
  }
  warnings.push("No bid date and no urgent words. Bid Date and Estimate Due were left blank.");
  return {
    bid: blank("No date was stated, and the email is not marked urgent."),
    due: blank("No date was stated, and the email is not marked urgent."),
  };
}
