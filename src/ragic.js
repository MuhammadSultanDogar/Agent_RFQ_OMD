// Writes one job to the Ragic sheet in RAGIC_JOBS_URL.
// Field ids are from the Jobs sheet schema (sheet index 12).
// A value is sent only when that field is writable and the value is one of the sheet's options.
// Company and contact are links. The UI sends the link text found on the Contacts sheet.
// Other link and computed fields are still held back. Sales Notes is sent even though the sheet marks it read-only.

const SELECT = {
  "Order Type": { id: "1000174", options: ["Yard Order", "Special Order", "Contract Order"] },
  "Job Is": { id: "1000178", options: ["Budgeting", "Bidding", "Re-Bid", "Awarded", "Awarded to GC"] },
  Scope: { id: "1004137", options: ["Deck", "Joist", "Access."] },
};

const TEXT = {
  "Job Name": "1000140",
  "Bid Date": "1003879",
  "Estimate Due": "1004943",
  "Sales Stage": "1000175",
  "Sales Rep": "1000194",
  "Sales Office": "1003599",
  "Pick-Up / Delivery": "1000176",
  "Company-ID": "1000167",
  "Contact-ID": "1000158",
  "Sales Notes": "1000236",
};

const HELD = {
  "Job Address: Street": "The job street on this sheet is a computed field.",
  "Job Address: City": "The job city on this sheet is a computed field.",
  "Job State": "The job state on this sheet is a computed field.",
  "Job Address: Zip": "The job zip on this sheet is a computed field.",
  "Building Type": "Building Type is a link to another sheet.",
  "Construction Type": "Construction Type is a link to another sheet.",
  "(D) Level / (J) Level": "The sheet stores 1-Simple, 2-Intermediate, or 3-Complex, on two separate fields.",
  "Bid Documents": "Bid Documents is a file upload, not text.",
  "Company Name": "Company is written through Company-ID, not as a name.",
  "Contact Email": "Contact is written through Contact-ID, not as an email.",
};

/** Sheet URL plus the query the working Ragic call uses: ?api&v=3 */
export function ragicEndpoint(raw) {
  const u = new URL(String(raw).trim());
  const parts = u.search.replace(/^\?/, "").split("&").filter(Boolean);
  if (!parts.some((p) => p === "api" || p.startsWith("api="))) parts.push("api");
  if (!parts.some((p) => p.startsWith("v="))) parts.push("v=3");
  u.search = parts.join("&");
  return u.toString();
}

/** Create URL. Ragic recalculates formulas, loads defaults, and runs link-and-load. */
export function ragicCreateEndpoint(raw) {
  const u = new URL(ragicEndpoint(raw));
  u.searchParams.set("doFormula", "true");
  u.searchParams.set("doDefaultValue", "true");
  u.searchParams.set("doLinkLoad", "true");
  return u.toString();
}

export function buildJobForm(fields) {
  const payload = {};
  const sent = [];
  const skipped = [];
  const source = fields || {};
  for (const [field, raw] of Object.entries(source)) {
    const value = String(raw ?? "").trim();
    if (!value || field === "Sales Substage") continue;
    if (HELD[field]) {
      skipped.push({ field, reason: HELD[field] });
      continue;
    }
    if (SELECT[field]) {
      if (!SELECT[field].options.includes(value)) {
        skipped.push({ field, reason: `"${value}" is not one of the choices on this Ragic sheet.` });
        continue;
      }
      payload[SELECT[field].id] = value;
      sent.push(field);
      continue;
    }
    if (TEXT[field]) {
      payload[TEXT[field]] = value;
      sent.push(field);
      continue;
    }
    skipped.push({ field, reason: "This field is not mapped to a writable field on the Jobs sheet." });
  }
  const sub = String(source["Sales Substage"] ?? "").trim();
  if (sub) {
    const stage = String(source["Sales Stage"] ?? "").trim();
    payload["1000177"] = sub.includes("|") ? sub : (stage ? `${stage}|${sub}` : sub);
    sent.push("Sales Substage");
  }
  return { payload, sent, skipped };
}

export async function createRagicJob(fields, { fetchImpl = fetch, env = process.env } = {}) {
  const url = String(env.RAGIC_JOBS_URL || "").trim();
  const key = String(env.RAGIC_API_KEY || "").trim();
  if (!url || !key) {
    const err = new Error("Set RAGIC_JOBS_URL and RAGIC_API_KEY in the server environment.");
    err.statusCode = 503;
    throw err;
  }
  const built = buildJobForm(fields);
  if (!built.sent.length) {
    const err = new Error("None of the filled fields can be written to this Ragic sheet.");
    err.statusCode = 400;
    err.skipped = built.skipped;
    throw err;
  }
  let res;
  try {
    res = await fetchImpl(ragicCreateEndpoint(url), {
      method: "POST",
      headers: {
        Authorization: `Basic ${key}`,
        "Content-Type": "application/json",
      },
      body: JSON.stringify(built.payload),
    });
  } catch (e) {
    const cause = e.cause;
    const detail = [cause?.code, cause?.message].filter(Boolean).join(": ");
    const err = new Error(detail ? `Could not reach Ragic (${detail}).` : "Could not reach Ragic.");
    err.statusCode = 502;
    err.skipped = built.skipped;
    throw err;
  }
  const text = await res.text();
  let data = {};
  try { data = text ? JSON.parse(text) : {}; } catch { data = { raw: text.slice(0, 500) }; }
  if (!res.ok || (data.status && data.status !== "SUCCESS")) {
    const err = new Error(data.msg || data.message || data.raw || "Ragic rejected the job.");
    err.statusCode = res.status >= 400 ? res.status : 502;
    err.skipped = built.skipped;
    throw err;
  }
  return { ragicId: data.ragicId ?? data._ragicId ?? null, jobUrl: jobUrlFromRagic(data), sent: built.sent, skipped: built.skipped };
}

/** Field 1001200 (URLJob) is the link to the created record. Only an https URL is returned. */
export function jobUrlFromRagic(data) {
  const record = data && typeof data.data === "object" && data.data ? data.data : data;
  const raw = String(record?.["1001200"] ?? "").trim();
  return /^https:\/\/[^\s]+$/i.test(raw) ? raw : "";
}

/** Ragic phone queries match only the dashed form, 813-228-7728. */
export function dashedPhone(raw) {
  const digits = String(raw || "").replace(/\D/g, "");
  const d = digits.length === 11 && digits.startsWith("1") ? digits.slice(1) : digits;
  if (d.length !== 10) return "";
  return `${d.slice(0, 3)}-${d.slice(3, 6)}-${d.slice(6)}`;
}

const httpsUrl = (raw) => {
  const url = String(raw || "").trim();
  return /^https:\/\/[^\s]+$/i.test(url) ? url : "";
};

function fieldOf(rec, name, id) {
  const value = rec?.[name] ?? rec?.[id] ?? "";
  return String(value ?? "").trim();
}

function recordsOf(data) {
  if (!data || typeof data !== "object" || Array.isArray(data)) return [];
  return Object.entries(data)
    .filter(([key, value]) => value && typeof value === "object" && !Array.isArray(value) && (value._ragicId != null || /^\d+$/.test(key)))
    .map(([, value]) => value);
}

function companyOf(rec) {
  const link = fieldOf(rec, "Company-ID", "1000121");
  const name = fieldOf(rec, "(C) Name", "1002468") || link.split("|")[0].trim();
  const key = fieldOf(rec, "ID", "1002474");
  return {
    name,
    id: link || (name && key ? `${name} | ${key}` : key),
    key,
    url: httpsUrl(fieldOf(rec, "(C) Ragic URL", "1002467")),
  };
}

function contactOf(rec) {
  const link = fieldOf(rec, "Contact-ID", "1002316");
  const name = fieldOf(rec, "Contact Full Name", "1000244") || [fieldOf(rec, "First Name", "1000125"), fieldOf(rec, "Last Name", "1000242")].filter(Boolean).join(" ");
  const key = fieldOf(rec, "Auto-ID", "1000129");
  return {
    name,
    id: link || (name && key ? `${name} | ${key}` : key),
    key,
    url: httpsUrl(fieldOf(rec, "ContactURL", "1001508")),
    email: fieldOf(rec, "Email", "1000127").toLowerCase(),
    phone: fieldOf(rec, "Phone", "1000126"),
    salesOffice: fieldOf(rec, "Sales Office", "1004773").split("|")[0].trim(),
  };
}

function salesOfficeOf(rec) {
  return fieldOf(rec, "Sales Office", "1004773").split("|")[0].trim();
}

async function ragicGet(url, key, fetchImpl) {
  let res;
  try {
    res = await fetchImpl(url, { headers: { Authorization: `Basic ${key}` } });
  } catch (e) {
    const cause = e.cause;
    const detail = [cause?.code, cause?.message].filter(Boolean).join(": ");
    const err = new Error(detail ? `Could not reach Ragic (${detail}).` : "Could not reach Ragic.");
    err.statusCode = 502;
    throw err;
  }
  const text = await res.text();
  let data = {};
  try { data = text ? JSON.parse(text) : {}; } catch { data = { raw: text.slice(0, 300) }; }
  if (!res.ok || data.status === "ERROR" || data.status === "FAILURE") {
    const err = new Error(data.msg || data.message || data.raw || "Ragic rejected the lookup.");
    err.statusCode = res.status >= 400 ? res.status : 502;
    throw err;
  }
  return recordsOf(data);
}

function contactsQuery(base, fieldId, value) {
  const u = new URL(ragicEndpoint(base));
  u.searchParams.set("where", `${fieldId},eq,${value}`);
  return u.toString();
}

/**
 * Find the company, and the contact when the match is unique.
 * Order: contact email, contact phone, company phone. Website is not used.
 * Phones are queried as ###-###-####.
 */
export async function findCompany(query, { fetchImpl = fetch, env = process.env } = {}) {
  const base = String(env.RAGIC_CONTACTS_URL || "").trim();
  const key = String(env.RAGIC_API_KEY || "").trim();
  if (!base || !key) {
    const err = new Error("Set RAGIC_CONTACTS_URL and RAGIC_API_KEY in the server environment.");
    err.statusCode = 503;
    throw err;
  }
  const steps = [
    ["email", "1000127", String(query?.email || "").trim().toLowerCase()],
    ["contact phone", "1000126", dashedPhone(query?.contactPhone)],
    ["company phone", "1002491", dashedPhone(query?.companyPhone)],
  ];
  const tried = [];
  for (const [matchedBy, fieldId, value] of steps) {
    if (!value) continue;
    tried.push(matchedBy);
    const rows = await ragicGet(contactsQuery(base, fieldId, value), key, fetchImpl);
    if (!rows.length) continue;
    const companies = [...new Set(rows.map((row) => companyOf(row).id).filter(Boolean))];
    if (companies.length !== 1) {
      return { found: false, matchedBy, tried, note: "More than one company matched this value." };
    }
    const company = companyOf(rows[0]);
    const contact = rows.length === 1 ? contactOf(rows[0]) : null;
    const salesOffice = salesOfficeOf(rows[0]);
    return { found: true, matchedBy, tried, company, contact, salesOffice, matches: rows.length };
  }
  return { found: false, tried };
}
