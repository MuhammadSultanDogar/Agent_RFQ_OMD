// Writes one job to the Ragic sheet in RAGIC_JOBS_URL.
// Field ids are from the Jobs sheet schema (sheet index 12).
// A value is sent only when that field is writable and the value is one of the sheet's options.
// Company and contact are links. The UI sends the link text found on the Contacts sheet.
// Sales Notes is sent even though the sheet marks it read-only.
// Job street, city, state, and zip are writable. Their formulas copy another address only for Pick-Up and Shop Delivery.

import { shortState } from "./rules.js";

const STATE_OPTIONS = [
  "AK", "AL", "AR", "AZ", "BC", "CA", "CO", "CT", "DC", "DE", "FL", "GA", "HI", "IA", "ID", "IL", "IN", "KS", "KY", "LA",
  "MA", "MD", "ME", "MI", "MN", "MO", "MS", "MT", "NC", "ND", "NE", "NH", "NJ", "NM", "NV", "NY", "OH", "OK", "ON", "OR",
  "PA", "PR", "QC", "RI", "SC", "SD", "TN", "TX", "UT", "VA", "VT", "WA", "WI", "WV", "WY",
];

const SUBSTAGE_OPTIONS = [
  "Requested|Active", "Requested|WO Customer", "Requested|WO Supplier", "Requested|DNB - OMD", "Requested|DNB - Customer", "Requested|Dead",
  "Estimating|0) Takeoff Strategy", "Estimating|1) RFI Needed", "Estimating|2) MFR Takeoff Requested", "Estimating|3) Estimate Needed",
  "Estimating|4) Estimate In Process", "Estimating|5) Review Needed", "Estimating|6) Review In Process", "Estimating|7) Costs",
  "Estimating|8) Pricing", "Estimating|9) Ready",
  "Quoted|Active", "Quoted|Dead", "Quoted|Lost", "Quoted|Pre-Order", "Quoted|Order", "Quoted|Cancelled",
];

const LEVEL_OPTIONS = ["1-Simple", "2-Intermediate", "3-Complex"];

const SELECT = {
  "Order Type": { id: "1000174", options: ["Yard Order", "Special Order", "Contract Order"] },
  "Job Is": { id: "1000178", options: ["Budgeting", "Bidding", "Re-Bid", "Awarded", "Awarded to GC"] },
  "Sales Stage": { id: "1000175", options: ["Requested", "Estimating", "Quoted"] },
  "Pick-Up / Delivery": {
    id: "1000176",
    options: ["Pick-Up", "Shop Delivery", "Jobsite Delivery"],
    alias: {
      "customer pick-up": "Pick-Up",
      "customer pickup": "Pick-Up",
      pickup: "Pick-Up",
      "pick up": "Pick-Up",
      delivery: "Jobsite Delivery",
    },
  },
  "Building Type": {
    id: "1005120",
    options: [
      "Church / Religious", "Distribution / Manufacturing / Warehouse", "Education", "Government / Public Works / Military",
      "Gym / Theater / Auditorium", "Hospital", "Industrial", "Other", "Pipe Bridge / Bridge", "Residential",
      "Retail / Office / Restaurant / Medical", "Self-Storage", "Transportation", "Water Treatment / Pump Station",
    ],
  },
  "Construction Type": { id: "1008644", options: ["Addition / Renovation", "New Construction"] },
};

const TEXT = {
  "Job Name": "1000140",
  "Job Address: Street": "1001588",
  "Job Address: City": "1001953",
  "Job Address: Zip": "1001955",
  "Sales Rep": "1000194",
  "Sales Office": "1003599",
  "Company-ID": "1000167",
  "Contact-ID": "1000158",
  "Sales Notes": "1000236",
};

const DATES = {
  "Bid Date": "1003879",
  "Estimate Due": "1004943",
};

const HELD = {
  "Bid Documents": "Bid Documents is a file upload, not text.",
  "Company Name": "Company is written through Company-ID, not as a name.",
  "Contact Email": "Contact is written through Contact-ID, not as an email.",
  "Material (for the sales team)": "Materials on this sheet is read-only.",
};

function selectValue(field, value) {
  const spec = SELECT[field];
  if (spec.options.includes(value)) return value;
  const alias = spec.alias?.[value.toLowerCase()];
  return alias && spec.options.includes(alias) ? alias : "";
}

function ragicDate(raw) {
  const text = String(raw || "").trim();
  const iso = text.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (iso) return `${iso[1]}/${iso[2]}/${iso[3]}`;
  const ymd = text.match(/^(\d{4})\/(\d{1,2})\/(\d{1,2})$/);
  if (ymd) return `${ymd[1]}/${ymd[2].padStart(2, "0")}/${ymd[3].padStart(2, "0")}`;
  const mdy = text.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2}|\d{4})$/);
  if (!mdy) return "";
  const year = mdy[3].length === 2 ? `20${mdy[3]}` : mdy[3];
  return `${year}/${mdy[1].padStart(2, "0")}/${mdy[2].padStart(2, "0")}`;
}

function scopeValues(raw) {
  const parts = String(raw || "").split(/\s*(?:,|&|\/|\band\b)\s*/i).map((part) => part.trim()).filter(Boolean);
  const mapped = [];
  for (const part of parts) {
    const value = /^access\.?$/i.test(part) ? "Access." : part;
    if (!["Deck", "Joist", "Access."].includes(value)) return [];
    if (!mapped.includes(value)) mapped.push(value);
  }
  return mapped;
}

function substageValue(sub, stage) {
  if (SUBSTAGE_OPTIONS.includes(sub)) return sub;
  const label = sub === "0-Takeoff Needed" || sub === "Takeoff Needed" ? "0) Takeoff Strategy" : sub;
  const combined = stage ? `${stage}|${label}` : label;
  return SUBSTAGE_OPTIONS.includes(combined) ? combined : "";
}

function levelValue(raw) {
  if (LEVEL_OPTIONS.includes(raw)) return raw;
  const key = raw.toLowerCase().replace(/^\d+\s*[-.)]?\s*/, "");
  if (key === "simple") return "1-Simple";
  if (key === "intermediate") return "2-Intermediate";
  if (key === "complex") return "3-Complex";
  return "";
}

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
    if (field === "(D) Level / (J) Level") {
      const level = levelValue(value);
      if (!level) {
        skipped.push({ field, reason: `"${value}" is not 1-Simple, 2-Intermediate, or 3-Complex.` });
        continue;
      }
      payload["1004262"] = level;
      payload["1008177"] = level;
      sent.push(field);
      continue;
    }
    if (DATES[field]) {
      const date = ragicDate(value);
      if (!date) {
        skipped.push({ field, reason: `"${value}" is not a date Ragic can store.` });
        continue;
      }
      payload[DATES[field]] = date;
      sent.push(field);
      continue;
    }
    if (field === "Scope") {
      const scope = scopeValues(value);
      if (!scope.length) {
        skipped.push({ field, reason: `"${value}" is not one of the choices on this Ragic sheet.` });
        continue;
      }
      payload["1004137"] = scope.length === 1 ? scope[0] : scope;
      sent.push(field);
      continue;
    }
    if (field === "Job State") {
      const state = shortState(value);
      if (!STATE_OPTIONS.includes(state)) {
        skipped.push({ field, reason: `"${value}" is not one of the choices on this Ragic sheet.` });
        continue;
      }
      payload["1001954"] = state;
      sent.push(field);
      continue;
    }
    if (SELECT[field]) {
      const chosen = selectValue(field, value);
      if (!chosen) {
        skipped.push({ field, reason: `"${value}" is not one of the choices on this Ragic sheet.` });
        continue;
      }
      payload[SELECT[field].id] = chosen;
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
    const chosen = substageValue(sub, stage);
    if (chosen) {
      payload["1000177"] = chosen;
      sent.push("Sales Substage");
    } else {
      skipped.push({ field: "Sales Substage", reason: `"${sub}" is not one of the choices on this Ragic sheet.` });
    }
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
