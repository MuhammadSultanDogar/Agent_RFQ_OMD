// Writes one job to the Ragic sheet in RAGIC_JOBS_URL.
// Field ids are from the Jobs sheet schema (sheet index 12).
// A value is sent only when that field is writable and the value is one of the sheet's options.
// Company, contact, and link fields are not sent: this sheet stores ids from other sheets, and those sheets were not given.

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
};

const HELD = {
  "Sales Notes": "Sales Notes is read-only on this sheet.",
  "Job Address: Street": "The job street on this sheet is a computed field.",
  "Job Address: City": "The job city on this sheet is a computed field.",
  "Job State": "The job state on this sheet is a computed field.",
  "Job Address: Zip": "The job zip on this sheet is a computed field.",
  "Building Type": "Building Type is a link to another sheet.",
  "Construction Type": "Construction Type is a link to another sheet.",
  "(D) Level / (J) Level": "The sheet stores 1-Simple, 2-Intermediate, or 3-Complex, on two separate fields.",
  "Bid Documents": "Bid Documents is a file upload, not text.",
  "Company Name": "Company is a link. The company sheet was not given.",
  "Contact Email": "Contact is a link. The contact sheet was not given.",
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
    res = await fetchImpl(ragicEndpoint(url), {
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
  if (!res.ok || data.status === "ERROR" || data.status === "FAILURE") {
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
