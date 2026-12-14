// The AI step for the email text. It reports facts. It does not decide order type or fill Ragic fields.
// cleanFacts() then checks every fact against the email text and drops what is not there.
import Anthropic from "@anthropic-ai/sdk";
import { MODEL } from "../extract.js";
import { isValidIso, norm } from "./rules.js";

const str = (description) => ({ type: ["string", "null"], description });

export const FACTS_TOOL = {
  name: "record_email_facts",
  description: "Record the facts found in the customer's RFQ email.",
  input_schema: {
    type: "object",
    properties: {
      asks_sheets_or_pieces: { type: "boolean", description: "The customer gives a quantity in sheets or pieces." },
      asks_square_feet_or_squares: { type: "boolean", description: "The customer asks a quote in square feet or squares of deck." },
      asks_joist: { type: "boolean", description: "The customer asks for joists or joist girders." },
      urgent: { type: "boolean", description: "The customer uses urgent words: ASAP, urgent, rush, immediately, today." },
      delivery: { type: ["string", "null"], enum: ["pickup", "delivery", null], description: "Only if the email says pick-up or delivery." },
      evidence: {
        type: "object",
        description: "One short EXACT quote from the customer email for every flag that is true. null when the flag is false.",
        properties: {
          sheets_or_pieces: str("quote"), square_feet_or_squares: str("quote"), joist: str("quote"), urgent: str("quote"), delivery: str("quote"),
        },
        required: ["sheets_or_pieces", "square_feet_or_squares", "joist", "urgent", "delivery"],
      },
      bid_date: {
        type: "object",
        description: "The date the customer states for the bid or quote to be due.",
        properties: { text: str("Exactly as written."), iso: str("YYYY-MM-DD. Only if the day, month and year are clear. Use today's date to resolve words like Friday. Else null.") },
        required: ["text", "iso"],
      },
      project_name: str("Project name the customer states. Not the subject line. null if none."),
      job_address: {
        type: "object",
        description: "The job or delivery address in the email. Not the customer's office address.",
        properties: { street: str("With house number."), city: str(""), state: str("As written."), zip: str("") },
        required: ["street", "city", "state", "zip"],
      },
      material: {
        type: "object",
        description: "Deck material as stated. Copy each part as written.",
        properties: {
          qty: str("Quantity, as written."),
          unit: { type: ["string", "null"], enum: ["sheets", "pieces", "sq_ft", "squares", null] },
          depth: str("Deck depth, such as 1.5"), type: str("Deck type, such as B"), gauge: str("Gauge number, such as 22"),
          finish: str("Finish, such as G60 or galvanized"), length: str("Length, such as 20'"),
        },
        required: ["qty", "unit", "depth", "type", "gauge", "finish", "length"],
      },
      contact: {
        type: "object",
        properties: { first_name: str("The customer who wrote the email."), last_name: str("") },
        required: ["first_name", "last_name"],
      },
      company_name: str("The customer's company, from the signature."),
      phones: {
        type: "array",
        description: "Phone numbers of the customer and the customer's company, as written.",
        items: {
          type: "object",
          properties: { label: { type: "string", enum: ["cell", "direct", "office", "main", "fax", "other"] }, value: { type: "string" } },
          required: ["label", "value"],
        },
      },
      suggested_building_type: str("Only a suggestion, from the email. null if there is no clue."),
    },
    required: ["asks_sheets_or_pieces", "asks_square_feet_or_squares", "asks_joist", "urgent", "delivery", "evidence", "bid_date", "project_name", "job_address", "material", "contact", "company_name", "phones", "suggested_building_type"],
  },
};

const SYSTEM = `You read a customer RFQ email sent to a steel deck and joist supplier (O'Donnell Metal Deck, OMD).
Report facts. Do not decide anything else.

Rules:
- Facts come from the CUSTOMER email. The OMD rep's own note (above it) can only add urgency or a date.
- Copy text exactly as written. Do not fix spelling. Do not reformat.
- If something is not in the email, return null (or false). Do not guess.
- For every flag set to true, give a short EXACT quote in "evidence". If you cannot quote it, set the flag to false.
- Contact and phones: the customer who wrote the email, from the signature. Label each phone: cell, direct, office, main, fax, other.
- job_address is where the job or delivery is. It is not the customer's office address.
- Never use words from outside the email.`;

/** Call the model with a forced tool. Retries without options this model does not accept. */
export async function callTool({ system, user, tool, max_tokens = 1500 }) {
  const client = new Anthropic();
  const opt = { force: true, temp: true };
  for (let i = 0; i < 3; i++) {
    const req = {
      model: MODEL, max_tokens, tools: [tool],
      system: opt.force ? system : `${system}\nYou must answer by calling the ${tool.name} tool.`,
      tool_choice: opt.force ? { type: "tool", name: tool.name } : { type: "auto" },
      messages: [{ role: "user", content: user }],
    };
    if (opt.temp) req.temperature = 0; // same email, same answer
    try {
      const res = await client.messages.create(req);
      const call = res.content.find((b) => b.type === "tool_use");
      if (!call) throw new Error("Model returned no result");
      return { data: call.input, usage: res.usage };
    } catch (e) {
      if (e.status === 400 && opt.temp && /temperature/i.test(e.message)) { opt.temp = false; continue; }
      if (e.status === 400 && opt.force && /tool_choice/i.test(e.message)) { opt.force = false; continue; }
      throw e;
    }
  }
}

export async function readEmailFacts({ subject, repNote, customerText, today, weekday }) {
  const user = [
    `Today is ${today} (${weekday}).`,
    `Customer email subject: ${subject || "(none)"}`,
    repNote ? `OMD rep note (above the forwarded email):\n${repNote.slice(0, 2000)}` : "",
    `Customer email:\n${customerText.slice(0, 12000)}`,
  ].filter(Boolean).join("\n\n");
  return callTool({ system: SYSTEM, user, tool: FACTS_TOOL });
}

export const EMPTY_FACTS = {
  sheets: false, sqft: false, joist: false, urgent: false, delivery: null,
  bid_date: { text: null, iso: null }, project_name: null,
  job_address: { street: null, city: null, state: null, zip: null },
  material: { qty: null, unit: null, depth: null, type: null, gauge: null, finish: null, length: null },
  contact: { first_name: null, last_name: null }, company_name: null, phones: [], suggested_building_type: null, evidence: {},
};

/**
 * Check every fact against the email text.
 * A quote or a value that is not in the text is dropped, and a warning says so.
 * This is what keeps the AI from inventing data.
 */
export function cleanFacts(raw = {}, text, warnings) {
  const H = norm(text);
  const has = (v) => { const n = norm(v); return n.length > 0 && H.includes(n); };
  const keep = (v, label) => {
    if (v == null || String(v).trim() === "") return null;
    const s = String(v).trim();
    if (has(s)) return s;
    warnings.push(`Dropped ${label} "${s}": it is not in the email text.`);
    return null;
  };
  const ev = raw.evidence || {};
  const evOut = {};
  const flag = (value, key, label) => {
    if (value !== true) return false;
    const q = ev[key];
    if (q && norm(q).length >= 3 && H.includes(norm(q))) { evOut[key] = q; return true; }
    warnings.push(`Ignored "${label}": the quote the model gave is not in the email.`);
    return false;
  };

  const bdText = keep(raw.bid_date?.text, "bid date");
  let iso = raw.bid_date?.iso || null;
  if (!bdText || !isValidIso(iso)) iso = null;

  const a = raw.job_address || {}, m = raw.material || {};
  const state = keep(a.state, "state");
  const delivery = ["pickup", "delivery"].includes(raw.delivery) && flag(true, "delivery", "pick-up or delivery") ? raw.delivery : null;

  return {
    sheets: flag(raw.asks_sheets_or_pieces, "sheets_or_pieces", "sheets or pieces"),
    sqft: flag(raw.asks_square_feet_or_squares, "square_feet_or_squares", "square feet or squares"),
    joist: flag(raw.asks_joist, "joist", "joist"),
    urgent: flag(raw.urgent, "urgent", "urgent"),
    delivery,
    bid_date: { text: bdText, iso },
    project_name: keep(raw.project_name, "project name"),
    job_address: { street: keep(a.street, "street"), city: keep(a.city, "city"), state: state && /^[a-z]{2}$/i.test(state) ? state.toUpperCase() : state, zip: keep(a.zip, "zip") },
    material: {
      qty: keep(m.qty, "quantity"), unit: ["sheets", "pieces", "sq_ft", "squares"].includes(m.unit) ? m.unit : null,
      depth: keep(m.depth, "depth"), type: keep(m.type, "deck type"), gauge: keep(m.gauge, "gauge"), finish: keep(m.finish, "finish"), length: keep(m.length, "length"),
    },
    contact: { first_name: keep(raw.contact?.first_name, "first name"), last_name: keep(raw.contact?.last_name, "last name") },
    company_name: keep(raw.company_name, "company name"),
    phones: (raw.phones || [])
      .filter((p) => {
        if (!p || !p.value) return false;
        if (has(p.value)) return true;
        warnings.push(`Dropped phone "${p.value}": it is not in the email text.`);
        return false;
      })
      .map((p) => ({ label: p.label || "other", value: String(p.value).trim() })),
    evidence: evOut,
    suggested_building_type: raw.suggested_building_type || null, // a suggestion, shown as inferred
  };
}
