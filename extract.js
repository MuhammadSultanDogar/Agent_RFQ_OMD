import Anthropic from "@anthropic-ai/sdk";
import { PDFDocument } from "pdf-lib";
import { applyRules, mergeFacts } from "./rules.js";

export const MODEL = process.env.MODEL || "claude-haiku-5-5";
const MAX_PAGES = Number(process.env.MAX_PAGES || 4);
const MAX_PDFS = 3;

const SYSTEM = `You read RFQ emails for a steel deck and joist supplier, O'Donnell Metal Deck.
Emails have no fixed layout. Some are only a few lines. Some include plan PDFs.

Return only words that are written. If a value is missing, return null. Do not guess.
Do not invent a company name from the email domain.
Do not treat the email's sent date as the bid date. A bid date is a date the customer says to price by.
Copy spelling as printed. Holly Spring stays Holly Spring.
Phone numbers: contact_phone is the cell or direct line. company_phone is the office line. Leave the emergency line out.
Quantity unit is sheets, pieces, sq_ft, or squares. Use null when they do not say.
Joist is requested only when the email or the plans ask for joist.
Building type: set it only when it is clearly stated. Otherwise null, and put a hint in building_type_suggestion.
When PDFs are attached, read the title block wherever it sits on the page, and read the job address from the first 2 pages only.
pdf_job_name is the title-block name only. Do not copy that name into project_name, street, city, or any email field.
When no PDF is attached, set title_block_found to false and leave every pdf_ field null.`;

const TOOL = {
  name: "record_rfq",
  description: "Record facts copied from the email and, when present, the PDF title block.",
  input_schema: {
    type: "object",
    properties: {
      quantity_amount: { type: ["string", "null"], description: "Quantity as printed, such as 4,000. Null if none." },
      quantity_unit: { type: ["string", "null"], enum: ["sheets", "pieces", "sq_ft", "squares", null] },
      deck_depth: { type: ["string", "null"] },
      deck_type: { type: ["string", "null"], description: "Deck type letter as printed, such as B." },
      gauge: { type: ["string", "null"] },
      finish: { type: ["string", "null"], description: "Coating as printed, such as G-60." },
      length: { type: ["string", "null"] },
      joist_requested: { type: "boolean" },
      street: { type: ["string", "null"] },
      city: { type: ["string", "null"] },
      state: { type: ["string", "null"] },
      zip: { type: ["string", "null"] },
      project_name: { type: ["string", "null"], description: "Project name in the email body. Not the subject line." },
      bid_date_text: { type: ["string", "null"], description: "The bid date exactly as written in the body. Null if none." },
      bid_date_iso: { type: ["string", "null"], description: "YYYY-MM-DD when the printed bid date is unambiguous. Else null." },
      building_type: { type: ["string", "null"] },
      building_type_suggestion: { type: ["string", "null"] },
      contact_phone: { type: ["string", "null"] },
      company_phone: { type: ["string", "null"] },
      company_name: { type: ["string", "null"], description: "Company name only if it is written. Do not derive it from the domain." },
      title_block_found: { type: "boolean" },
      title_block_location: { type: ["string", "null"] },
      pdf_company_name: { type: ["string", "null"] },
      pdf_job_number: { type: ["string", "null"] },
      pdf_date: { type: ["string", "null"] },
      pdf_job_name: { type: ["string", "null"], description: "Job name exactly as printed in the title block." },
      pdf_street: { type: ["string", "null"] },
      pdf_city: { type: ["string", "null"] },
      pdf_state: { type: ["string", "null"] },
      pdf_zip: { type: ["string", "null"] },
      pdf_other_companies: {
        type: "array",
        items: {
          type: "object",
          properties: {
            name: { type: "string" },
            role: { type: "string", enum: ["architect", "engineer", "general_contractor", "owner", "other", "unknown"] },
          },
          required: ["name", "role"],
        },
      },
      pdf_other_dates: {
        type: "array",
        items: {
          type: "object",
          properties: { label: { type: "string" }, value: { type: "string" } },
          required: ["label", "value"],
        },
      },
    },
    required: [
      "quantity_amount", "quantity_unit", "joist_requested", "street", "city", "state", "zip",
      "project_name", "bid_date_text", "building_type", "company_name", "title_block_found",
      "pdf_job_name", "pdf_street", "pdf_city", "pdf_state", "pdf_zip",
    ],
  },
};

/** Keep only the first pages. Plan sets can have hundreds of pages. */
export async function firstPages(buf, max = MAX_PAGES) {
  try {
    const src = await PDFDocument.load(buf, { ignoreEncryption: true });
    const total = src.getPageCount();
    if (total <= max) return { buf, total, sent: total };
    const out = await PDFDocument.create();
    const pages = await out.copyPages(src, [...Array(max).keys()]);
    pages.forEach((p) => out.addPage(p));
    return { buf: Buffer.from(await out.save()), total, sent: max };
  } catch {
    return { buf, total: null, sent: null };
  }
}

function who(person) {
  if (!person || (!person.name && !person.email)) return "(none)";
  if (person.name && person.email) return `${person.name} <${person.email}>`;
  return person.name || person.email;
}

function emailBlock(email) {
  const body = email.body || "";
  const clipped = body.length > 20000 ? `${body.slice(0, 20000)}\n\n[email text was cut here]` : body;
  return [
    `Subject: ${email.subject || "(none)"}`,
    `From: ${who(email.from)}`,
    `To: ${(email.to || []).map(who).join("; ") || "(none)"}`,
    `Cc: ${(email.cc || []).map(who).join("; ") || "(none)"}`,
    `Sent: ${email.sent || "(none)"}`,
    `Forwarded: ${email.isForward ? "yes" : "no"}`,
    "",
    "Customer message:",
    clipped || "(empty)",
  ].join("\n");
}

async function askModel(email, pdfs) {
  const content = [];
  for (const pdf of pdfs) {
    content.push({
      type: "document",
      source: { type: "base64", media_type: "application/pdf", data: pdf.buf.toString("base64") },
    });
  }
  const pdfNote = pdfs.length
    ? pdfs.map((pdf, i) => `PDF ${i + 1}: ${pdf.name}. Pages sent: ${pdf.sent ?? "unknown"} of ${pdf.total ?? "unknown"}. Use pages 1 and 2 for the address.`).join("\n")
    : "No PDF was attached. Leave the title block empty.";
  content.push({ type: "text", text: `${pdfNote}\n\n${emailBlock(email)}` });

  const client = new Anthropic();
  const req = {
    model: MODEL,
    max_tokens: 4000,
    temperature: 0,
    system: SYSTEM,
    tools: [TOOL],
    messages: [{ role: "user", content }],
  };
  let res;
  try {
    res = await client.messages.create({ ...req, tool_choice: { type: "tool", name: TOOL.name } });
  } catch (e) {
    if (e.status !== 400 || !/tool_choice|temperature/.test(e.message || "")) throw e;
    const { temperature, ...rest } = req;
    res = await client.messages.create({
      ...rest,
      system: SYSTEM + `\nYou must answer by calling the ${TOOL.name} tool.`,
      tool_choice: { type: "auto" },
    });
  }
  const call = res.content.find((block) => block.type === "tool_use");
  if (!call) throw new Error("Model returned no result");
  return { input: call.input, usage: res.usage };
}

export async function extractRfq({ email, pdfs = [], otherAttachments = [], unread = [], warnings = [], today } = {}) {
  const sent = [];
  for (const pdf of pdfs.slice(0, MAX_PDFS)) {
    const trimmed = await firstPages(pdf.buf);
    sent.push({ name: pdf.name, ...trimmed });
  }
  const model = await askModel(email, sent);
  const facts = mergeFacts(email, model.input, { pdfCount: sent.length });
  const result = applyRules({
    email,
    facts,
    pdfNames: pdfs.map((pdf) => pdf.name),
    otherAttachments,
    unread,
    today,
  });
  if (pdfs.length > sent.length) warnings = [...warnings, `Only the first ${sent.length} PDFs were read.`];
  if (warnings.length) result.warnings.unshift(...warnings);
  result._meta = {
    model: MODEL,
    usage: model.usage,
    pdfs: sent.map((pdf) => ({ name: pdf.name, pages_total: pdf.total, pages_sent: pdf.sent })),
  };
  return result;
}
