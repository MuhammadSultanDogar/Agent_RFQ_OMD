import Anthropic from "@anthropic-ai/sdk";
import { PDFDocument } from "pdf-lib";

export const MODEL = process.env.MODEL || "claude-haiku-5-5";
const MAX_PAGES = Number(process.env.MAX_PAGES || 4);

// The model can read the page as an image, so a title block in any corner works.
// It does not matter whether the PDF is scanned or has a text layer.
const field = (description) => ({
  type: "object",
  description,
  properties: {
    value: { type: ["string", "null"], description: "Exact text from the PDF. null if not found." },
    page: { type: ["integer", "null"], description: "1-based page where it was found." },
    evidence: { type: ["string", "null"], description: "Short quote or label next to the value." },
    confidence: { type: "string", enum: ["high", "medium", "low"] },
  },
  required: ["value", "page", "evidence", "confidence"],
});

const TOOL = {
  name: "record_title_block",
  description: "Record the details read from the title block of this PDF.",
  input_schema: {
    type: "object",
    properties: {
      title_block_found: { type: "boolean" },
      title_block_location: {
        type: ["string", "null"],
        description: "Where the title block is on the page. Example: 'bottom right, page 1'.",
      },
      company_name: field("Name of the company that issued the document or is bidding it. See rules."),
      job_number: field("Project or job number printed in the title block."),
      date: field("The main date in the title block. Keep the original format."),
      job_name: field("Project name exactly as printed. No clean-up."),
      job_address: {
        type: "object",
        description: "Address of the PROJECT SITE: where the building is being built. Never the office address of a company. See rules.",
        properties: {
          street: { type: ["string", "null"], description: "Street with house number, exactly as printed. null if not found." },
          city: { type: ["string", "null"], description: "City exactly as printed. null if not found." },
          state: { type: ["string", "null"], description: "State exactly as printed. null if not found." },
          zip: { type: ["string", "null"], description: "ZIP code exactly as printed. null if not found." },
          page: { type: ["integer", "null"], description: "1-based page where the address was found." },
          evidence: { type: ["string", "null"], description: "The printed address text and the label next to it." },
          confidence: { type: "string", enum: ["high", "medium", "low"] },
        },
        required: ["street", "city", "state", "zip", "page", "evidence", "confidence"],
      },
      other_companies: {
        type: "array",
        description: "Every other company name seen in the title block, with its role.",
        items: {
          type: "object",
          properties: {
            name: { type: "string" },
            role: { type: "string", enum: ["architect", "engineer", "general_contractor", "owner", "other", "unknown"] },
          },
          required: ["name", "role"],
        },
      },
      other_dates: {
        type: "array",
        description: "Other dates in the title block, such as revisions, issue date, or bid date.",
        items: {
          type: "object",
          properties: { label: { type: "string" }, value: { type: "string" } },
          required: ["label", "value"],
        },
      },
      warnings: { type: "array", items: { type: "string" } },
    },
    required: ["title_block_found", "company_name", "job_number", "date", "job_name", "job_address", "other_companies", "other_dates", "warnings"],
  },
};

const SYSTEM = `You read PDFs sent to a steel deck and joist supplier for quotes (RFQs).
Find the title block. It can be at the top, left, right, or bottom of the page. It is different on each PDF.
Extract: company name, job number, date, and job name.

Rules:
- Copy text exactly as printed. Do not fix spelling. Do not reformat.
- If a value is not on the page, return null. Do not guess.
- A title block often has several companies (architect, engineer, contractor, owner). Put the most likely sender or bidder in company_name. List the others in other_companies with their roles.
- A title block often has several dates (issue, revision, bid). Put the issue or bid date in date. Put the rest in other_dates with labels.
- If you are not sure, set confidence to low and add a warning.
- Set evidence to the label or words next to the value.

Project site address (job_address):
- It is the address of the project: the place where the building is being built.
- A title block usually also prints the OFFICE addresses of the architect, engineer, contractor and owner. Do NOT use those.
- Use only an address that is labeled as the project, site, job or location address, or that is printed next to the project name.
- If the only addresses on the page are company offices, return null for street, city, state and zip, and add a warning.
- The address is usually printed as lines under the project name: the street (with a house number) first, then the city, state and ZIP. Read every line of that block, including the first one.
- The title block can be rotated (for example 90 degrees along the edge of a large sheet). Turn the page in your mind and read each line.
- Copy each part exactly as printed. Do not guess a missing part. A city and state without a street is fine.
- Set evidence to the printed address and its label. If you are not sure it is the project site, set confidence to low.`;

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
    return { buf, total: null, sent: null }; // damaged PDF: send as is
  }
}

export async function extractTitleBlock(pdfBuffer, { emailText = "" } = {}) {
  const { buf, total, sent } = await firstPages(pdfBuffer);
  const client = new Anthropic(); // reads ANTHROPIC_API_KEY
  const content = [
    { type: "document", source: { type: "base64", media_type: "application/pdf", data: buf.toString("base64") } },
    { type: "text", text: emailText ? `Email text (may be empty or short):\n${emailText}` : "Read the title block." },
  ];
  const req = { model: MODEL, max_tokens: 2000, system: SYSTEM, tools: [TOOL], messages: [{ role: "user", content }] };
  let res;
  try {
    res = await client.messages.create({ ...req, tool_choice: { type: "tool", name: TOOL.name } });
  } catch (e) {
    // Some models (for example Sonnet 5.5) do not allow a forced tool call. Ask for it in the prompt instead.
    if (e.status !== 400 || !/tool_choice/.test(e.message)) throw e;
    res = await client.messages.create({
      ...req,
      system: SYSTEM + `\nYou must answer by calling the ${TOOL.name} tool.`,
      tool_choice: { type: "auto" },
    });
  }
  const call = res.content.find((b) => b.type === "tool_use");
  if (!call) throw new Error("Model returned no result");
  return { ...call.input, _meta: { model: MODEL, pages_total: total, pages_sent: sent, usage: res.usage } };
}
