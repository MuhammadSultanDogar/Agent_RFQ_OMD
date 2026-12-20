// One email in, one set of Ragic field values out. Nothing is sent to Ragic.
//
//  1. Split the rep's note from the customer's email, find the rep and the customer address (code)
//  2. Read the PDF title blocks. Job name only (AI, extract.js)
//  3. Read the facts in the email text (AI, one call, text only)
//  4. Check every fact against the email text (code)
//  5. Decide the order type (code, spec Section 4)
//  6. Fill the fields (code, spec Section 5 and 6)
import { splitForwarded, findCustomerEmail, findSalesRep, stripReplyPrefix, isOmdAddress } from "./forward.js";
import { isPdf } from "./emailParser.js";
import { decideOrderType, buildRecord, todayIso, dayName, norm, stripExt } from "./rules.js";
import { readEmailFacts, cleanFacts, EMPTY_FACTS } from "./facts.js";
import { extractTitleBlock } from "../extract.js";

export const MAX_PDFS = 3;

/**
 * The project site address from a PDF title block. Returns null when there is none.
 * A low-confidence address is not used (the title block may show an office address instead of the site).
 */
function pdfAddressOf(r, file, warnings) {
  const a = r.job_address;
  if (!r.title_block_found || !a) return null;
  const clean = (v) => (typeof v === "string" && v.trim() ? v.trim() : null);
  const state = clean(a.state);
  const address = {
    street: clean(a.street),
    city: clean(a.city),
    state: state && /^[a-z]{2}$/i.test(state) ? state.toUpperCase() : state,
    zip: clean(a.zip),
  };
  const printed = clean(a.evidence) ? ` The model quoted: "${clean(a.evidence)}".` : "";
  if (!Object.values(address).some(Boolean)) {
    warnings.push(`No project address was found in the title block of "${file}". It may show only office addresses.${printed}`);
    return null;
  }
  if (a.confidence === "low") {
    warnings.push(`An address was read from "${file}" but with low confidence. It may be an office address, so it was not used.${printed}`);
    return null;
  }
  if (!address.street) {
    const got = ["city", "state", "zip"].filter((k) => address[k]).map((k) => `${k}: ${address[k]}`).join(", ");
    warnings.push(`The title block address of "${file}" has no street (found ${got}). Check the title block.${printed}`);
  }
  return { address, page: a.page ?? null, confidence: a.confidence || "medium", evidence: clean(a.evidence) };
}

async function readPdfs(msg, readPdf, warnings) {
  const all = msg.attachments.filter(isPdf);
  if (all.length > MAX_PDFS) warnings.push(`${all.length} PDFs attached. Only the first ${MAX_PDFS} were read.`);
  const tried = [];
  for (const a of all.slice(0, MAX_PDFS)) {
    try {
      const r = await readPdf(a.content);
      let jobName = r.job_name?.value ? r.job_name : null;
      // The file name is never the job name.
      if (jobName && norm(jobName.value) === norm(stripExt(a.filename))) {
        warnings.push(`The name read from "${a.filename}" is the same as the file name. The file name is never the job name. Ignored.`);
        jobName = null;
      }
      tried.push({
        file: a.filename, titleBlockFound: !!r.title_block_found, location: r.title_block_location || null, jobName,
        address: pdfAddressOf(r, a.filename, warnings),
        address_raw: r.job_address || null, // the model's own answer, for checking
        warnings: r.warnings || [], pages: r._meta ? `${r._meta.pages_sent}/${r._meta.pages_total}` : null, usage: r._meta?.usage || null,
      });
      if (r.title_block_found && jobName) break; // one good title block is enough
    } catch (e) {
      tried.push({ file: a.filename, error: e.message });
      warnings.push(`Could not read "${a.filename}": ${e.message}`);
    }
  }
  return tried;
}

export async function processEmail(msg, { readFacts = readEmailFacts, readPdf = extractTitleBlock, now = new Date() } = {}) {
  const warnings = [...(msg.notes || [])];
  const fullText = msg.text || "";
  const fwd = splitForwarded(fullText);
  const salesRep = findSalesRep(msg, fullText);

  let customer = findCustomerEmail(fwd);
  if (!customer.email && msg.from?.address && !isOmdAddress(msg.from.address)) {
    customer = { email: msg.from.address, name: msg.from.name || customer.name, source: "From address of the email" };
  }
  customer.subject = stripReplyPrefix(fwd.headers.subject || msg.subject);

  // PDFs: job name from the title block. A readable title block also means "plans attached".
  const pdfTried = await readPdfs(msg, readPdf, warnings);
  const pdf = pdfTried.find((t) => t.titleBlockFound && t.jobName) || pdfTried.find((t) => t.titleBlockFound) || null;
  const plans = pdfTried.some((t) => t.titleBlockFound);
  // Project site address from a title block. The PDF used for the job name comes first.
  const addrHit = (pdf && pdf.address ? pdf : null) || pdfTried.find((t) => t.titleBlockFound && t.address) || null;
  const pdfAddress = addrHit ? { ...addrHit.address, file: addrHit.file } : null;
  if (pdfTried.length && !plans && !pdfTried.some((t) => t.error)) {
    warnings.push("A PDF is attached but no title block was found, so it is not counted as plans.");
  }

  // Facts from the email text. One text-only call. Skipped when the email has no text.
  const today = todayIso(now);
  let facts = { ...EMPTY_FACTS };
  let factsUsage = null;
  if (fwd.customerText.length >= 15) {
    const { data, usage } = await readFacts({ subject: customer.subject, repNote: fwd.repNote, customerText: fwd.customerText, today, weekday: dayName(today) });
    facts = cleanFacts(data, fullText, warnings);
    factsUsage = usage || null;
  } else {
    warnings.push("The email has almost no text. Only the PDF was used.");
  }

  const order = decideOrderType({ sheets: facts.sheets, sqft: facts.sqft, joist: facts.joist, plans });
  warnings.push(...order.warnings);

  const rec = buildRecord({ orderType: order.type, facts, pdf, pdfAddress, msg, fwd, customer, salesRep, today });
  warnings.push(...rec.warnings);

  return {
    order_type: order.type,
    order_reason: order.reason,
    order_basis: { sheets_or_pieces: facts.sheets, square_feet_or_squares: facts.sqft, joist: facts.joist, plans_attached: plans, evidence: facts.evidence },
    subject: customer.subject,
    forwarded: fwd.forwarded,
    rep_note: fwd.repNote,
    sales_rep: salesRep,
    customer: { email: customer.email, name: customer.name, source: customer.source },
    job: rec.job,
    contact: rec.contact,
    warnings: [...new Set(warnings)],
    pdf: { tried: pdfTried, used: pdf ? pdf.file : null },
    attachments: msg.attachments.map((a) => ({ filename: a.filename, size: a.content?.length ?? 0, pdf: isPdf(a) })),
    usage: { facts: factsUsage, pdfs: pdfTried.map((t) => t.usage).filter(Boolean) },
    not_connected: [
      "Ragic company and contact lookup (needs the Ragic API key)",
      "Ragic record create",
      "Reply email to the rep",
    ],
  };
}
