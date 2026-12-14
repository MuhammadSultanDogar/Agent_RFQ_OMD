import { bestBody, detectForward, isPdfBuffer } from "./parseMail.js";

const MAX_PDF_BYTES = 25 * 1024 * 1024;

function bad(message) {
  const err = new Error(message);
  err.statusCode = 400;
  return err;
}

function person(value) {
  if (!value || typeof value !== "object") return { name: null, email: null };
  const email = String(value.email || "").trim().toLowerCase() || null;
  const name = String(value.name || "").replace(/\s+/g, " ").trim() || null;
  return { name, email };
}

function people(value) {
  const list = Array.isArray(value) ? value : value ? [value] : [];
  return list.map(person).filter((item) => item.email || item.name);
}

function clip(value, max) {
  const text = String(value || "");
  return text.length > max ? text.slice(0, max) : text;
}

function fileName(value) {
  return String(value || "attachment").replace(/[/\\]/g, "").trim() || "attachment";
}

/**
 * Map one Outlook add-in request onto the email and PDF buffers the tool already uses.
 * This function does not store anything. storedOutlookItem turns the result into the paste text.
 */
export function fromOutlookItem(input) {
  const source = input && typeof input === "object" && !Array.isArray(input) ? input : {};
  const subject = clip(source.subject, 500).replace(/[\r\n]+/g, " ").trim();
  const text = clip(source.text, 200000);
  const html = clip(source.html, 400000);
  const body = bestBody(text, html);
  if (!subject && !body) throw bad("This email has no subject or message.");

  const email = {
    from: person(source.from),
    to: people(source.to),
    cc: people(source.cc),
    subject,
    sent: source.sent ? String(source.sent) : null,
    body,
    isForward: detectForward(subject, body),
    attachments: [],
    sourceName: "Outlook add-in",
  };

  const pdfs = [];
  const other = [];
  const warnings = [];
  for (const note of Array.isArray(source.notes) ? source.notes : []) {
    const line = String(note || "").trim();
    if (line) warnings.push(line);
  }

  for (const att of Array.isArray(source.attachments) ? source.attachments : []) {
    if (!att || typeof att !== "object") continue;
    const name = fileName(att.name);
    if (att.isInline && !isPdfBuffer(Buffer.alloc(0), name, att.contentType || "")) {
      warnings.push(`${name} is an image inside the message, such as a signature logo, and was ignored.`);
      continue;
    }
    const buf = Buffer.from(String(att.base64 || ""), "base64");
    if (!buf.length) {
      warnings.push(`${name} had no file contents, so it was not read.`);
      continue;
    }
    if (buf.length > MAX_PDF_BYTES) {
      warnings.push(`${name} is larger than 25 MB, which is too large for the add-in to send.`);
      continue;
    }
    if (isPdfBuffer(buf, name, att.contentType || "")) {
      pdfs.push({ name: name.toLowerCase().endsWith(".pdf") ? name : `${name}.pdf`, buf });
    } else {
      other.push(name);
    }
  }

  if (!pdfs.length) warnings.unshift("No PDF was attached.");
  else if (pdfs.length > 1) warnings.unshift(`This email has ${pdfs.length} PDFs.`);
  return { email, pdfs, otherAttachments: other, unread: [], warnings };
}

function formatPerson(person) {
  if (person?.name && person?.email) return `${person.name} <${person.email}>`;
  return person?.email || person?.name || "";
}

/** The same words a paste would contain, so the tool page can use its normal extract path. */
export function storedOutlookItem(input) {
  const prepared = fromOutlookItem(input);
  const emailText = [
    `From: ${formatPerson(prepared.email.from)}`,
    `To: ${prepared.email.to.map(formatPerson).filter(Boolean).join("; ")}`,
    `Cc: ${prepared.email.cc.map(formatPerson).filter(Boolean).join("; ")}`,
    `Sent: ${prepared.email.sent || ""}`,
    `Subject: ${prepared.email.subject || ""}`,
    "",
    prepared.email.body || "",
  ].join("\n");
  const dropNote = prepared.warnings
    .filter((line) => line !== "No PDF was attached." && !/^This email has \d+ PDFs\.$/.test(line))
    .join("\n");
  return { emailText, pdfs: prepared.pdfs, dropNote, notices: prepared.warnings };
}
