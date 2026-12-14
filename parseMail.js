import { simpleParser } from "mailparser";
import MsgReader from "@kenjiuno/msgreader";

const HEADER_RE = /^(from|sent|to|cc|bcc|subject|date)\s*:\s*(.*)$/i;

export function emptyEmail() {
  return {
    from: { name: null, email: null },
    to: [],
    cc: [],
    subject: "",
    sent: null,
    body: "",
    isForward: false,
    attachments: [],
    sourceName: "",
  };
}

export function parseAddressList(value) {
  if (!value) return [];
  const people = [];
  for (const chunk of String(value).split(/;/)) {
    const pieces = chunk.split(/,(?=\s*[^,]*@)/);
    for (const piece of pieces) {
      const found = piece.match(/([A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,})/i);
      if (!found) continue;
      let name = piece.replace(found[0], "").replace(/[<>"']/g, " ").replace(/\s+/g, " ").trim();
      name = name.replace(/^[,.\s]+|[,.\s]+$/g, "");
      if (!name || name.toLowerCase() === found[1].toLowerCase()) name = null;
      people.push({ name, email: found[1].toLowerCase() });
    }
  }
  return people;
}

export function detectForward(subject, body) {
  if (/^\s*((re|fw|fwd)\s*:\s*)*(fw|fwd)\s*:/i.test(subject || "")) return true;
  return /^-{5,}\s*original message\s*-{5,}\s*$|^_{10,}\s*$|^begin forwarded message:?\s*$/im.test(body || "");
}

/** Outlook paste and .txt drops. These are not MIME messages. */
export function parseLoose(text) {
  const normalized = String(text || "").replace(/^\uFEFF/, "").replace(/\r\n/g, "\n").replace(/\r/g, "\n");
  const lines = normalized.split("\n");
  let i = 0;
  while (i < lines.length && !lines[i].trim()) i++;
  const start = i;
  const headers = {};
  const order = [];
  if (HEADER_RE.test(lines[i] || "")) {
    while (i < lines.length) {
      const line = lines[i];
      if (!line.trim()) {
        i++;
        break;
      }
      const match = line.match(HEADER_RE);
      if (match) {
        const key = match[1].toLowerCase();
        headers[key] = match[2].trim();
        order.push(key);
        i++;
        continue;
      }
      if (order.length && /^\s+\S/.test(line)) {
        headers[order[order.length - 1]] += ` ${line.trim()}`;
        i++;
        continue;
      }
      break;
    }
  }
  const sawHeader = order.length > 0;
  const body = lines.slice(sawHeader ? i : start).join("\n").trim();
  const from = parseAddressList(headers.from || "")[0] || { name: null, email: null };
  const subject = headers.subject || "";
  return {
    from,
    to: parseAddressList(headers.to || ""),
    cc: [...parseAddressList(headers.cc || ""), ...parseAddressList(headers.bcc || "")],
    subject,
    sent: headers.sent || headers.date || null,
    body,
    isForward: detectForward(subject, body),
    attachments: [],
    sourceName: "",
  };
}

function htmlToText(html) {
  return String(html || "")
    .replace(/<style[\s\S]*?<\/style>/gi, "")
    .replace(/<script[\s\S]*?<\/script>/gi, "")
    .replace(/<br\s*\/?>/gi, "\n")
    .replace(/<\/(p|div|tr|li|h[1-6]|table)>/gi, "\n")
    .replace(/<td[^>]*>/gi, " ")
    .replace(/<[^>]+>/g, "")
    .replace(/&nbsp;/gi, " ")
    .replace(/&amp;/gi, "&")
    .replace(/&lt;/gi, "<")
    .replace(/&gt;/gi, ">")
    .replace(/&#39;/gi, "'")
    .replace(/&quot;/gi, '"')
    .replace(/\n{3,}/g, "\n\n")
    .trim();
}

function decodeText(buf) {
  if (buf.length >= 2 && buf[0] === 0xff && buf[1] === 0xfe) return buf.toString("utf16le");
  if (buf.length >= 3 && buf[0] === 0xef && buf[1] === 0xbb && buf[2] === 0xbf) return buf.subarray(3).toString("utf8");
  return buf.toString("utf8");
}

function looksLikeMime(buf) {
  const head = buf.subarray(0, 4000).toString("utf8");
  return /MIME-Version:|Content-Type:|Content-Transfer-Encoding:|\nReceived:/i.test(head);
}

function isOle(buf) {
  return buf.length >= 4 && buf[0] === 0xd0 && buf[1] === 0xcf && buf[2] === 0x11 && buf[3] === 0xe0;
}

export function isPdfBuffer(buf, name = "", type = "") {
  const n = String(name || "").toLowerCase();
  const t = String(type || "").toLowerCase();
  if (n.endsWith(".pdf") || t.includes("pdf")) return true;
  return buf && buf.length >= 4 && buf.subarray(0, 4).toString() === "%PDF";
}

export function kindOf(name, mime, buf) {
  const n = String(name || "").toLowerCase();
  const m = String(mime || "").toLowerCase();
  if (n.endsWith(".pdf") || m === "application/pdf" || (buf && isPdfBuffer(buf))) return "pdf";
  if (n.endsWith(".msg") || m === "application/vnd.ms-outlook" || (buf && isOle(buf))) return "email";
  if (n.endsWith(".eml") || m === "message/rfc822" || n.endsWith(".txt") || m === "text/plain") return "email";
  if (buf && looksLikeMime(buf)) return "email";
  return "unknown";
}

function mapMailparser(list) {
  return (list?.value || [])
    .map((v) => ({ name: v.name || null, email: (v.address || "").toLowerCase() || null }))
    .filter((v) => v.email);
}

function looksHtml(value) {
  return /<(?:html|body|div|table|p|br|span)\b/i.test(value);
}

export function bestBody(text, html) {
  let plain = String(text || "").replace(/\u00a0/g, " ").trim();
  if (looksHtml(plain)) plain = htmlToText(plain);
  const fromHtml = html ? htmlToText(html) : "";
  if (fromHtml.length > plain.length + 40) return fromHtml;
  return plain || fromHtml;
}

function normalizeMailBuffer(buf) {
  if (buf.length >= 3 && buf[0] === 0xef && buf[1] === 0xbb && buf[2] === 0xbf) return buf.subarray(3);
  if (buf.length >= 2 && buf[0] === 0xff && buf[1] === 0xfe) {
    return Buffer.from(buf.toString("utf16le").replace(/^\uFEFF/, ""), "utf8");
  }
  if (buf.length >= 2 && buf[0] === 0xfe && buf[1] === 0xff) {
    const swapped = Buffer.alloc(buf.length - (buf.length % 2));
    for (let i = 0; i + 1 < buf.length; i += 2) {
      swapped[i] = buf[i + 1];
      swapped[i + 1] = buf[i];
    }
    return Buffer.from(swapped.toString("utf16le").replace(/^\uFEFF/, ""), "utf8");
  }
  return buf;
}

export async function parseEml(buf) {
  const parsed = await simpleParser(normalizeMailBuffer(buf));
  const from = mapMailparser(parsed.from)[0] || { name: null, email: null };
  const subject = parsed.subject || "";
  let html = parsed.html || "";
  if (!html) {
    const htmlFile = (parsed.attachments || []).find((file) => /html/i.test(file.contentType || ""));
    if (htmlFile?.content) html = htmlFile.content.toString("utf8");
  }
  const body = bestBody(parsed.text, html);
  let subjectText = subject;
  if (!subjectText && html) {
    const title = html.match(/<title[^>]*>([\s\S]*?)<\/title>/i);
    if (title) subjectText = htmlToText(title[1]);
  }
  const sentHeader = parsed.headers?.get?.("sent");
  const attachments = [];
  for (const file of parsed.attachments || []) {
    const pdf = isPdfBuffer(file.content, file.filename, file.contentType);
    const htmlPart = /html/i.test(file.contentType || "") && !pdf;
    const namedFile = file.contentDisposition === "attachment" && file.filename;
    if ((file.contentDisposition === "inline" || htmlPart) && !pdf && !(htmlPart && namedFile)) continue;
    attachments.push({
      filename: file.filename || "attachment",
      contentType: file.contentType || "",
      content: Buffer.from(file.content),
    });
  }
  return {
    from,
    to: mapMailparser(parsed.to),
    cc: mapMailparser(parsed.cc),
    subject: subjectText,
    sent: sentHeader || (parsed.date ? parsed.date.toUTCString() : null),
    body,
    isForward: detectForward(subjectText, body),
    attachments,
    sourceName: "",
  };
}

function smtp(value) {
  const found = String(value || "").match(/([A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,})/i);
  return found ? found[1].toLowerCase() : null;
}

export function parseMsg(buf) {
  let info;
  let reader;
  try {
    reader = new MsgReader(buf);
    info = reader.getFileData();
  } catch {
    const err = new Error("Could not read this .msg file. Save the email as .eml and drop that instead.");
    err.statusCode = 400;
    throw err;
  }
  const fromEmail = smtp(info.senderSmtpAddress) || smtp(info.senderEmail) || smtp(info.headers);
  let fromName = info.senderName || null;
  if (fromName && (fromName.includes("/") || fromName.toLowerCase() === fromEmail)) fromName = null;
  const to = [];
  const cc = [];
  for (const person of info.recipients || []) {
    const entry = { name: person.name || null, email: smtp(person.smtpAddress) || smtp(person.email) };
    if (!entry.email && !entry.name) continue;
    if (person.recipType === "cc" || person.recipType === "bcc") cc.push(entry);
    else to.push(entry);
  }
  const subject = info.subject || "";
  const body = String(info.body || "").replace(/\r\n/g, "\n").trim();
  const attachments = [];
  for (const item of info.attachments || []) {
    if (item.pidContentId && !String(item.fileName || item.fileNameShort || "").toLowerCase().endsWith(".pdf")) continue;
    let content;
    try {
      content = reader.getAttachment(item)?.content;
    } catch {
      continue;
    }
    if (!content) continue;
    attachments.push({
      filename: item.fileName || item.fileNameShort || item.name || "attachment",
      contentType: item.attachMimeTag || "",
      content: Buffer.from(content),
    });
  }
  return {
    from: { name: fromName, email: fromEmail },
    to,
    cc,
    subject,
    sent: info.messageDeliveryTime || info.clientSubmitTime || info.creationTime || null,
    body,
    isForward: detectForward(subject, body),
    attachments,
    sourceName: "",
  };
}

export async function parseEmailFile(name, buf) {
  const bytes = normalizeMailBuffer(buf);
  const lower = String(name || "").toLowerCase();
  if (lower.endsWith(".msg") || isOle(bytes)) return parseMsg(bytes);
  if (lower.endsWith(".eml") || looksLikeMime(bytes)) {
    try {
      const parsed = await parseEml(buf);
      if (parsed.subject || parsed.from.email || parsed.body || parsed.attachments.length) return parsed;
    } catch {
      /* fall through to the plain-text parser */
    }
  }
  const email = parseLoose(decodeText(buf));
  return email;
}

function bad(message) {
  const err = new Error(message);
  err.statusCode = 400;
  return err;
}

/**
 * Split an upload into one email plus any PDFs, including PDFs nested in the email.
 * files: [{ originalname, mimetype, buffer }]
 */
export async function prepareInputs(files, emailText = "") {
  const pdfs = [];
  const emails = [];
  const unread = [];
  const warnings = [];
  let parsedFile = false;
  for (const file of files || []) {
    const name = file.originalname || file.name || "file";
    const buf = Buffer.isBuffer(file.buffer) ? file.buffer : Buffer.from(file.buffer);
    const kind = kindOf(name, file.mimetype, buf);
    if (!buf.length && kind !== "pdf") {
      warnings.push(`${name} arrived empty. Drag the email onto the desktop, then drop that .msg file here.`);
      continue;
    }
    if (kind === "pdf") pdfs.push({ name, buf });
    else if (kind === "email") {
      try {
        const parsed = await parseEmailFile(name, buf);
        parsed.sourceName = name;
        emails.push(parsed);
        parsedFile = true;
      } catch (e) {
        warnings.push(e.message || `Could not read ${name}.`);
      }
    } else unread.push(name);
  }
  // A saved .msg already contains the message. The pasted text is the fallback
  // when Outlook gives the browser an empty file plus the message text.
  if (!parsedFile && String(emailText || "").trim()) {
    const pasted = parseLoose(emailText);
    pasted.sourceName = "pasted text";
    emails.push(pasted);
  }

  let email = emails[0] || emptyEmail();
  if (emails.length > 1) {
    const extras = emails.slice(1).map((item) => item.body).filter((body) => body && body !== email.body);
    if (extras.length) {
      email = { ...email, body: [email.body, ...extras].filter(Boolean).join("\n\n") };
      warnings.push("More than one email was dropped. The text was combined.");
    }
  }

  const other = [];
  for (const item of emails) {
    for (const attachment of item.attachments || []) {
      const content = Buffer.isBuffer(attachment.content) ? attachment.content : Buffer.from(attachment.content);
      if (isPdfBuffer(content, attachment.filename, attachment.contentType)) {
        pdfs.push({ name: attachment.filename || "attachment.pdf", buf: content });
      } else if (attachment.filename) other.push(attachment.filename);
    }
  }

  const seen = new Set();
  const unique = [];
  for (const pdf of pdfs) {
    const key = `${pdf.name}:${pdf.buf.length}`;
    if (seen.has(key)) continue;
    seen.add(key);
    unique.push(pdf);
  }

  if (!email.body && !email.subject && !unique.length) {
    throw bad(warnings[0] || (unread.length
      ? `Cannot read ${unread.join(", ")}. Drop an email (.eml, .msg, .txt) or a PDF.`
      : "Drop an email or a PDF, or paste the email text."));
  }
  return { email, pdfs: unique, otherAttachments: other, unread, warnings };
}
