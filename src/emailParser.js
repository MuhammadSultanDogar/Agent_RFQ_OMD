// Reads a dropped email file (.eml or .msg) into plain data. No AI.
import path from "node:path";
import mailparser from "mailparser";
import MsgNs from "@kenjiuno/msgreader";

const { simpleParser } = mailparser;
let MsgReader = MsgNs;
while (typeof MsgReader !== "function" && MsgReader?.default) MsgReader = MsgReader.default;

const TYPES = { ".pdf": "application/pdf", ".eml": "message/rfc822", ".msg": "application/vnd.ms-outlook", ".xlsx": "application/vnd.ms-excel", ".docx": "application/msword", ".png": "image/png", ".jpg": "image/jpeg", ".jpeg": "image/jpeg" };
const guessType = (name) => TYPES[path.extname(name || "").toLowerCase()] || "application/octet-stream";

export const isPdf = (a) =>
  /pdf/i.test(a.contentType || "") || /\.pdf$/i.test(a.filename || "") || (a.content && a.content.subarray(0, 5).toString() === "%PDF-");
const isEmailFile = (a) => /message\/rfc822|ms-outlook/i.test(a.contentType || "") || /\.(eml|msg)$/i.test(a.filename || "");

export function htmlToText(html) {
  return String(html || "")
    .replace(/<(style|script)[\s\S]*?<\/\1>/gi, "")
    .replace(/<br\s*\/?>|<\/(p|div|tr|li|h\d)>/gi, "\n")
    .replace(/<[^>]+>/g, "")
    .replace(/&nbsp;/g, " ").replace(/&amp;/g, "&").replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&#39;/g, "'")
    .replace(/[ \t]+\n/g, "\n").replace(/\n{3,}/g, "\n\n")
    .trim();
}

async function parseEml(buf) {
  const m = await simpleParser(buf);
  const f = m.from?.value?.[0] || {};
  const people = (list) => (list?.value || []).map((v) => String(v.address || "").toLowerCase()).filter(Boolean);
  return {
    subject: m.subject || "",
    from: { name: f.name || "", address: (f.address || "").toLowerCase() },
    recipients: [...people(m.to), ...people(m.cc)],
    date: m.date || null,
    text: (m.text || htmlToText(m.html)).trim(),
    attachments: (m.attachments || [])
      .filter((a) => !a.related) // skip inline pictures (logos in signatures)
      .map((a) => ({ filename: a.filename || "attachment", contentType: a.contentType, content: a.content })),
  };
}

function parseMsg(buf) {
  const ab = buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength);
  const reader = new MsgReader(ab);
  const d = reader.getFileData();
  if (!d || d.error) throw new Error(`Cannot read this .msg file${d?.error ? `: ${d.error}` : "."}`);
  // Internal senders can show an Exchange path instead of an address. Use the SMTP address.
  let address = d.senderSmtpAddress || (String(d.senderEmail || "").includes("@") ? d.senderEmail : "");
  if (!address && d.headers) address = (String(d.headers).match(/^From:.*?([\w.%+'-]+@[\w.-]+\.\w+)/im) || [])[1] || "";
  const html = d.bodyHtml || (d.html ? Buffer.from(d.html).toString("utf8") : "");
  const recipients = (d.recipients || [])
    .map((r) => String(r.smtpAddress || r.email || "").toLowerCase())
    .filter((addr) => addr.includes("@"));
  return {
    subject: d.subject || "",
    from: { name: d.senderName || "", address: address.toLowerCase() },
    recipients,
    date: null,
    text: (d.body || htmlToText(html)).trim(),
    attachments: (d.attachments || [])
      .filter((a) => !a.attachmentHidden)
      .map((a) => {
        const { fileName, content } = reader.getAttachment(a);
        const filename = fileName || a.fileName || a.name || "attachment";
        return { filename, contentType: guessType(filename), content: Buffer.from(content) };
      }),
  };
}

/**
 * Parse one .eml or .msg file.
 * If the rep used "Forward as attachment", the customer email is an attachment inside.
 * We open it and join the two so the rest of the code sees one forwarded email.
 */
export async function parseEmailFile(buf, filename, depth = 0) {
  const base = /\.msg$/i.test(filename) ? parseMsg(buf) : await parseEml(buf);
  const keep = [];
  let inner = null;
  for (const a of base.attachments) {
    if (depth < 2 && !inner && isEmailFile(a)) {
      try { inner = await parseEmailFile(a.content, a.filename, depth + 1); continue; } catch { /* keep it as a normal file */ }
    }
    keep.push(a);
  }
  if (!inner) return { ...base, attachments: keep };
  const head = [
    "---------- Forwarded message ----------",
    `From: ${inner.from.name} <${inner.from.address}>`,
    `Subject: ${inner.subject}`,
    inner.date ? `Date: ${inner.date.toISOString?.() ?? inner.date}` : "",
    "",
  ].join("\n");
  return {
    subject: base.subject,
    from: base.from,
    date: base.date,
    text: `${base.text}\n\n${head}\n${inner.text}`.trim(),
    attachments: [...keep, ...inner.attachments],
    embedded: true,
  };
}

/**
 * Build one message from what the rep dropped or pasted.
 * files: [{ originalname, buffer }]  text: pasted text (used when there is no email file)
 */
export async function buildMessage({ files = [], text = "", subject = "" }) {
  const notes = [];
  const emailFiles = files.filter((f) => /\.(eml|msg)$/i.test(f.originalname));
  const others = files.filter((f) => !/\.(eml|msg)$/i.test(f.originalname));
  let msg;
  if (emailFiles.length) {
    if (emailFiles.length > 1) notes.push(`${emailFiles.length} email files dropped. Only "${emailFiles[0].originalname}" was read.`);
    msg = await parseEmailFile(emailFiles[0].buffer, emailFiles[0].originalname);
    if (text.trim()) notes.push("Pasted text was ignored because an email file was dropped.");
  } else {
    msg = { subject, from: { name: "", address: "" }, recipients: [], date: null, text: text.trim(), attachments: [] };
  }
  for (const f of others) {
    msg.attachments.push({ filename: f.originalname, contentType: f.mimetype || guessType(f.originalname), content: f.buffer });
  }
  return { ...msg, notes };
}
