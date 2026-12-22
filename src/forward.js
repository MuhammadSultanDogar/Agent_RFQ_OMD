// Plain code. No AI. Reads the forwarded email text.
// 1. splits the rep's own note from the customer's email
// 2. finds the customer's email address
// 3. finds the sales rep (the OMD person who forwarded it)

import { salesRepFromRecipient } from "./salesReps.js";

export const EMAIL_RE = /[A-Z0-9._%+'-]+@[A-Z0-9-]+(?:\.[A-Z0-9-]+)*\.[A-Z]{2,}/gi;

// Matches odonnellmetaldeck and odonnelmetaldeck (one or two "l").
const OMD_DOMAIN = /odonnel+metaldeck/i;
export const isOmdAddress = (addr) => OMD_DOMAIN.test(String(addr || "").split("@")[1] || "");
const isSharedMailbox = (addr) => /^(ai-sales|rfq|sales|noreply|no-reply)@/i.test(addr || "");
const isNoReply = (addr) => /(^|[._-])(no-?reply|donotreply|mailer-daemon|postmaster)@/i.test(addr || "");

export const stripReplyPrefix = (s) => String(s || "").replace(/^\s*((fw|fwd|re|tr|wg)\s*:\s*)+/i, "").trim();

const HDR = /^\s*(?:>\s*)*(from|sent|date|to|cc|bcc|subject|reply-to|de|envoy[ée]|von|gesendet|an|betreff|objet)\s*:\s*(.*)$/i;
const KEY = { de: "from", von: "from", sent: "date", "envoyé": "date", envoye: "date", gesendet: "date", betreff: "subject", objet: "subject", an: "to" };
const MARKER = /^\s*(-{2,}\s*(forwarded message|original message)\s*-{2,}|_{5,}|begin forwarded message:?)\s*$/i;

/** "Weiss, Matt" -> "Matt Weiss". Leaves other names alone. */
export function tidyName(name) {
  const n = String(name || "").replace(/^["'\s]+|["'\s]+$/g, "").replace(/\s+/g, " ");
  const m = n.match(/^([^,@]+),\s*([^,@]+)$/);
  return m ? `${m[2]} ${m[1]}`.trim() : n;
}

/** "David Garvey <d@x.com>" or "David Garvey [mailto:d@x.com]" -> { name, email } */
export function parseAddress(str) {
  const s = String(str || "");
  const email = (s.match(EMAIL_RE) || [])[0] || "";
  const name = s
    .replace(EMAIL_RE, "")
    .replace(/mailto:/gi, "")
    .replace(/[<>\[\]()]/g, "")
    .replace(/^[\s"'“”,;]+|[\s"'“”,;]+$/g, "");
  return { name: tidyName(name), email: email.toLowerCase() };
}

export function nameFromEmail(addr) {
  const local = String(addr || "").split("@")[0];
  return local
    .split(/[._-]+/)
    .filter((p) => /[a-z]/i.test(p))
    .map((p) => p[0].toUpperCase() + p.slice(1).toLowerCase())
    .join(" ");
}

/**
 * Split an email body into the rep's note and the forwarded customer email.
 * Finds the first "From:" line that sits in a header block (Sent/Date/To/Subject follow it).
 */
export function splitForwarded(text) {
  const raw = String(text || "").replace(/\r\n?/g, "\n");
  const lines = raw.split("\n");
  let start = -1;
  for (let i = 0; i < lines.length; i++) {
    if (!/^\s*(?:>\s*)*(from|de|von)\s*:\s*\S/i.test(lines[i])) continue;
    const near = lines.slice(i + 1, i + 8).some((l) => /^\s*(?:>\s*)*(subject|sent|date|to|objet|envoy|betreff|gesendet)\s*:/i.test(l));
    if (near) { start = i; break; }
  }
  if (start < 0) return { forwarded: false, repNote: "", headers: {}, customerText: raw.trim() };

  const headers = {};
  let last = null;
  let j = start;
  for (; j < lines.length; j++) {
    const l = lines[j];
    if (!l.trim()) { if (Object.keys(headers).length >= 2) break; continue; }
    const m = l.match(HDR);
    if (m) {
      const k = m[1].toLowerCase();
      last = KEY[k] || k;
      headers[last] = ((headers[last] ? headers[last] + " " : "") + m[2].trim()).trim();
      continue;
    }
    if (last && /^(to|cc|bcc)$/.test(last)) { headers[last] += " " + l.trim(); continue; } // wrapped recipient list
    break;
  }

  let before = lines.slice(0, start);
  while (before.length && (!before[before.length - 1].trim() || MARKER.test(before[before.length - 1]))) before.pop();
  let after = lines.slice(j);
  const body = after.filter((l) => l.trim());
  if (body.length && body.every((l) => /^\s*>/.test(l))) after = after.map((l) => l.replace(/^\s*(>\s?)+/, ""));
  return { forwarded: true, repNote: before.join("\n").trim(), headers, customerText: after.join("\n").trim() };
}

/** Customer email address: forward header first, then the first outside address in the text. */
export function findCustomerEmail(fwd) {
  const usable = (e) => e && !isOmdAddress(e) && !isNoReply(e);
  const fromHdr = parseAddress(fwd.headers.from || "");
  if (usable(fromHdr.email)) return { email: fromHdr.email, name: fromHdr.name, source: "forward header (From)" };
  const inText = (fwd.customerText.match(EMAIL_RE) || []).map((e) => e.toLowerCase()).find(usable);
  if (inText) return { email: inText, name: fromHdr.name || "", source: "email text (signature or body)" };
  return { email: "", name: fromHdr.name || "", source: "" };
}

const THREAD_START = /^(on\b.+\bwrote:\s*|-{2,}\s*(original|forwarded) message\s*-{2,}|_{5,}|begin forwarded message:?)$/i;
const ASK_WORD = /\b(quote|price|pricing|please|rfq|deck|joist|square|sq\.?\s*ft|gauge|sheet|lead\s*time)\b/i;

function headerBlockAt(lines, i) {
  if (!/^\s*from:\s+\S/i.test(lines[i])) return false;
  return lines.slice(i + 1, i + 8).some((l) => /^\s*(sent|date|to|cc|subject)\s*:/i.test(l));
}

/** Put inline forward headers on their own lines so a one-block thread can be split. */
function breakHeaders(text) {
  return String(text || "")
    .replace(/\r\n?/g, "\n")
    .replace(/[ \t]*((?:-{2,}\s*)?(?:forwarded message|original message)\s*-{2,}|_{5,}|begin forwarded message:?)[ \t]*/gi, "\n$1\n")
    .replace(/[ \t]*(?=(?:from|sent|date|to|cc|bcc|subject)\s*:)/gi, "\n")
    .replace(/[ \t]*(?=sent from my )/gi, "\n")
    .split("\n")
    .map((line) => line
      .replace(/^(subject\s*:\s*.+?)\s{2,}(?=\S)/i, "$1\n")
      .replace(/^(subject\s*:\s*.+?)\s+(?=(hi|hello|dear|good morning|good afternoon|hope)\b)/i, "$1\n"))
    .join("\n");
}

function closingOf(line) {
  const m = String(line || "").trim().match(/^(thanks|thank you|best regards|kind regards|regards|sincerely|cheers|respectfully)\b[,!.]*/i);
  if (!m) return "";
  const rest = line.trim().slice(m[0].length).trim();
  if (!rest) return line.trim();
  if (rest.length <= 40 && !ASK_WORD.test(rest)) return m[1][0].toUpperCase() + m[1].slice(1).toLowerCase();
  return "";
}

function looksLikeSignature(lines) {
  const text = lines.join("\n");
  if (ASK_WORD.test(text)) return false;
  const contact = lines.some((l) => /@|\d{3}[-.\s]?\d{3}[-.\s]?\d{4}|^(cell|office|phone|mobile|tel|fax|direct)\b/i.test(l));
  return contact && lines.every((l) => l.length <= 70);
}

function stripSignature(lines) {
  let end = lines.length;
  for (let i = 0; i < lines.length; i++) {
    const t = lines[i].trim();
    if (/^--\s*$/.test(t) || /^sent from my /i.test(t)) { end = i; break; }
  }
  let body = lines.slice(0, end);
  while (body.length && !body[body.length - 1].trim()) body.pop();
  for (let i = 0; i < body.length; i++) {
    const close = closingOf(body[i]);
    if (!close) continue;
    return [...body.slice(0, i), close].join("\n").trim();
  }
  let blank = -1;
  for (let i = body.length - 1; i >= 0; i--) {
    if (!body[i].trim()) { blank = i; break; }
  }
  if (blank > 0) {
    const tail = body.slice(blank + 1).map((l) => l.trim()).filter(Boolean);
    const head = body.slice(0, blank).join("\n").trim();
    if (head && tail.length && tail.length <= 8 && looksLikeSignature(tail)) body = body.slice(0, blank);
  }
  let text = body.join("\n").trim();
  text = text.replace(/\s*sent from my [\s\S]*$/i, "").trim();
  const inline = text.match(/^(.*\b(?:thanks|thank you))\b([\s\S]*)$/i);
  if (inline && /\b(cell|phone|mobile|llc|inc|corp)\b|\d{3}[-.\s]?\d{3}[-.\s]?\d{4}/i.test(inline[2])) {
    text = inline[1].trim();
  }
  return text;
}

function isForwardNote(text) {
  const t = String(text || "").trim();
  if (!t || t.length > 180) return false;
  if (/\d/.test(t) && ASK_WORD.test(t)) return false;
  return t.split("\n").filter((l) => l.trim()).length <= 4;
}

/**
 * The latest customer ask.
 * Forward headers, older thread, and the signature are left out. A closing such as "Thanks" stays.
 */
export function latestAsk(text) {
  const lines = breakHeaders(text).split("\n");
  const bodies = [];
  let buf = [];
  const flush = () => {
    const body = stripSignature(buf);
    if (body) bodies.push(body);
    buf = [];
  };
  for (let i = 0; i < lines.length; i++) {
    const t = lines[i].trim();
    if (THREAD_START.test(t)) { flush(); continue; }
    if (headerBlockAt(lines, i)) {
      flush();
      i++;
      while (i < lines.length && (HDR.test(lines[i]) || !lines[i].trim())) i++;
      i--;
      continue;
    }
    if (/^\s*>/.test(lines[i])) { flush(); break; }
    buf.push(lines[i]);
  }
  flush();
  if (!bodies.length) return "";
  if (isForwardNote(bodies[0]) && bodies[1]) return bodies[1];
  return bodies[0];
}

/**
 * Sales rep.
 * The add-in sends the recipient addresses. The first one on the sales-rep roster wins.
 * Else the OMD person who forwarded the email: the From address, or the first OMD address in the text.
 */
export function findSalesRep(msg, fullText) {
  for (const addr of msg.recipients || []) {
    const hit = salesRepFromRecipient(addr);
    if (hit) return hit;
  }
  const ok = (a) => isOmdAddress(a) && !isSharedMailbox(a);
  const fromAddress = msg.from?.address || "";
  if (ok(fromAddress)) {
    const name = tidyName(msg.from?.name) || nameFromEmail(fromAddress);
    return { name, email: fromAddress.toLowerCase(), how: "From address of the forwarded email" };
  }
  for (const line of String(fullText || "").split("\n")) {
    const hit = (line.match(EMAIL_RE) || []).find(ok);
    if (hit) {
      const p = parseAddress(line.replace(/^\s*(from|to|cc|sent by|de|von|an)\s*:/i, ""));
      const name = p.email === hit.toLowerCase() && p.name && !/\s{2,}/.test(p.name) && p.name.length < 60 ? p.name : nameFromEmail(hit);
      return { name: name || nameFromEmail(hit), email: hit.toLowerCase(), how: "OMD address found in the email text" };
    }
  }
  return null;
}
