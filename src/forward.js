// Plain code. No AI. Reads the forwarded email text.
// 1. splits the rep's own note from the customer's email
// 2. finds the customer's email address
// 3. finds the sales rep (the OMD person who forwarded it)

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

/**
 * Sales rep = the OMD person who forwarded the email.
 * Uses the From address when it has odonnellmetaldeck in it. Else the first OMD address in the text.
 */
export function findSalesRep(msg, fullText) {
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
