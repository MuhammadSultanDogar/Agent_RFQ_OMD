const statusEl = document.getElementById("status");
const out = document.getElementById("out");
const openButton = document.getElementById("open");
const MAX_PDF_BYTES = 25 * 1024 * 1024;
const esc = (s) => String(s ?? "").replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));

let ticket = 0;

function officeAsync(run) {
  return new Promise((resolve, reject) => {
    run((result) => {
      if (result.status === Office.AsyncResultStatus.Succeeded) resolve(result.value);
      else reject(new Error(result.error?.message || "Outlook did not return this part of the email."));
    });
  });
}

async function field(value) {
  if (value && typeof value.getAsync === "function") return officeAsync((done) => value.getAsync(done));
  return value;
}

function people(value) {
  const list = Array.isArray(value) ? value : value ? [value] : [];
  return list.map((person) => ({
    name: person.displayName || person.name || "",
    email: person.emailAddress || person.email || "",
  })).filter((person) => person.email || person.name);
}

function attachmentKind(att) {
  const type = att.attachmentType;
  const cloud = Office.MailboxEnums.AttachmentType.Cloud;
  const item = Office.MailboxEnums.AttachmentType.Item;
  if (type === cloud || type === "cloud") return "cloud";
  if (type === item || type === "item") return "item";
  if (att.isInline && !/\.pdf$/i.test(att.name || "")) return "inline";
  return "file";
}

function skipNote(att, kind, detail) {
  const name = att.name || "An attachment";
  if (kind === "inline") return `${name} is an image inside the message, such as a signature logo, and was ignored.`;
  if (kind === "cloud") return `${name} is a link to a file stored in the cloud. The add-in cannot read the file from that link. Attach the PDF itself, or drop the PDF on the RFQ page.`;
  if (kind === "item") return `${name} is an Outlook item attached to this email, not a PDF, so it was not read.`;
  if (kind === "large") return `${name} is larger than 25 MB, which is too large for the add-in to send.`;
  if (kind === "other") return `${name} is not a PDF, so it was not read.`;
  return `${name} could not be read. ${detail || ""}`.trim();
}

async function readAttachment(item, att) {
  const kind = attachmentKind(att);
  if (kind !== "file") return { note: skipNote(att, kind) };
  const pdfName = /\.pdf$/i.test(att.name || "") || /pdf/i.test(att.contentType || "");
  if (!pdfName) return { note: skipNote(att, "other") };
  if (Number(att.size || 0) > MAX_PDF_BYTES) return { note: skipNote(att, "large") };
  try {
    const value = await officeAsync((done) => item.getAttachmentContentAsync(att.id, done));
    const format = value?.format;
    if (format === Office.MailboxEnums.AttachmentContentFormat.Url || format === "url") {
      return { note: skipNote(att, "cloud") };
    }
    if (format && format !== Office.MailboxEnums.AttachmentContentFormat.Base64 && format !== "base64") {
      return { note: skipNote(att, "item") };
    }
    if (!value?.content) return { note: skipNote(att, "unread", "Outlook returned an empty file.") };
    return { name: att.name, contentType: att.contentType || "application/pdf", base64: value.content };
  } catch (err) {
    return { note: skipNote(att, "unread", err.message) };
  }
}

async function collect(item) {
  const [text, html, from, to, cc] = await Promise.all([
    officeAsync((done) => item.body.getAsync(Office.CoercionType.Text, done)),
    officeAsync((done) => item.body.getAsync(Office.CoercionType.Html, done)).catch(() => ""),
    field(item.from),
    field(item.to),
    field(item.cc),
  ]);
  const attachments = [];
  const notes = [];
  for (const att of item.attachments || []) {
    const read = await readAttachment(item, att);
    if (read.note) notes.push(read.note);
    else if (read.base64) attachments.push(read);
  }
  const subject = typeof item.subject === "string" ? item.subject : await field(item.subject);
  return {
    subject: subject || "",
    from: people(from)[0] || null,
    to: people(to),
    cc: people(cc),
    sent: item.dateTimeCreated instanceof Date ? item.dateTimeCreated.toISOString() : null,
    text: text || "",
    html: html || "",
    attachments,
    notes,
  };
}

function selectedMessage() {
  const item = Office.context?.mailbox?.item;
  if (!item || item.itemType !== Office.MailboxEnums.ItemType.Message) return null;
  return item;
}

function noteBlock(lines) {
  const html = (lines || []).map((line) => `<div>${esc(line)}</div>`).join("");
  return html ? `<div class="warn">${html}</div>` : "";
}

function openExternal(url) {
  try {
    if (typeof Office !== "undefined" && Office.context?.ui?.openBrowserWindow) {
      Office.context.ui.openBrowserWindow(url);
      return true;
    }
  } catch {
    return false;
  }
  return false;
}

function showLink(url, notices) {
  out.innerHTML = `
    ${noteBlock(notices)}
    <div class="ok">The email is ready. If the browser did not open, use the link below.</div>
    <p><a id="tool-link" href="${esc(url)}" target="_blank" rel="noopener">Open in the browser</a></p>`;
  const link = document.getElementById("tool-link");
  link.addEventListener("click", (event) => {
    if (openExternal(url)) event.preventDefault();
  });
}

async function showSelection() {
  const mine = ++ticket;
  out.innerHTML = "";
  const item = selectedMessage();
  if (!item) {
    statusEl.textContent = "Open an email. This pane uses the message that is selected.";
    openButton.disabled = true;
    return;
  }
  openButton.disabled = false;
  const subject = typeof item.subject === "string" ? item.subject : await field(item.subject);
  if (mine !== ticket) return;
  let sender = "";
  try {
    const from = people(await field(item.from))[0];
    sender = from?.name || from?.email || "";
  } catch {
    sender = "";
  }
  if (mine !== ticket) return;
  const title = subject || "(no subject)";
  statusEl.textContent = sender ? `${title} — ${sender}` : title;
}

async function openInTool() {
  const mine = ++ticket;
  const item = selectedMessage();
  out.innerHTML = "";
  if (!item) {
    statusEl.textContent = "Open an email. This pane uses the message that is selected.";
    openButton.disabled = true;
    return;
  }
  const subject = typeof item.subject === "string" ? item.subject : "this email";
  statusEl.textContent = `Sending "${subject}"...`;
  openButton.disabled = true;
  try {
    const payload = await collect(item);
    if (mine !== ticket) return;
    const res = await fetch("/items", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(payload),
    });
    const data = await res.json().catch(() => ({}));
    if (mine !== ticket) return;
    const title = payload.subject || subject;
    const sender = payload.from?.name || payload.from?.email || "";
    statusEl.textContent = sender ? `${title} — ${sender}` : title;
    openButton.disabled = false;
    if (!res.ok || !data.url) {
      out.innerHTML = `${noteBlock(payload.notes)}<div class="bad">${esc(data.error || "The email could not be sent to the tool.")}</div>`;
      return;
    }
    openExternal(data.url);
    showLink(data.url, data.notices || payload.notes);
  } catch (err) {
    if (mine !== ticket) return;
    openButton.disabled = false;
    statusEl.textContent = subject;
    out.innerHTML = `<div class="bad">${esc(err.message || "Could not read this email.")}</div>`;
  }
}

Office.onReady((info) => {
  if (!info || info.host !== Office.HostType.Outlook) {
    statusEl.textContent = "Open a message in Outlook and choose Read RFQ on the ribbon.";
    openButton.disabled = true;
    return;
  }
  openButton.onclick = () => openInTool();
  Office.context.mailbox.addHandlerAsync(Office.EventType.ItemChanged, () => showSelection());
  showSelection();
});
