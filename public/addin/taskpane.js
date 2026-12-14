const statusEl = document.getElementById("status");
const out = document.getElementById("out");
const again = document.getElementById("again");
const MAX_PDF_BYTES = 25 * 1024 * 1024;
const esc = (s) => String(s ?? "").replace(/[&<>]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;" }[c]));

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

function render(data) {
  const pdfs = data.attachments?.pdfs || [];
  const pdfLine = pdfs.length
    ? `PDF${pdfs.length === 1 ? "" : "s"} sent with this request: ${pdfs.join(", ")}`
    : "No PDF was sent with this request.";
  const rows = (data.rows || []).map((item) => {
    const notes = item.label === "Sales Notes";
    const value = item.value
      ? (notes ? `<div class="notes">${esc(item.value)}</div>` : esc(item.value))
      : '<span class="blank">blank</span>';
    return `<tr><th>${esc(item.label)}</th><td>${value}<div class="muted ${esc(item.kind)}">${esc(item.kind)} · ${esc(item.source)}</div></td></tr>`;
  }).join("");
  const warnings = (data.warnings || []).map((item) => `<div>${esc(item)}</div>`).join("");
  out.innerHTML = `
    <div class="ok">${esc(data.order_type)}. ${esc(data.order_type_reason)}</div>
    <p class="muted">${esc(pdfLine)}</p>
    ${warnings ? `<div class="warn">${warnings}</div>` : ""}
    <table>${rows}</table>`;
}

async function readOpenEmail() {
  const mine = ++ticket;
  const item = Office.context?.mailbox?.item;
  out.innerHTML = "";
  if (!item || item.itemType !== Office.MailboxEnums.ItemType.Message) {
    statusEl.textContent = "Open an email. This pane reads the message that is selected.";
    return;
  }
  const subject = typeof item.subject === "string" ? item.subject : "this email";
  statusEl.textContent = `Reading "${subject}"...`;
  try {
    const payload = await collect(item);
    if (mine !== ticket) return;
    const res = await fetch("/extract/item", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(payload),
    });
    const data = await res.json().catch(() => ({}));
    if (mine !== ticket) return;
    if (!res.ok) {
      out.innerHTML = `<div class="bad">${esc(data.error || "The reader could not finish this email.")}</div>`;
      statusEl.textContent = subject;
      return;
    }
    statusEl.textContent = subject;
    render(data);
  } catch (err) {
    if (mine !== ticket) return;
    statusEl.textContent = subject;
    out.innerHTML = `<div class="bad">${esc(err.message || "Could not read this email.")}</div>`;
  }
}

Office.onReady((info) => {
  if (!info || info.host !== Office.HostType.Outlook) {
    statusEl.textContent = "Open a message in Outlook and choose Read RFQ on the ribbon.";
    again.disabled = true;
    return;
  }
  again.onclick = () => readOpenEmail();
  Office.context.mailbox.addHandlerAsync(Office.EventType.ItemChanged, () => readOpenEmail());
  readOpenEmail();
});
