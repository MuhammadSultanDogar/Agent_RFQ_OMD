// Outlook task pane for the OMD RFQ Agent.
// Reads the open email through Office.js, sends it to THIS site (/addin/extract), shows the answer.
// All addresses are relative ("extract", "config"). The pane runs on the same site as the tool, so there is no
// address to configure here and no cross-site (CORS) request.
(function () {
  "use strict";

  var $ = function (id) { return document.getElementById(id); };
  var esc = function (s) {
    return String(s == null ? "" : s).replace(/[&<>"]/g, function (c) { return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]; });
  };

  var MAX_BODY_CHARS = 2000000;
  var REQUEST_TIMEOUT_MS = 150000;

  var cfg = { maxPdfs: 3, maxPdfMb: 25 }; // replaced by GET config
  var run = 0;            // goes up on every email change and every click. An older run never shows its result.
  var controller = null;  // aborts the request that is in flight
  var busy = false;
  var supported = false;

  // Which email the pane shows now. A timer compares it with the email Outlook has selected.
  // This is a safety net: it works even if Outlook does not send the "email changed" event.
  var BUILD = "2026-12-14b";
  var POLL_MS = 800;
  var shownKey = "";
  var diag = { handler: "not registered yet", events: 0, polled: 0, lastId: "" };
  function renderDiag() {
    var el = $("diag");
    if (!el) return;
    el.textContent = "Pane version " + BUILD + ". Outlook change handler: " + diag.handler + ". Change events from Outlook: " + diag.events +
      ". Changes found by checking: " + diag.polled + ". Email id: " + (diag.lastId || "(none)") + ".";
  }

  // ---------- Outlook helpers ----------
  function currentItem() {
    var it = Office.context.mailbox && Office.context.mailbox.item;
    return it && it.itemType === Office.MailboxEnums.ItemType.Message ? it : null;
  }
  function describe(it) {
    var from = it.from || it.sender || null;
    var date = it.dateTimeCreated instanceof Date && !isNaN(it.dateTimeCreated) ? it.dateTimeCreated : null;
    var id = "";
    try { id = it.itemId || ""; } catch (e) { /* not available in this client */ }
    var subject = typeof it.subject === "string" ? it.subject : "";
    var fromEmail = from && from.emailAddress ? String(from.emailAddress) : "";
    return {
      subject: subject, fromName: from && from.displayName ? String(from.displayName) : "", fromEmail: fromEmail, date: date,
      key: id || [subject, fromEmail, date ? date.getTime() : ""].join("|"),
    };
  }
  function keyNow() { var it = currentItem(); return it ? describe(it).key : ""; }
  var errText = function (r) {
    var e = r && r.error;
    if (!e) return "unknown error";
    if (e.code === "AttachmentTypeNotSupported") return "Outlook cannot give this attachment type to add-ins.";
    if (e.code === "InvalidAttachmentId") return "Outlook no longer has this attachment. Select the email again.";
    return e.message || String(e.code || "unknown error");
  };
  function getBody(item) {
    return new Promise(function (resolve, reject) {
      item.body.getAsync(Office.CoercionType.Text, function (r) {
        r.status === Office.AsyncResultStatus.Succeeded ? resolve(r.value || "") : reject(new Error(errText(r)));
      });
    });
  }
  function b64ToBlob(b64, type) {
    var bin = atob(b64), n = bin.length, bytes = new Uint8Array(n);
    for (var i = 0; i < n; i++) bytes[i] = bin.charCodeAt(i);
    return new Blob([bytes], { type: type });
  }
  function getPdf(item, att) {
    return new Promise(function (resolve, reject) {
      item.getAttachmentContentAsync(att.id, function (r) {
        if (r.status !== Office.AsyncResultStatus.Succeeded) return reject(new Error(errText(r)));
        var v = r.value;
        if (!v || String(v.format).toLowerCase() !== "base64") {
          return reject(new Error("It has no file content (it may be a link to a cloud file)."));
        }
        resolve(b64ToBlob(v.content, "application/pdf"));
      });
    });
  }

  // ---------- screen ----------
  function setState(kind, text) { var s = $("state"); s.className = "state " + kind; s.textContent = text; }
  function updateButton() {
    $("read").disabled = !supported || busy || !currentItem();
  }
  function showCurrent() {
    var it = currentItem();
    shownKey = it ? describe(it).key : "";
    diag.lastId = shownKey ? shownKey.slice(-12) : "";
    renderDiag();
    if (!it) {
      $("subject").textContent = "No email selected";
      $("sender").textContent = "Click an email in your mailbox list.";
      $("stamp").textContent = "";
    } else {
      var d = describe(it);
      $("subject").textContent = d.subject || "(no subject)";
      $("sender").textContent = d.fromName || d.fromEmail ? "From: " + (d.fromName ? d.fromName + " " : "") + (d.fromEmail ? "<" + d.fromEmail + ">" : "") : "From: (unknown)";
      $("stamp").textContent = d.date ? "Date: " + d.date.toLocaleString() : "";
    }
    updateButton();
  }
  function clearOutput() { $("notices").innerHTML = ""; $("result").innerHTML = ""; }
  function notice(kind, html) { $("notices").insertAdjacentHTML("beforeend", '<div class="notice ' + kind + '">' + html + "</div>"); }

  // The selected email changed (or the pane just opened). Clear the old result. Show which email is loaded now.
  function onItemChanged() {
    run++;
    if (controller) { try { controller.abort(); } catch (e) { /* ignore */ } }
    busy = false;
    clearOutput();
    showCurrent();
    if (currentItem()) setState("idle", "Not read yet. Press \"Read this email\".");
    else setState("idle", "No email selected.");
  }

  // ---------- the button ----------
  function attachmentNotices(cls, sent) {
    var names = function (l) { return l.map(function (a) { return esc(a.name); }).join(", "); };
    var mb = function (a) { return (a.size / 1048576).toFixed(1) + " MB"; };
    if (!sent) notice("", "No PDF is attached. The agent reads the email text only. The Job Name then comes from the email, not from a PDF.");
    if (sent > 1) notice("", sent + " PDFs are sent. The tool stops at the first PDF with a title block it can read.");
    if (cls.extraPdfs.length) notice("warn", "The tool reads up to " + cfg.maxPdfs + " PDFs. Not sent: " + names(cls.extraPdfs) + ".");
    if (cls.largePdfs.length) notice("warn", "PDF too large (limit " + cfg.maxPdfMb + " MB), not sent: " + cls.largePdfs.map(function (a) { return esc(a.name) + " (" + mb(a) + ")"; }).join(", ") + ". Use the <a href=\"/\" target=\"_blank\" rel=\"noopener\">main page</a> for large files.");
    if (cls.cloud.length) notice("warn", "This is a link to a cloud file, not a file attached to the email: " + names(cls.cloud) + ". Outlook gives add-ins no content for it, so it cannot be read. Download the file and use the <a href=\"/\" target=\"_blank\" rel=\"noopener\">main page</a>.");
    if (cls.items.length) notice("warn", "An attached Outlook email is not read: " + names(cls.items) + ".");
    if (cls.others.length) notice("", "Other files are listed by name only: " + names(cls.others) + ".");
  }

  async function read() {
    var item = currentItem();
    if (!item) { onItemChanged(); return; }
    var myRun = ++run;
    var key = describe(item).key;
    // True when this run must stop: the user clicked again, or selected another email.
    var stale = function () {
      if (myRun !== run) return true;
      if (keyNow() !== key) { onItemChanged(); return true; } // the event did not fire: refresh by hand
      return false;
    };

    clearOutput();
    busy = true;
    showCurrent();
    var info = describe(item);
    setState("busy", "Reading the email...");
    var timer = null, timedOut = false;
    controller = new AbortController();
    var requestId = (window.crypto && crypto.randomUUID) ? crypto.randomUUID() : String(Date.now()) + Math.random();

    try {
      var body = await getBody(item);
      if (stale()) return;
      if (body.length > MAX_BODY_CHARS) { body = body.slice(0, MAX_BODY_CHARS); notice("warn", "The email text is very long. The first " + MAX_BODY_CHARS.toLocaleString() + " characters are sent."); }

      var cls = OmdAttachments.classifyAttachments(item.attachments, cfg);
      var form = new FormData();
      var sent = 0;
      for (var i = 0; i < cls.pdfs.length; i++) {
        setState("busy", "Getting PDF " + (i + 1) + " of " + cls.pdfs.length + "...");
        try {
          var blob = await getPdf(item, cls.pdfs[i]);
          if (stale()) return;
          if (blob.size > cfg.maxPdfMb * 1048576) { notice("warn", "PDF too large (limit " + cfg.maxPdfMb + " MB), not sent: " + esc(cls.pdfs[i].name) + "."); continue; }
          form.append("files", blob, cls.pdfs[i].name);
          sent++;
        } catch (e) {
          if (stale()) return;
          notice("warn", "Could not get " + esc(cls.pdfs[i].name) + ": " + esc(e.message));
        }
      }
      attachmentNotices(cls, sent);

      if (!body.trim() && !sent) {
        setState("error", "Nothing to read.");
        notice("err", "The email has no text, and no PDF could be read.");
        return;
      }

      form.append("subject", info.subject);
      form.append("fromName", info.fromName);
      form.append("fromEmail", info.fromEmail);
      form.append("date", info.date ? info.date.toISOString() : "");
      form.append("body", body);
      form.append("otherFiles", JSON.stringify(cls.others.map(function (a) { return a.name; })));
      form.append("requestId", requestId);

      setState("busy", "Reading with the OMD rules (this can take up to a minute)...");
      timer = setTimeout(function () { timedOut = true; controller.abort(); }, REQUEST_TIMEOUT_MS);
      var res = await fetch("extract", { method: "POST", body: form, signal: controller.signal });
      var data = null;
      try { data = await res.json(); } catch (e) { /* not JSON */ }
      if (stale()) return; // another email is selected now. Drop this answer.

      if (!res.ok || !data) {
        setState("error", "The tool could not read this email.");
        notice("err", "The tool answered with an error" + (res.status ? " (" + res.status + ")" : "") + ": " + esc(data && data.error ? data.error : "no details") + ". Try again. If it keeps happening, tell IT.");
        return;
      }
      if (data.requestId !== requestId) {
        setState("error", "The answer did not match this request.");
        notice("err", "Press \"Read this email\" again.");
        return;
      }
      render(data, info);
      setState("done", "Done. The result below is for this email.");
    } catch (e) {
      if (stale()) return;
      setState("error", "Failed.");
      if (timedOut) notice("err", "The tool took too long (over " + REQUEST_TIMEOUT_MS / 60000 + " minutes). Try again.");
      else if (e && e.name === "TypeError") notice("err", "Cannot reach the tool. Check your network connection. If it is fine, the tool may be down: tell IT.");
      else notice("err", "Could not read this email: " + esc(e && e.message ? e.message : e));
    } finally {
      clearTimeout(timer);
      if (myRun === run) { busy = false; updateButton(); }
    }
  }

  // ---------- result ----------
  var LABEL = { stated: "customer stated", pdf: "PDF title block", rule: "OMD rule", inferred: "inferred", blank: "blank" };
  var badge = function (s) { return '<span class="b ' + esc(s) + '">' + esc(LABEL[s] || s) + "</span>"; };
  function rows(list) {
    return list.map(function (r) {
      return '<div class="row"><div class="k">' + esc(r.field) + '</div><div class="v" title="Click to copy" data-v="' + esc(r.value) + '">' +
        (r.value ? esc(r.value) : '<span class="muted">(blank)</span>') + badge(r.source) + "</div>" + (r.note ? '<div class="n">' + esc(r.note) + "</div>" : "") + "</div>";
    }).join("");
  }
  function render(d, info) {
    var ev = (d.order_basis && d.order_basis.evidence) || {};
    var yn = function (v) { return v ? "yes" : "no"; };
    var jobRow = (d.job || []).filter(function (r) { return r.field === "Job Name"; })[0];
    var pdf = (d.pdf && d.pdf.tried && d.pdf.tried.length) ? d.pdf.tried.map(function (t) {
      if (t.error) return '<div class="row"><div class="k">' + esc(t.file) + '</div><div class="v">Error: ' + esc(t.error) + "</div></div>";
      var unused = t.jobName && jobRow && jobRow.source !== "pdf" ? '<div class="n">Not used. For ' + esc(d.order_type) + ", the Job Name follows the subject, address or material rule.</div>" : "";
      return '<div class="row"><div class="k">' + esc(t.file) + '</div><div class="v">' + (t.titleBlockFound ? "Title block found" : "No title block found") +
        "<br>Job name: <b>" + (t.jobName ? esc(t.jobName.value) : "(none)") + "</b></div>" + unused + "</div>";
    }).join("") : '<div class="row"><div class="v muted">No PDF was read.</div></div>';
    var w = d.warnings || [];

    $("result").innerHTML =
      '<div class="resultfor">Result for: <b>' + esc(info.subject || "(no subject)") + "</b><br>" + esc(info.fromName || info.fromEmail || "") + "</div>" +
      '<div class="banner"><div class="big">' + esc(d.order_type) + '</div><div class="muted">' + esc(d.order_reason) + "</div>" +
      '<div class="small muted">Sheets or pieces: ' + yn(d.order_basis.sheets_or_pieces) + (ev.sheets_or_pieces ? ' "' + esc(ev.sheets_or_pieces) + '"' : "") +
      "<br>Square feet or squares: " + yn(d.order_basis.square_feet_or_squares) + (ev.square_feet_or_squares ? ' "' + esc(ev.square_feet_or_squares) + '"' : "") +
      "<br>Joist: " + yn(d.order_basis.joist) + "<br>Plans (PDF title block found): " + yn(d.order_basis.plans_attached) + "</div></div>" +
      "<p>Sales rep: <b>" + esc((d.sales_rep && d.sales_rep.name) || "not found") + "</b><br>Customer: <b>" + esc((d.customer && d.customer.name) || "?") + "</b> " +
      '<span class="muted">' + esc((d.customer && d.customer.email) || "no email found") + "</span></p>" +
      "<h3>Job record (Ragic Jobs sheet)</h3>" + rows(d.job || []) +
      "<h3>Company and contact</h3>" + rows(d.contact || []) +
      "<h3>PDF title block (Job Name only)</h3>" + pdf +
      '<p class="muted small">Nothing was sent to Ragic. Click a value to copy it.</p>' +
      '<div class="warnings ' + (w.length ? "" : "none") + '"><b>Warnings</b>' +
      (w.length ? "<ul>" + w.map(function (x) { return "<li>" + esc(x) + "</li>"; }).join("") + "</ul>" : "<br>No warnings.") + "</div>";

    Array.prototype.forEach.call($("result").querySelectorAll(".v[data-v]"), function (el) {
      el.onclick = function () { if (navigator.clipboard) navigator.clipboard.writeText(el.dataset.v); };
    });
  }

  // ---------- start ----------
  function blocked(msg) {
    clearOutput();
    $("subject").textContent = msg;
    $("sender").textContent = "";
    $("stamp").textContent = "";
    setState("error", "");
    $("read").disabled = true;
  }

  function init(info) {
    if (!info || info.host !== Office.HostType.Outlook) {
      blocked("Open this panel from Outlook (ribbon button \"RFQ Agent\"). It does not work in a normal browser tab.");
      return;
    }
    if (!Office.context.requirements.isSetSupported("Mailbox", "1.8")) {
      blocked("This Outlook is too old for the add-in. It needs Mailbox 1.8 (Microsoft 365 Outlook, new Outlook, or Outlook on the web).");
      return;
    }
    supported = true;
    $("read").onclick = read;

    // Limits come from the server so they are not written twice.
    fetch("config", { cache: "no-store" }).then(function (r) { return r.ok ? r.json() : null; }).then(function (c) {
      if (c && c.maxPdfs > 0 && c.maxPdfMb > 0) cfg = c;
    }).catch(function () { /* the defaults stay */ });

    // Keep the pane in step with the selected email (needs the pane to be pinned to stay open).
    try {
      Office.context.mailbox.addHandlerAsync(Office.EventType.ItemChanged, function () { diag.events++; onItemChanged(); }, function (r) {
        diag.handler = r.status === Office.AsyncResultStatus.Succeeded ? "registered" : "FAILED (" + ((r.error && (r.error.code || r.error.message)) || "unknown") + ")";
        renderDiag();
      });
    } catch (e) {
      diag.handler = "FAILED (" + (e && e.message ? e.message : e) + ")";
    }
    onItemChanged();

    // Safety net: if Outlook did not send the event, find the change by checking the selected email.
    setInterval(function () {
      if (keyNow() !== shownKey) { diag.polled++; onItemChanged(); }
    }, POLL_MS);
  }

  window.OmdPane = { init: init, onItemChanged: onItemChanged };
  if (typeof Office === "undefined") {
    blocked("Office.js did not load. Check the network connection and reopen the panel.");
  } else {
    Office.onReady(init);
  }
})();
