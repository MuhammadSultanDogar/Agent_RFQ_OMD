// The result screen shared by the web page and the Outlook task pane.
// It only draws the JSON the reader already returned. It does not extract anything.
(function () {
  const $ = (id) => document.getElementById(id);
  const esc = (s) => String(s ?? "").replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
  const icon = (d) => `<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" aria-hidden="true"><path d="${d}"></path></svg>`;
  const PEN = icon("M12 20h9M16.5 3.5a2.1 2.1 0 0 1 3 3L7 19l-4 1 1-4z");
  const CHECK = icon("M20 6 9 17l-5-5");
  const CROSS = icon("M18 6 6 18M6 6l12 12");
  const PLUS = icon("M12 5v14M5 12h14");
  const SEND = icon("M22 2 11 13M22 2l-7 20-4-9-9-4z");

  const REQUIRED = new Set(["Job Name", "Order Type", "Pick-Up / Delivery", "Sales Rep", "Sales Office"]);
  const SELECTS = {
    "Order Type": ["Yard Order", "Special Order", "Contract Order"],
    "Pick-Up / Delivery": ["Jobsite Delivery", "Customer Pick-Up", "Pick-Up"],
    Scope: ["Deck", "Joist", "Deck & Joist"],
    "Sales Office": ["OMD Atlanta", "OMD Birmingham", "OMD Boise", "OMD Boston", "OMD Charlotte", "OMD Cincinnati", "OMD Cleveland", "OMD Connecticut", "OMD Dallas", "OMD Denver", "OMD Detroit", "OMD Elkridge", "OMD Houston", "OMD Indianapolis", "OMD Jacksonville", "OMD Kansas City", "OMD Knoxville", "OMD Lakeland", "OMD Las Vegas", "OMD Louisville", "OMD Milwaukee", "OMD Minneapolis", "OMD Nashville", "OMD PA", "OMD Phoenix", "OMD Raleigh", "OMD Salt Lake City", "OMD San Antonio", "OMD Spokane"],
    "Job Is": ["Bidding", "Awarded", "Lost", "Cancelled"],
    "Sales Stage": ["Requested", "Quoted", "Negotiating", "Closed"],
    "Sales Substage": ["Active", "Pending", "On Hold"],
  };
  const LABEL = {
    "Job Address: Street": "Street",
    "Job Address: City": "City",
    "Job State": "State",
    "Job Address: Zip": "Zip",
    "(D) Level / (J) Level": "Deck & Joist Level",
  };
  const JOB_TOP = ["Job Name", "Order Type", "Pick-Up / Delivery", "Job Address: Street"];
  const CSZ = ["Job Address: City", "Job State", "Job Address: Zip"];
  const JOB_MID = ["Sales Rep"];
  const CONTRACT = ["Scope", "Bid Date", "Estimate Due", "Building Type", "Construction Type", "(D) Level / (J) Level", "Bid Documents"];
  const DEFAULTS = ["Job Is", "Sales Stage", "Sales Substage"];
  const HIDDEN = new Set(["Material (for the sales team)"]);
  const CONTACT_FIELDS = ["Company Name", "Company Phone", "Company Domain", "Contact First Name", "Contact Last Name", "Contact Email", "Contact Phone"];
  const LOOKUP_FIELDS = new Set(["Contact Email", "Contact Phone", "Company Phone"]);

  let result = null;
  let jobRows = [];
  let contactRows = [];
  let edited = new Set();
  let originals = {};
  let jobCreated = false;
  let companyState = "not_found";
  let contactState = "not_found";
  let editing = null;
  let draft = "";
  let contractOpen = false;
  let ragicNote = "";
  let jobUrl = "";
  let companyMatch = null;
  let lookupGen = 0;

  function safeJobUrl(raw) {
    const url = String(raw || "").trim();
    return /^https:\/\/[^\s]+$/i.test(url) ? url : "";
  }

  const byName = (name) => jobRows.find((r) => r.field === name) || contactRows.find((r) => r.field === name);
  const val = (name) => byName(name)?.value || "";
  const star = (name) => REQUIRED.has(name) ? `<span class="req" aria-hidden="true">*</span>` : "";
  const blank = () => `<span class="b blank solo">blank</span>`;

  function optionsFor(name, current) {
    const list = SELECTS[name] ? [...SELECTS[name]] : null;
    if (list && current && !list.includes(current)) list.unshift(current);
    return list;
  }

  function cellView(r, compact) {
    if (editing === r.field) {
      const opts = optionsFor(r.field, r.value);
      const multiline = !compact && !opts && (r.field === "Sales Notes" || r.value.includes("\n") || r.value.length > 90);
      const input = opts
        ? `<select class="inline-input" data-edit>${[`<option value="">blank</option>`].concat(opts.map((o) => `<option value="${esc(o)}"${o === draft ? " selected" : ""}>${esc(o)}</option>`)).join("")}</select>`
        : multiline
          ? `<textarea class="inline-input" rows="5" data-edit>${esc(draft)}</textarea>`
          : `<input class="inline-input" data-edit value="${esc(draft)}">`;
      return `<div class="inline-editor${compact ? " compact" : ""}">${input}<div class="edit-actions"><button type="button" class="save-btn" data-save="${esc(r.field)}">${CHECK}${compact ? "" : " Save"}</button><button type="button" class="sec cancel-btn" data-cancel>${CROSS}${compact ? "" : " Cancel"}</button></div></div>`;
    }
    const shown = r.value ? esc(r.value) : blank();
    const pill = edited.has(r.field) ? `<span class="b edited">edited</span>` : "";
    return `<div class="cell-row"><div class="cell-content" data-copy="${esc(r.value)}">${shown}${pill}</div><button type="button" class="pen-btn" data-edit-field="${esc(r.field)}" title="Edit ${esc(LABEL[r.field] || r.field)}">${PEN}</button></div>`;
  }

  function rowHtml(r) {
    const label = LABEL[r.field] || r.field;
    return `<tr class="${edited.has(r.field) ? "edited-row" : ""}"><th>${esc(label)}${star(r.field)}</th><td class="v edit-cell">${cellView(r, false)}</td></tr>`;
  }

  function pdfTitle() {
    const hit = (result?.pdf?.tried || []).find((t) => t.jobName?.value);
    return hit ? { file: hit.file, value: hit.jobName.value } : null;
  }

  function jobTable() {
    const pdf = pdfTitle();
    const name = byName("Job Name");
    const top = JOB_TOP.filter((f) => f !== "Job Name").map(byName).filter(Boolean);
    const city = byName("Job Address: City");
    const state = byName("Job State");
    const zip = byName("Job Address: Zip");
    const placed = new Set([...JOB_TOP, ...CSZ, ...JOB_MID, "Sales Office", ...CONTRACT, ...DEFAULTS, "Sales Notes", ...HIDDEN]);
    const middle = [...JOB_MID.map(byName).filter(Boolean), ...jobRows.filter((r) => !placed.has(r.field))];
    const csz = (city || state || zip) ? `<tr class="${[city, state, zip].some((r) => r && edited.has(r.field)) ? "edited-row" : ""}"><th>City</th><td class="csz-td"><div class="csz-inline">
      ${city ? `<div class="csz-seg csz-city">${cellView(city, true)}</div>` : ""}
      ${state ? `<div class="csz-seg csz-state"><span class="csz-sublabel">State</span><div class="csz-subval">${cellView(state, true)}</div></div>` : ""}
      ${zip ? `<div class="csz-seg csz-zip"><span class="csz-sublabel">Zip</span><div class="csz-subval">${cellView(zip, true)}</div></div>` : ""}
    </div></td></tr>` : "";
    return `<table><tbody>
      ${name ? rowHtml(name) : ""}
      ${pdf ? `<tr class="readonly-row"><th>PDF Title</th><td class="v">${esc(pdf.value)} <span class="b rule">read-only</span></td></tr>` : ""}
      ${top.map(rowHtml).join("")}
      ${csz}
      ${middle.map(rowHtml).join("")}
    </tbody></table>`;
  }

  function statusPill(state) {
    if (state === "loading") return `<span class="rstatus loading"><span class="spin" aria-hidden="true"></span>Looking up in Ragic</span>`;
    const found = state === "found" || state === "created";
    const text = state === "created" ? "Created in Ragic" : found ? "Found in Ragic" : "Not found in Ragic";
    return `<span class="rstatus ${found ? "found" : "missing"}">${found ? CHECK : CROSS}${text}</span>`;
  }
  function partyHead(title, state, label) {
    const found = state === "found" || state === "created";
    const loading = state === "loading";
    return `<div class="ragic-head"><div class="ragic-title"><h2>${title}</h2>${statusPill(state)}</div>${found || loading ? "" : `<button type="button" class="create-btn btn-ok" data-create-party="${esc(label)}">${PLUS} ${esc(label)}</button>`}</div>`;
  }
  function ensureContactRows() {
    for (const field of CONTACT_FIELDS) {
      if (!contactRows.find((r) => r.field === field)) contactRows.push({ field, value: "", source: "blank", note: "" });
    }
  }

  function partyCell(field, { matched = false, href = "", display = "" } = {}) {
    const row = byName(field) || { field, value: "" };
    if (editing === field) return cellView(row, field === "Contact First Name" || field === "Contact Last Name");
    const value = display || row.value || "";
    const shown = href && value
      ? `<a class="ragic-link" href="${esc(href)}" target="_blank" rel="noopener noreferrer">${esc(value)}</a>`
      : (value ? esc(value) : blank());
    const pill = edited.has(field) ? `<span class="b edited">edited</span>` : "";
    const match = matched ? `<span class="b matched-tag">matched</span>` : "";
    return `<div class="cell-row"><div class="cell-content" data-copy="${esc(value)}">${shown}${pill}${match}</div><button type="button" class="pen-btn" data-edit-field="${esc(field)}" title="Edit ${esc(field)}">${PEN}</button></div>`;
  }

  function partyLabel(label, matched) {
    return `<span class="party-label">${matched ? CHECK : ""}<span>${esc(label)}</span></span>`;
  }
  function partyRow(label, field, matched) {
    return `<tr class="${matched ? "matched" : ""}${edited.has(field) ? " edited-row" : ""}"><th>${partyLabel(label, matched)}</th><td class="v edit-cell">${partyCell(field, { matched })}</td></tr>`;
  }

  function contactTable() {
    const pdf = pdfTitle();
    const companyFound = companyState === "found";
    const companyName = edited.has("Company Name") ? val("Company Name") : (companyMatch?.company?.name || val("Company Name"));
    const companyHref = companyMatch?.company?.url || "";
    const nameMatched = companyFound && !edited.has("Company Name");
    return `${partyHead("Company", companyState, "Create company in Ragic")}
    <table class="party-table"><tbody>
      <tr class="${nameMatched ? "matched" : ""}${edited.has("Company Name") ? " edited-row" : ""}"><th>${partyLabel("Company Name", nameMatched)}</th><td class="v edit-cell">${partyCell("Company Name", { matched: nameMatched, href: companyHref, display: companyName })}</td></tr>
      ${pdf ? `<tr class="readonly-row" aria-hidden="true"><th></th><td></td></tr>` : ""}
      ${partyRow("Company Phone", "Company Phone", companyFound && companyMatch?.matchedBy === "company phone")}
      ${partyRow("Company Domain", "Company Domain", false)}
      ${byName("Sales Office") ? rowHtml(byName("Sales Office")) : ""}
    </tbody></table>
    ${partyHead("Contact", contactState, "Create contact in Ragic")}
    <table class="party-table"><tbody>
      <tr class="${edited.has("Contact First Name") || edited.has("Contact Last Name") ? "edited-row" : ""}"><th>First Name</th><td class="split-td"><div class="split-inline"><div class="split-val">${partyCell("Contact First Name")}</div><div class="split-right"><span class="split-label">Last Name</span><div class="split-val">${partyCell("Contact Last Name")}</div></div></div></td></tr>
      ${partyRow("Contact Email", "Contact Email", contactState === "found" && companyMatch?.matchedBy === "email")}
      ${partyRow("Contact Phone", "Contact Phone", contactState === "found" && companyMatch?.matchedBy === "contact phone")}
    </tbody></table>`;
  }

  function sideTable(title, names, openControl) {
    const list = names.map(byName).filter(Boolean);
    if (!list.length) return "";
    const body = `<table><tbody>${list.map(rowHtml).join("")}</tbody></table>`;
    if (openControl) {
      return `<div class="contract-wrap"><button type="button" class="collapse-head" data-contract>${contractOpen ? "v" : ">"} Contract-Only Fields</button>${contractOpen ? body : ""}</div>`;
    }
    return `<div class="${title === "Sales Notes" ? "notes-wrap" : "defaults-wrap"}"><h3 class="defaults-head">${esc(title)}</h3>${body}</div>`;
  }

  function paint() {
    const action = $("jobAction");
    const out = $("out");
    if (!action || !out) return;
    const looking = companyState === "loading" || contactState === "loading";
    const ready = (companyState === "found" || companyState === "created") && (contactState === "found" || contactState === "created");
    action.innerHTML = !result ? "" : jobCreated
      ? `<span class="rstatus found">${CHECK} Job created in Ragic${edited.size ? ` (${edited.size} edited)` : ""}</span>${jobUrl ? ` <a class="ragic-link job-link" href="${esc(jobUrl)}" target="_blank" rel="noopener noreferrer">${esc(jobUrl)}</a>` : ""}`
      : `${looking ? `<span class="rstatus loading"><span class="spin" aria-hidden="true"></span>Looking up company in Ragic</span>` : ""}<button type="button" id="createJob" class="create-btn ${ready ? "btn-ok" : "btn-missing"}">${SEND} Create job in Ragic</button>`;
    if (!result) {
      out.innerHTML = ragicNote ? `<div class="err">${esc(ragicNote)}</div>` : "";
      wire();
      if (typeof window.RfqPaneRefresh === "function") window.RfqPaneRefresh();
      return;
    }
    const u = [result.usage?.facts, ...(result.usage?.pdfs || [])].filter(Boolean);
    const w = result.warnings || [];
    out.innerHTML = `
      <div class="cols"><section><div class="ragic-head"><div class="ragic-title"><h2>Job record (Ragic Jobs sheet)</h2>${edited.size ? `<span class="b edited">${edited.size} ${edited.size === 1 ? "edit" : "edits"}</span>` : ""}</div></div>${jobTable()}</section><section>${contactTable()}</section></div>
      ${sideTable("Default Data", DEFAULTS)}
      ${sideTable("Contract-Only Fields", CONTRACT, true)}
      ${sideTable("Sales Notes", ["Sales Notes"])}
      <p class="muted meta-line">${result.ms} ms · AI calls: ${u.length} · input tokens: ${u.reduce((a, x) => a + (x.input_tokens || 0), 0)} · output tokens: ${u.reduce((a, x) => a + (x.output_tokens || 0), 0)}</p>
      ${w.length ? `<div class="warn"><b>Warnings</b><ul>${w.map((x) => `<li>${esc(x)}</li>`).join("")}</ul></div>` : ""}
      ${ragicNote ? `<div class="warn">${esc(ragicNote)}</div>` : ""}
      <details><summary class="muted">Raw JSON</summary><pre>${esc(JSON.stringify(result, null, 2))}</pre></details>`;
    wire();
    if (typeof window.RfqPaneRefresh === "function") window.RfqPaneRefresh();
  }

  function wire() {
    const out = $("out");
    const create = $("createJob");
    if (create) create.onclick = createJob;
    out.querySelectorAll("[data-copy]").forEach((el) => el.onclick = (e) => {
      if (e.target.closest("button, a, input, textarea, select")) return;
      const text = el.getAttribute("data-copy") || "";
      if (text && navigator.clipboard) navigator.clipboard.writeText(text);
    });
    out.querySelectorAll("[data-edit-field]").forEach((b) => b.onclick = (e) => {
      e.stopPropagation();
      editing = b.getAttribute("data-edit-field");
      draft = editing === "Company Name" && !edited.has("Company Name") && companyMatch?.company?.name
        ? companyMatch.company.name
        : val(editing);
      paint();
      const input = $("out").querySelector("[data-edit]");
      if (input) input.focus();
    });
    const input = out.querySelector("[data-edit]");
    if (input) {
      input.oninput = () => { draft = input.value; };
      input.onkeydown = (e) => {
        if (e.key === "Escape") { editing = null; paint(); }
        if (e.key === "Enter" && (input.tagName !== "TEXTAREA" || e.metaKey || e.ctrlKey)) {
          e.preventDefault();
          saveEdit(editing);
        }
      };
    }
    out.querySelectorAll("[data-save]").forEach((b) => b.onclick = () => saveEdit(b.getAttribute("data-save")));
    out.querySelectorAll("[data-cancel]").forEach((b) => b.onclick = () => { editing = null; paint(); });
    const contract = out.querySelector("[data-contract]");
    if (contract) contract.onclick = () => { contractOpen = !contractOpen; paint(); };
    out.querySelectorAll("[data-create-party]").forEach((b) => b.onclick = () => {
      ragicNote = `${b.getAttribute("data-create-party")} is not connected. Sheet 12 only stores a link to a company and a contact that already exist. I need the company sheet and the contact sheet before this button can write anything.`;
      paint();
    });
  }

  function saveEdit(field) {
    const row = byName(field);
    if (!row) return;
    const input = $("out").querySelector("[data-edit]");
    const next = input ? input.value : draft;
    row.value = next;
    if ((originals[field] || "") === next) edited.delete(field);
    else edited.add(field);
    editing = null;
    jobCreated = false;
    jobUrl = "";
    if (field === "Order Type") contractOpen = /contract/i.test(next);
    if (LOOKUP_FIELDS.has(field)) {
      companyMatch = null;
      companyState = "loading";
      contactState = "loading";
      ragicNote = "";
      paint();
      lookupCompany();
      return;
    }
    paint();
  }

  function fieldsForRagic() {
    const out = {};
    for (const r of jobRows) out[r.field] = r.value || "";
    if (!jobRows.find((r) => r.field === "Order Type")) out["Order Type"] = result?.order_type || "";
    if (companyMatch?.company?.id) out["Company-ID"] = companyMatch.company.id;
    if (companyMatch?.contact?.id) out["Contact-ID"] = companyMatch.contact.id;
    return out;
  }

  async function createJob() {
    ragicNote = "";
    const button = $("createJob");
    if (button) { button.disabled = true; button.textContent = "Creating..."; }
    try {
      const res = await fetch("/ragic/job", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ fields: fieldsForRagic() }),
      });
      const data = await res.json().catch(() => ({}));
      if (!res.ok) throw new Error(data.error || "Ragic did not accept the job.");
      jobCreated = true;
      jobUrl = safeJobUrl(data.jobUrl);
      const held = data.skipped || [];
      ragicNote = held.length ? `Ragic created the job. These fields were not written: ${held.map((item) => `${item.field} (${item.reason})`).join(" ")}` : "";
    } catch (e) {
      ragicNote = e.message;
    }
    paint();
  }

  function show(data) {
    result = data;
    jobRows = [
      { field: "Order Type", value: data.order_type || "", source: "rule" },
      ...(data.job || []),
    ];
    contactRows = data.contact || [];
    ensureContactRows();
    originals = Object.fromEntries([...jobRows, ...contactRows].map((r) => [r.field, r.value || ""]));
    edited = new Set();
    editing = null;
    jobCreated = false;
    jobUrl = "";
    companyState = "loading";
    contactState = "loading";
    contractOpen = /contract/i.test(data.order_type || "");
    ragicNote = "";
    companyMatch = null;
    paint();
    lookupCompany();
  }

  async function lookupCompany() {
    const gen = ++lookupGen;
    companyState = "loading";
    contactState = "loading";
    try {
      const res = await fetch("/ragic/company", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          email: val("Contact Email"),
          contactPhone: val("Contact Phone"),
          companyPhone: val("Company Phone"),
        }),
      });
      const data = await res.json().catch(() => ({}));
      if (gen !== lookupGen || !result) return;
      if (!res.ok) {
        companyState = "not_found";
        contactState = "not_found";
        ragicNote = data.error || "The company lookup did not finish.";
        paint();
        return;
      }
      companyMatch = data;
      companyState = data.found && data.company?.id ? "found" : "not_found";
      contactState = data.found && data.contact?.id ? "found" : "not_found";
      const office = String(data.salesOffice || data.contact?.salesOffice || "").trim();
      if (data.found && office && !edited.has("Sales Office")) {
        const row = byName("Sales Office");
        if (row) {
          row.value = office;
          originals["Sales Office"] = office;
        }
      }
      if (data.note) ragicNote = data.note;
      paint();
    } catch (e) {
      if (gen !== lookupGen || !result) return;
      companyState = "not_found";
      contactState = "not_found";
      ragicNote = e.message;
      paint();
    }
  }

  function clear() {
    result = null;
    jobRows = [];
    contactRows = [];
    edited = new Set();
    jobCreated = false;
    jobUrl = "";
    companyMatch = null;
    lookupGen++;
    ragicNote = "";
    companyState = "not_found";
    contactState = "not_found";
    editing = null;
    paint();
  }

  window.RfqView = { show, clear };
})();
