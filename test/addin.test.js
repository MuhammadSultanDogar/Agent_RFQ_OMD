// Offline checks for the Outlook add-in. They NEVER call the AI.
//  - The API key is removed from this process, so an accidental AI call would fail instead of costing money.
//  - Most tests use a fake extraction function.
//  - One test runs the REAL pipeline with a 2-character email and no PDF. That path never reaches the AI.
// Run: node test/addin.test.js
// This does not test Outlook itself. See docs/outlook-addin-setup.md for the checklist to test inside Outlook.
delete process.env.ANTHROPIC_API_KEY;

import assert from "node:assert/strict";
import { readFileSync, readdirSync, statSync } from "node:fs";
import { spawnSync } from "node:child_process";
import { fileURLToPath } from "node:url";
import { join } from "node:path";
import vm from "node:vm";
import express from "express";
import { registerAddin, MAX_PDF_MB } from "../src/addin/routes.js";
import { renderManifest, normalizeBaseUrl } from "../src/addin/manifest.js";

const ROOT = fileURLToPath(new URL("..", import.meta.url));
let passed = 0;
const t = async (name, fn) => {
  try { await fn(); passed++; console.log("  ok  " + name); } catch (e) { console.log("FAIL  " + name + "\n      " + e.message); process.exitCode = 1; }
};
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
const TEST_URL = "https://rfq.example.test"; // a made-up address, used only as test input

// ---------- manifest ----------
console.log("Manifest");
await t("the address must be https, with no path", () => {
  assert.equal(normalizeBaseUrl("https://rfq.example.test/"), TEST_URL);
  assert.equal(normalizeBaseUrl(" HTTPS://RFQ.Example.test "), TEST_URL);
  assert.equal(normalizeBaseUrl("https://rfq.example.test:8443"), "https://rfq.example.test:8443");
  for (const bad of ["", undefined, "http://rfq.example.test", "rfq.example.test", "https://rfq.example.test/app", "https://rfq.example.test/?a=1", "https://u:p@rfq.example.test"]) {
    assert.throws(() => normalizeBaseUrl(bad), /PUBLIC_BASE_URL/, `should reject ${bad}`);
  }
});
await t("one value fills every address in the manifest", () => {
  const xml = renderManifest(TEST_URL);
  assert.ok(!/\{\{/.test(xml), "placeholder left");
  assert.ok(xml.includes(`${TEST_URL}/addin/taskpane.html`));
  assert.ok(xml.includes(`${TEST_URL}/addin/icon-80.png`));
  assert.ok(xml.includes(`${TEST_URL}/addin/help.html`));
  const hosts = new Set([...xml.matchAll(/https?:\/\/([^/"'\s<>]+)/g)].map((m) => m[1]));
  for (const h of hosts) assert.ok(["rfq.example.test", "schemas.microsoft.com", "www.w3.org"].includes(h), `unexpected address in manifest: ${h}`);
  assert.ok(!/localhost|127\.0\.0\.1/.test(xml));
  assert.notEqual(renderManifest("https://other.example.test"), xml, "the address must change the manifest");
});
await t("the manifest has what the add-in needs (read mode button, pinning, 1.8, read permission, same Id)", () => {
  const xml = renderManifest(TEST_URL);
  for (const need of ['xsi:type="MailApp"', "MessageReadCommandSurface", 'xsi:type="ShowTaskpane"', "<SupportsPinning>true</SupportsPinning>",
    'VersionOverridesV1_1', 'DefaultMinVersion="1.8"', "<Permissions>ReadItem</Permissions>", "E45D38DE-98AB-4D6C-92CC-2AF4B76B296F"]) {
    assert.ok(xml.includes(need), `missing: ${need}`);
  }
  assert.ok(!/ReadWrite/.test(xml), "the add-in must not ask for write permission");
});
await t("the manifest is well-formed XML (xmllint, if installed)", () => {
  const r = spawnSync("xmllint", ["--noout", "-"], { input: renderManifest(TEST_URL), encoding: "utf8" });
  if (r.error) return console.log("      (xmllint not installed: skipped)");
  assert.equal(r.status, 0, r.stderr);
});
await t("no address is written in the add-in code (only Microsoft's Office.js address and XML names)", () => {
  const files = [
    "addin/manifest.template.xml", "tools/make_addin_manifest.js", "tools/make_addin_icons.js",
    ...readdirSync(join(ROOT, "public/addin")).filter((f) => /\.(html|js|css)$/.test(f)).map((f) => "public/addin/" + f),
    ...readdirSync(join(ROOT, "src/addin")).map((f) => "src/addin/" + f),
  ];
  const ok = new Set(["schemas.microsoft.com", "www.w3.org", "appsforoffice.microsoft.com", "rfq.example.com"]);
  for (const f of files) {
    const src = readFileSync(join(ROOT, f), "utf8");
    assert.ok(!/localhost|127\.0\.0\.1|0\.0\.0\.0/.test(src), `${f}: localhost or a local address`);
    for (const m of src.matchAll(/https?:\/\/([^/"'\s<>)`]+)/g)) assert.ok(ok.has(m[1]), `${f}: hardcoded address ${m[0]}`);
  }
});

// ---------- attachments in the pane ----------
console.log("Attachments in the pane");
const classify = (() => {
  const ctx = { window: undefined };
  vm.runInNewContext(readFileSync(join(ROOT, "public/addin/attachments.js"), "utf8"), ctx);
  return ctx.OmdAttachments.classifyAttachments;
})();
const MB = 1048576;
const names = (list) => Array.from(list, (a) => a.name); // the code under test runs in another vm realm
const att = (name, o = {}) => ({ id: "id-" + name, name, size: 1000, attachmentType: "file", isInline: false, ...o });
await t("inline images are ignored, even PDFs named like logos", () => {
  const r = classify([att("logo.png", { isInline: true }), att("sig.pdf", { isInline: true }), att("plans.pdf")]);
  assert.equal(r.inlineCount, 2);
  assert.deepEqual(names(r.pdfs), ["plans.pdf"]);
  assert.equal(r.others.length, 0);
});
await t("cloud links and attached emails are not read", () => {
  const r = classify([att("https://x/plans.pdf", { attachmentType: "cloud" }), att("Fwd: RFQ", { attachmentType: "item" }), att("a.pdf")]);
  assert.equal(r.cloud.length, 1); assert.equal(r.items.length, 1); assert.equal(r.pdfs.length, 1);
});
await t("a PDF is found by its extension, any case; other files are listed", () => {
  const r = classify([att("PLANS.PDF"), att("take-off.xlsx"), att("photo.jpg"), att("notes.pdf.txt")]);
  assert.deepEqual(names(r.pdfs), ["PLANS.PDF"]);
  assert.deepEqual(names(r.others), ["take-off.xlsx", "photo.jpg", "notes.pdf.txt"]);
});
await t("large PDFs are skipped; only the first maxPdfs are sent", () => {
  const list = [att("big.pdf", { size: (MAX_PDF_MB + 1) * MB }), att("1.pdf"), att("2.pdf"), att("3.pdf"), att("4.pdf"), att("5.pdf")];
  const r = classify(list, { maxPdfs: 3, maxPdfMb: MAX_PDF_MB });
  assert.deepEqual(names(r.largePdfs), ["big.pdf"]);
  assert.deepEqual(names(r.pdfs), ["1.pdf", "2.pdf", "3.pdf"]);
  assert.deepEqual(names(r.extraPdfs), ["4.pdf", "5.pdf"]);
});
await t("no attachments (or none given) is fine", () => {
  assert.equal(classify([]).pdfs.length, 0);
  assert.equal(classify(undefined).pdfs.length, 0);
});

// ---------- backend route ----------
console.log("Backend route /addin/extract");
function startServer(opts) {
  const app = express();
  registerAddin(app, opts);
  return new Promise((resolve) => {
    const srv = app.listen(0, "127.0.0.1", () => resolve({ srv, url: `http://127.0.0.1:${srv.address().port}` }));
  });
}
const pdfBlob = (marker) => new Blob([Buffer.from(`%PDF-1.4\n${marker}\n`)], { type: "application/pdf" });
const form = (o = {}) => {
  const f = new FormData();
  f.append("subject", o.subject ?? "RFQ test");
  f.append("fromName", o.fromName ?? "Matt Weiss");
  f.append("fromEmail", o.fromEmail ?? "Matt.Weiss@odonnellmetaldeck.com");
  if (o.recipientEmails) f.append("recipientEmails", o.recipientEmails);
  f.append("date", o.date ?? "2026-12-14T08:00:00Z");
  f.append("body", o.body ?? "Please quote this job. Plans attached.");
  f.append("requestId", o.requestId ?? "r1");
  if (o.otherFiles) f.append("otherFiles", o.otherFiles);
  for (const p of o.pdfs ?? []) f.append("files", pdfBlob(p.marker), p.name);
  return f;
};
// Fake extraction. It returns what it received, so the test can see exactly what the route built.
const fake = async (msg) => {
  await sleep(Math.random() * 25);
  return {
    seen: {
      subject: msg.subject, text: msg.text, from: msg.from, date: msg.date?.toISOString() ?? null, notes: msg.notes,
      files: msg.attachments.map((a) => ({ name: a.filename, content: a.content.toString().trim(), bytes: a.content.length })),
    },
  };
};

const { srv, url } = await startServer({ processEmail: fake, getBaseUrl: () => TEST_URL });
try {
  await t("builds the same message the paste page builds, plus sender and date from Outlook", async () => {
    const res = await fetch(`${url}/addin/extract`, { method: "POST", body: form({ pdfs: [{ marker: "AAA", name: "plans.pdf" }], otherFiles: JSON.stringify(["take-off.xlsx"]) }) });
    const j = await res.json();
    assert.equal(res.status, 200);
    assert.equal(res.headers.get("cache-control"), "no-store");
    assert.equal(j.requestId, "r1");
    assert.equal(j.seen.subject, "RFQ test");
    assert.equal(j.seen.text, "Please quote this job. Plans attached.");
    assert.deepEqual(j.seen.from, { name: "Matt Weiss", address: "matt.weiss@odonnellmetaldeck.com" }); // lowercase
    assert.equal(j.seen.date, "2026-12-14T08:00:00.000Z");
    assert.deepEqual(j.seen.files, [
      { name: "plans.pdf", content: "%PDF-1.4\nAAA", bytes: 13 },
      { name: "take-off.xlsx", content: "", bytes: 0 }, // listed by name only
    ]);
    assert.ok(j.seen.notes.some((n) => /listed by name only/.test(n)));
  });
  await t("works with no PDF (email text only)", async () => {
    const res = await fetch(`${url}/addin/extract`, { method: "POST", body: form() });
    assert.equal(res.status, 200);
    assert.equal((await res.json()).seen.files.length, 0);
  });
  await t("works with a PDF and no email text", async () => {
    const res = await fetch(`${url}/addin/extract`, { method: "POST", body: form({ body: "", pdfs: [{ marker: "B", name: "only.pdf" }] }) });
    assert.equal(res.status, 200);
  });
  await t("rejects: nothing to read, a non-PDF file, bad otherFiles", async () => {
    const post = (f) => fetch(`${url}/addin/extract`, { method: "POST", body: f });
    assert.equal((await post(form({ body: "  " }))).status, 400);
    const exe = form(); exe.append("files", new Blob(["MZ"]), "virus.exe");
    const r = await post(exe);
    assert.equal(r.status, 400);
    assert.match((await r.json()).error, /not a PDF/);
    assert.equal((await post(form({ otherFiles: "{not json" }))).status, 400);
    assert.equal((await post(form({ otherFiles: JSON.stringify([1, 2]) }))).status, 400);
  });
  await t("a failure inside the extraction is a clear JSON 500 that keeps the request id", async () => {
    const bad = await startServer({ processEmail: async () => { throw new Error("model is down"); } });
    try {
      const res = await fetch(`${bad.url}/addin/extract`, { method: "POST", body: form({ requestId: "r9" }) });
      const j = await res.json();
      assert.equal(res.status, 500);
      assert.equal(j.error, "model is down");
      assert.equal(j.requestId, "r9");
    } finally { bad.srv.close(); }
  });
  await t("40 people at once: every answer goes back to the request that asked (no shared state)", async () => {
    const N = 40;
    const jobs = Array.from({ length: N }, (_, i) => fetch(`${url}/addin/extract`, {
      method: "POST",
      body: form({ subject: `subject ${i}`, body: `body ${i}`, requestId: `req-${i}`, fromEmail: `rep${i}@odonnellmetaldeck.com`, pdfs: [{ marker: `PDF-${i}`, name: `p${i}.pdf` }] }),
    }).then((r) => r.json()));
    const out = await Promise.all(jobs);
    out.forEach((j, i) => {
      assert.equal(j.requestId, `req-${i}`);
      assert.equal(j.seen.subject, `subject ${i}`);
      assert.equal(j.seen.text, `body ${i}`);
      assert.equal(j.seen.from.address, `rep${i}@odonnellmetaldeck.com`);
      assert.deepEqual(j.seen.files.map((f) => [f.name, f.content]), [[`p${i}.pdf`, `%PDF-1.4\nPDF-${i}`]]);
    });
  });
  await t("GET /addin/config gives the limits", async () => {
    const j = await (await fetch(`${url}/addin/config`)).json();
    assert.equal(j.maxPdfs, 3);
    assert.equal(j.maxPdfMb, MAX_PDF_MB);
  });
  await t("GET /addin/manifest.xml uses PUBLIC_BASE_URL; without it the answer is a clear 503", async () => {
    const ok = await fetch(`${url}/addin/manifest.xml`);
    assert.equal(ok.status, 200);
    assert.match(ok.headers.get("content-type"), /xml/);
    assert.ok((await ok.text()).includes(`${TEST_URL}/addin/taskpane.html`));
    const none = await startServer({ processEmail: fake, getBaseUrl: () => "" });
    try {
      const r = await fetch(`${none.url}/addin/manifest.xml`);
      assert.equal(r.status, 503);
      assert.match(await r.text(), /PUBLIC_BASE_URL is not set/);
    } finally { none.srv.close(); }
  });

  // The REAL extraction code. The email is 2 characters, so the pipeline skips the AI call. No PDF, so no PDF call.
  await t("the real pipeline runs behind the route (no AI call)", async () => {
    const real = await startServer({});
    try {
      const f = form({ body: "Hi", fromName: "Matt Weiss", fromEmail: "matt.weiss@odonnellmetaldeck.com", subject: "Holly Spring Mississippi" });
      const res = await fetch(`${real.url}/addin/extract`, { method: "POST", body: f });
      const j = await res.json();
      assert.equal(res.status, 200, JSON.stringify(j));
      assert.equal(j.requestId, "r1");
      assert.equal(j.sales_rep.name, "Matt Weiss");
      assert.equal(j.subject, "Holly Spring Mississippi");
      const roster = form({ body: "Hi", fromName: "Pat Lee", fromEmail: "pat@example.com", subject: "Holly Spring Mississippi" });
      roster.append("recipientEmails", JSON.stringify(["josh@tombari.net"]));
      const rosterRes = await fetch(`${real.url}/addin/extract`, { method: "POST", body: roster });
      const rosterJson = await rosterRes.json();
      assert.equal(rosterRes.status, 200, JSON.stringify(rosterJson));
      assert.equal(rosterJson.sales_rep.name, "Josh Comfort");
      assert.equal(rosterJson.job.find((r) => r.field === "Sales Rep").value, "Josh Comfort");
      const rep = j.job.find((r) => r.field === "Sales Rep");
      assert.equal(rep.value, "Matt Weiss");
      assert.ok(j.warnings.some((w) => /almost no text/.test(w)), "the pipeline must have skipped the AI step");
    } finally { real.srv.close(); }
  });
} finally {
  srv.close();
}

// The existing page must still be served by the same static folder
await t("the task pane files exist where the manifest says", () => {
  for (const f of ["taskpane.html", "taskpane.js", "taskpane.css", "attachments.js", "help.html", "icon-16.png", "icon-32.png", "icon-64.png", "icon-80.png", "icon-128.png"]) {
    assert.ok(statSync(join(ROOT, "public/addin", f)).size > 0, f);
  }
});

console.log(`\n${passed} passed`);
