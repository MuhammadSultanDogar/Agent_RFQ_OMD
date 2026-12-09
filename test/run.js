// Offline checks. They never call the API. Run: npm test
import assert from "node:assert/strict";
import { spawn } from "node:child_process";
import { PDFDocument } from "pdf-lib";
import { firstPages } from "../extract.js";

async function blankPdf(n) {
  const d = await PDFDocument.create();
  for (let i = 0; i < n; i++) d.addPage([792, 612]);
  return Buffer.from(await d.save());
}

// 1. A big plan set is cut to the first pages
const big = await firstPages(await blankPdf(12), 4);
assert.equal(big.total, 12);
assert.equal(big.sent, 4);
assert.equal((await PDFDocument.load(big.buf)).getPageCount(), 4);

// 2. A small PDF is not cut
assert.equal((await firstPages(await blankPdf(1), 4)).sent, 1);

// 3. A damaged file does not crash
assert.equal((await firstPages(Buffer.from("not a pdf"))).sent, null);

// 4. The server rejects bad requests (these never reach the API)
const port = 3999;
const srv = spawn("node", ["server.js"], { env: { ...process.env, PORT: port }, stdio: "pipe" });
await new Promise((r) => srv.stdout.once("data", r));
try {
  const none = await fetch(`http://localhost:${port}/extract`, { method: "POST", body: new FormData() });
  assert.equal(none.status, 400);
  const fd = new FormData();
  fd.append("file", new Blob(["hello"], { type: "text/plain" }), "notes.txt");
  const txt = await fetch(`http://localhost:${port}/extract`, { method: "POST", body: fd });
  assert.equal(txt.status, 400);
} finally {
  srv.kill();
}
console.log("all tests passed");
