// Throwaway dev server for a browser test. NEVER calls the AI: facts and PDF reads are faked.
import express from "express";
import { readFileSync } from "node:fs";
const R = new URL("../../", import.meta.url).pathname.replace(/\/$/, "");
const { registerAddin } = await import(`${R}/src/addin/routes.js`);
const { processEmail } = await import(`${R}/src/pipeline.js`);

const app = express();
app.use(express.static(`${R}/public`));
// the real task pane page, with Microsoft's Office.js replaced by the fake one
app.get("/addin/test.html", (_q, res) => {
  const html = readFileSync(`${R}/public/addin/taskpane.html`, "utf8").replace(/<script src="https:\/\/appsforoffice[^>]*><\/script>/, '<script src="/__fake_office.js"></script>');
  res.type("html").send(html);
});
app.get("/__fake_office.js", (_q, res) => res.type("js").send(readFileSync(`${R}/tools/addin_dev/fake_office.js`, "utf8")));

const facts = {
  asks_sheets_or_pieces: false, asks_square_feet_or_squares: true, asks_joist: false, urgent: false, delivery: null,
  evidence: { sheets_or_pieces: null, square_feet_or_squares: "4,000 sq ft", joist: null, urgent: null, delivery: null },
  bid_date: { text: null, iso: null }, project_name: null,
  job_address: { street: "820 Highway 7", city: "Holly Springs", state: "MS", zip: "38635" },
  material: { qty: "4,000", unit: "sq_ft", depth: "1.5", type: "B", gauge: "22", finish: "G-60", length: null },
  contact: { first_name: "David", last_name: "Garvey" }, company_name: "Smart Industrial Roofing",
  phones: [{ label: "cell", value: "330-391-4623" }], suggested_building_type: null,
};
const slow = new Map();
registerAddin(app, {
  getBaseUrl: () => "https://rfq.example.test",
  processEmail: async (msg) => {
    if (/SLOW/.test(msg.subject)) await new Promise((r) => setTimeout(r, 2500));
    if (/BOOM/.test(msg.subject)) throw new Error("model is down (fake)");
    return processEmail(msg, {
      readFacts: async () => ({ data: facts, usage: {} }),
      readPdf: async () => ({ title_block_found: true, title_block_location: "right strip, page 1", job_name: { value: "SELF-RELIANCE FEDERAL CREDIT UNION", page: 1, evidence: "PROJECT", confidence: "high" }, _meta: { pages_sent: 1, pages_total: 1 } }),
      now: new Date(2026, 11, 14),
    });
  },
});
app.listen(3778, () => console.log("dev server on 3778"));
