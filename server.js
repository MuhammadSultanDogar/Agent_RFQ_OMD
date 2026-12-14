import "dotenv/config";
import express from "express";
import multer from "multer";
import { prepareInputs } from "./parseMail.js";
import { extractRfq } from "./extract.js";
import { readSelectedOutlookMessage } from "./outlook.js";
import { fromOutlookItem } from "./outlookItem.js";

const app = express();
const upload = multer({ storage: multer.memoryStorage(), limits: { fileSize: 40 * 1024 * 1024 } });

app.use(express.static("public"));

function collect(req, res, next) {
  upload.fields([
    { name: "files", maxCount: 20 },
    { name: "file", maxCount: 5 },
  ])(req, res, (err) => {
    if (err) return res.status(400).json({ error: err.message });
    next();
  });
}

// POST /extract  multipart: files or file = .eml, .msg, .txt, or .pdf. emailText is optional.
// A PDF attached to the email is read with the message. Nothing is written to Ragic.
app.post("/extract", collect, async (req, res) => {
  const groups = req.files || {};
  const files = [...(groups.files || []), ...(groups.file || [])];
  const t0 = Date.now();
  try {
    const prepared = await prepareInputs(files, req.body.emailText || "");
    const result = await extractRfq(prepared);
    if (req.body.dropNote) result.warnings.push(String(req.body.dropNote));
    res.json({ ms: Date.now() - t0, ...result });
  } catch (e) {
    const code = e.statusCode || 500;
    if (code >= 500) console.error(e);
    res.status(code).json({ error: e.message });
  }
});

function localOnly(req, res, next) {
  const ip = req.socket.remoteAddress || "";
  if (ip === "127.0.0.1" || ip === "::1" || ip.endsWith("127.0.0.1")) return next();
  res.status(403).json({ error: "This action only works on this computer." });
}

// Classic Outlook can save the selected message, with attachments, on this PC.
app.post("/outlook/selected", localOnly, async (req, res) => {
  const t0 = Date.now();
  try {
    const msg = await readSelectedOutlookMessage();
    const prepared = await prepareInputs([{
      originalname: msg.name,
      mimetype: "message/rfc822",
      buffer: msg.buffer,
    }]);
    const result = await extractRfq(prepared);
    res.json({ ms: Date.now() - t0, ...result });
  } catch (e) {
    const code = e.statusCode || 500;
    if (code >= 500) console.error(e);
    res.status(code).json({ error: e.message });
  }
});

// One request, one reply. The add-in sends the open message and this response
// goes only to that request. Nothing from it is kept for the next person.
app.post("/extract/item", express.json({ limit: "40mb" }), async (req, res) => {
  const t0 = Date.now();
  try {
    const prepared = fromOutlookItem(req.body);
    const result = await extractRfq(prepared);
    res.json({ ms: Date.now() - t0, ...result });
  } catch (e) {
    const code = e.statusCode || 500;
    if (code >= 500) console.error(e);
    res.status(code).json({ error: e.message });
  }
});

app.use((err, _req, res, next) => {
  if (err?.type === "entity.too.large") {
    return res.status(400).json({ error: "This email is too large for the add-in to send. A PDF over 25 MB has to be dropped on the RFQ page instead." });
  }
  if (err instanceof SyntaxError) return res.status(400).json({ error: "The message was not valid JSON." });
  next(err);
});

app.get("/health", (_req, res) => res.json({ ok: true }));

const port = process.env.PORT || 3000;
app.listen(port, () => console.log(`RFQ agent demo: http://localhost:${port}`));
