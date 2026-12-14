import "dotenv/config";
import express from "express";
import multer from "multer";
import { prepareInputs } from "./parseMail.js";
import { extractRfq } from "./extract.js";
import { readSelectedOutlookMessage } from "./outlook.js";
import { storedOutlookItem } from "./outlookItem.js";
import { createMemoryItemStore } from "./itemStore.js";
import { publicOrigin } from "./scripts/write-manifest.js";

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

const itemTtlMs = Math.max(1, Number(process.env.ITEM_TTL_MINUTES || 15)) * 60 * 1000;
const itemMaxBytes = Math.max(1, Number(process.env.ITEM_MAX_MB || 40)) * 1024 * 1024;
const items = createMemoryItemStore({ ttlMs: itemTtlMs });
const itemSweep = setInterval(() => items.purge(), 60 * 1000);
itemSweep.unref?.();
const expiredMessage = "This link has expired. In Outlook, select the email and choose Open in tool again.";
const itemId = /^[A-Za-z0-9_-]{43}$/;

function toolOrigin(req) {
  if (process.env.PUBLIC_BASE_URL) {
    try {
      return publicOrigin(process.env.PUBLIC_BASE_URL);
    } catch {
      /* The page that received the upload is the fallback. */
    }
  }
  return `${req.protocol}://${req.get("host")}`;
}

// The Outlook pane stores the message here and opens /?item=ID in the browser.
// The page then uses the normal /extract flow. The id is the only thing in the URL.
app.post("/items", express.json({ limit: `${Math.ceil(itemMaxBytes / (1024 * 1024))}mb` }), async (req, res) => {
  try {
    const stored = storedOutlookItem(req.body);
    const bytes = Buffer.byteLength(stored.emailText) + stored.pdfs.reduce((sum, pdf) => sum + pdf.buf.length, 0);
    if (bytes > itemMaxBytes) {
      return res.status(400).json({ error: "This email is too large for the add-in to send. A PDF over 25 MB has to be dropped on the RFQ page instead." });
    }
    const saved = await items.put({
      emailText: stored.emailText,
      dropNote: stored.dropNote,
      pdfs: stored.pdfs.map((pdf) => ({ name: pdf.name, base64: pdf.buf.toString("base64") })),
    });
    res.json({
      url: `${toolOrigin(req)}/?item=${saved.id}`,
      notices: stored.notices,
    });
  } catch (e) {
    const code = e.statusCode || 500;
    if (code >= 500) console.error(e);
    res.status(code).json({ error: e.message });
  }
});

app.get("/items/:id", async (req, res) => {
  if (!itemId.test(req.params.id)) return res.status(404).json({ error: expiredMessage });
  const item = await items.get(req.params.id);
  if (!item) return res.status(404).json({ error: expiredMessage });
  res.json(item);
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
