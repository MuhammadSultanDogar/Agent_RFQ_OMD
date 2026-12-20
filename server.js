import "dotenv/config";
import express from "express";
import multer from "multer";
import { buildMessage } from "./src/emailParser.js";
import { processEmail } from "./src/pipeline.js";
import { registerAddin } from "./src/addin/routes.js";
import { createRagicJob, findCompany } from "./src/ragic.js";

const app = express();
const upload = multer({ storage: multer.memoryStorage(), limits: { fileSize: 50 * 1024 * 1024, files: 20 } });

app.use(express.static("public"));

const ALLOWED = /\.(eml|msg|pdf|xlsx?|docx?|png|jpe?g|txt)$/i;

// POST /process  (multipart)
//   files: the dropped email (.eml or .msg) and any extra attachments
//   text:  pasted email text (used when no email file is dropped)
// Later, Power Automate can call this same endpoint with the email file.
app.post("/process", upload.array("files"), async (req, res) => {
  try {
    const files = req.files || [];
    const bad = files.find((f) => !ALLOWED.test(f.originalname));
    if (bad) return res.status(400).json({ error: `"${bad.originalname}" is not a supported file. Drop an .eml or .msg email, or a PDF.` });
    const text = req.body.text || "";
    if (!files.length && !text.trim()) return res.status(400).json({ error: "Drop an email file (.eml or .msg) or paste the email text." });

    const t0 = Date.now();
    const msg = await buildMessage({ files, text, subject: req.body.subject || "" });
    const out = await processEmail(msg);
    res.json({ ms: Date.now() - t0, ...out });
  } catch (e) {
    console.error(e);
    res.status(500).json({ error: e.message });
  }
});

app.get("/health", (_req, res) => res.json({ ok: true }));

// The page sends the fields the user is looking at. This does not read the email again.
// Looks up the Contacts sheet. Email first, then contact phone, then company phone.
app.post("/ragic/company", express.json({ limit: "20kb" }), async (req, res) => {
  try {
    const out = await findCompany({
      email: req.body?.email,
      contactPhone: req.body?.contactPhone,
      companyPhone: req.body?.companyPhone,
    });
    res.json(out);
  } catch (e) {
    const code = e.statusCode || 500;
    if (code >= 500) console.error(e);
    res.status(code).json({ error: e.message });
  }
});

app.post("/ragic/job", express.json({ limit: "1mb" }), async (req, res) => {
  try {
    const out = await createRagicJob(req.body?.fields || {});
    res.json(out);
  } catch (e) {
    const code = e.statusCode || 500;
    if (code >= 500) console.error(e);
    res.status(code).json({ error: e.message, skipped: e.skipped || [] });
  }
});

registerAddin(app); // Outlook add-in routes (src/addin/routes.js). The task pane files are in public/addin/.

const port = process.env.PORT || 3000;
app.listen(port, () => console.log(`RFQ agent demo: http://localhost:${port}`));
