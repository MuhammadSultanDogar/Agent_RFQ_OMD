import "dotenv/config";
import express from "express";
import multer from "multer";
import { extractTitleBlock } from "./extract.js";

const app = express();
const upload = multer({ storage: multer.memoryStorage(), limits: { fileSize: 30 * 1024 * 1024 } });

app.use(express.static("public"));

// POST /extract  (multipart: file = PDF, emailText = optional)
// Later, Power Automate calls this same endpoint with the attachment from the email.
app.post("/extract", upload.single("file"), async (req, res) => {
  if (!req.file) return res.status(400).json({ error: "Send a PDF in the 'file' field." });
  if (req.file.mimetype !== "application/pdf" && !req.file.originalname.toLowerCase().endsWith(".pdf"))
    return res.status(400).json({ error: "File must be a PDF." });
  try {
    const t0 = Date.now();
    const result = await extractTitleBlock(req.file.buffer, { emailText: req.body.emailText || "" });
    res.json({ file: req.file.originalname, ms: Date.now() - t0, ...result });
  } catch (e) {
    console.error(e);
    res.status(500).json({ error: e.message });
  }
});

app.get("/health", (_req, res) => res.json({ ok: true }));

const port = process.env.PORT || 3000;
app.listen(port, () => console.log(`RFQ agent demo: http://localhost:${port}`));
