// Outlook add-in routes. This file only ADDS routes. It calls the same extraction the paste page uses:
//   buildMessage()  (src/emailParser.js)  ->  processEmail()  (src/pipeline.js)
// Nothing here changes the model, the prompts or the rules.
//
// Many people use this at the same time, so there is NO state on the server:
// no "latest email" variable, no temp files, no cache. Everything a request needs arrives in that request,
// and the answer goes back on that same request.
import multer from "multer";
import { buildMessage, isPdf } from "../emailParser.js";
import { processEmail as realProcessEmail, MAX_PDFS } from "../pipeline.js";
import { renderManifest } from "./manifest.js";

export const MAX_PDF_MB = 25; // the pane refuses bigger PDFs before it downloads them
const MAX_FILE_BYTES = 50 * 1024 * 1024; // hard limit on the server, same as the paste page
const MAX_TEXT_BYTES = 5 * 1024 * 1024;
const MAX_OTHER_NAMES = 50;

const str = (v, max = 500) => String(v ?? "").slice(0, max);

/** Run a multer middleware and answer with JSON (not an HTML page) when it fails. */
const receive = (mw) => (req, res, next) =>
  mw(req, res, (err) => {
    if (!err) return next();
    const messages = {
      LIMIT_FILE_SIZE: [413, `A PDF is larger than ${MAX_FILE_BYTES / 1024 / 1024} MB.`],
      LIMIT_FILE_COUNT: [400, "Too many files in one request."],
      LIMIT_FIELD_VALUE: [413, "The email text is too large."],
      LIMIT_UNEXPECTED_FILE: [400, "Unexpected file field. Send PDFs in the 'files' field."],
    };
    const [code, msg] = messages[err.code] || [400, `The request could not be read: ${err.message}`];
    res.status(code).json({ error: msg });
  });

/**
 * @param app  the Express app
 * @param opts.processEmail  the extraction function (tests pass a fake one; production uses the real one)
 * @param opts.getBaseUrl    returns the public address. Read on every request so there is nothing cached.
 */
export function registerAddin(app, { processEmail = realProcessEmail, getBaseUrl = () => process.env.PUBLIC_BASE_URL } = {}) {
  const upload = multer({
    storage: multer.memoryStorage(),
    limits: { fileSize: MAX_FILE_BYTES, files: 10, fieldSize: MAX_TEXT_BYTES, fields: 20 },
  });

  // Limits the pane needs. The pane never hardcodes them.
  app.get("/addin/config", (_req, res) => {
    res.set("Cache-Control", "no-store");
    res.json({ maxPdfs: MAX_PDFS, maxPdfMb: MAX_PDF_MB });
  });

  // The manifest for the address in PUBLIC_BASE_URL. The admin center accepts this URL or the downloaded file.
  app.get("/addin/manifest.xml", (_req, res) => {
    try {
      const xml = renderManifest(getBaseUrl());
      res.set("Cache-Control", "no-store");
      res.type("application/xml").set("Content-Disposition", 'attachment; filename="manifest.xml"').send(xml);
    } catch (e) {
      res.status(503).type("text/plain").send(`The manifest is not available. ${e.message}`);
    }
  });

  // POST /addin/extract  (multipart/form-data)
  //   subject, fromName, fromEmail, date, body   the open email, as Outlook gave it to the pane
  //   otherFiles                                 JSON array of file NAMES (non-PDF files; content is not sent)
  //   requestId                                  the pane's id for this click. It is sent back unchanged.
  //   files                                      the PDF attachments (0 to a few)
  app.post("/addin/extract", receive(upload.array("files")), async (req, res) => {
    res.set("Cache-Control", "no-store");
    try {
      const b = req.body || {};
      const files = req.files || [];
      const text = String(b.body ?? "");

      const notPdf = files.find((f) => !isPdf({ filename: f.originalname, contentType: f.mimetype, content: f.buffer }));
      if (notPdf) return res.status(400).json({ error: `"${notPdf.originalname}" is not a PDF. The add-in sends PDFs only.` });
      if (!text.trim() && !files.length) return res.status(400).json({ error: "The email has no text and no PDF." });

      let otherFiles = [];
      if (b.otherFiles) {
        try {
          otherFiles = JSON.parse(b.otherFiles);
        } catch {
          return res.status(400).json({ error: "otherFiles must be a JSON list of file names." });
        }
        if (!Array.isArray(otherFiles) || otherFiles.length > MAX_OTHER_NAMES || otherFiles.some((n) => typeof n !== "string")) {
          return res.status(400).json({ error: "otherFiles must be a JSON list of file names." });
        }
      }

      const t0 = Date.now();
      // Same message builder as the paste page. Then add what only Outlook knows: who sent it and when.
      const msg = await buildMessage({ files, text, subject: str(b.subject, 1000) });
      msg.from = { name: str(b.fromName, 300), address: str(b.fromEmail, 320).trim().toLowerCase() };
      let recipients = [];
      if (b.recipientEmails) {
        try { recipients = JSON.parse(b.recipientEmails); } catch {
          return res.status(400).json({ error: "recipientEmails must be a JSON list of email addresses." });
        }
        if (!Array.isArray(recipients) || recipients.length > 40 || recipients.some((n) => typeof n !== "string")) {
          return res.status(400).json({ error: "recipientEmails must be a JSON list of email addresses." });
        }
      }
      msg.recipients = recipients.map((addr) => str(addr, 320).trim().toLowerCase()).filter(Boolean);
      const d = b.date ? new Date(b.date) : null;
      msg.date = d && !Number.isNaN(d.getTime()) ? d : null;

      // Other files (xlsx, docx, images) are listed by name so "Bid Documents" is complete. Their content is not sent.
      for (const name of otherFiles) {
        msg.attachments.push({ filename: str(name, 255), contentType: "application/octet-stream", content: Buffer.alloc(0) });
      }
      if (otherFiles.length) {
        msg.notes.push(`${otherFiles.length} other file${otherFiles.length > 1 ? "s are" : " is"} listed by name only. The add-in does not send files that are not PDFs.`);
      }

      const out = await processEmail(msg);
      res.json({ ms: Date.now() - t0, requestId: str(b.requestId, 100), ...out });
    } catch (e) {
      console.error("addin/extract failed:", e.message);
      res.status(500).json({ error: e.message, requestId: str(req.body?.requestId, 100) });
    }
  });
}
