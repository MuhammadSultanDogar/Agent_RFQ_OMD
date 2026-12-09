# OMD RFQ Agent (demo stage)

Upload a PDF. The agent reads the title block and returns company name, job number, and date. No email, no Ragic yet.

## Run
```
npm install
cp .env.example .env     # add ANTHROPIC_API_KEY
npm start                      # http://localhost:3000
npm test                       # offline checks. They never call the API.
```

## API (same call Power Automate will use later)
`POST /extract` multipart: `file` (PDF), `emailText` (optional) -> JSON with `value`, `page`, `evidence`, `confidence` per field.

## How it works
1. Keep the first `MAX_PAGES` pages (plan sets can be 100+ pages).
2. Send the PDF to a vision-capable model. It reads the page as an image, so the title block can be anywhere.
3. Forced tool call returns a fixed JSON shape. Missing value = `null`. No guessing.
