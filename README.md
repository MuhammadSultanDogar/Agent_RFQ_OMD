# OMD RFQ Agent (demo stage)

Drop an email or a PDF. The agent reads the message and any PDF attached to it, then fills the RFQ fields. It does not write to Ragic yet.

## Run
```
npm install
cp .env.example .env     # add ANTHROPIC_API_KEY
npm start                      # http://localhost:3000
npm test                       # offline checks. They never call the API.
```

## API (same call Power Automate will use later)
`POST /extract` multipart: `files` (`.eml`, `.msg`, `.txt`, or `.pdf`, repeatable), `emailText` (optional). A PDF nested in the email is included. Returns order type, field rows, contact, warnings, and the PDF title block when a PDF was read.

## How it works
1. Read the email. If it has a PDF, or a PDF was dropped with it, keep the first `MAX_PAGES` pages of each.
2. The model copies only words that are written. Missing stays empty.
3. Order type, job name, dates, and sales rep are decided in code from the field rules.
