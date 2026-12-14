# OMD RFQ Agent (demo stage)

Drag a customer RFQ email into the web page. The agent shows the Ragic job fields, using the rules in Matt's `RFQ-AGENT-SPEC.md`.
Nothing is sent to Ragic. No reply email yet.

## Run
```
npm install
cp .env.example .env     # add ANTHROPIC_API_KEY (never in .env.example)
npm start                # http://localhost:3000
npm test                 # offline checks. They never call the API.
```

## How the page takes the email
- Drop an `.eml` or `.msg` file on the box. PDFs and other files can be dropped too.
- Outlook: drag the email to the Desktop first, then drag the file onto the page. (Dragging straight from Outlook into a browser does not work on every machine.)
- Or paste the email text in the box.
- "Forward as attachment" works: the agent opens the customer email inside.

## What happens (src/pipeline.js)
| Step | Who | File |
|---|---|---|
| Split the rep note from the customer email. Find the customer address. Find the sales rep (address has `odonnellmetaldeck`) | code | `src/forward.js` |
| Read PDF title blocks. **Job name only.** The PDF file name is never the job name | AI (`extract.js`, unchanged) | `extract.js` |
| Read facts from the email text. One text-only call, temperature 0 | AI | `src/facts.js` |
| Check every fact and every quote against the email text. Drop what is not there | code | `src/facts.js` (`cleanFacts`) |
| Order type (spec Section 4) | code | `src/rules.js` |
| Fill the fields, dates (Mon-Fri), phones `###-###-####`, job name rules (spec Sections 5, 6) | code | `src/rules.js` |

Each value in the result is marked: customer stated, PDF title block, OMD rule, inferred, or blank.

## Not built yet
Ragic company and contact lookup, Ragic create, reply email to the rep, Power Automate. See the "Not connected yet" list on the page.

## API (same call Power Automate will use later)
`POST /process` multipart: `files` (email and attachments), `text` (pasted email text) -> JSON.
