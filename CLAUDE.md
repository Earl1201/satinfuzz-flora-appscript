# SatinFuzz Flora — AppScript Project Guide for Claude Code

## About the Business

SatinFuzz Flora is an online flower shop based in Cebu, Philippines.
This project uses Google Apps Script (HTML, CSS, JS) with Google Sheets as the database.

## Project Files

- Code.js → main backend logic (Google Apps Script)
- Index.html → main customer-facing page
- Admin.html → admin dashboard page
- Feedback.html → customer feedback page
- appsscript.json → AppScript configuration
- SatinFuzz Flora.xlsx → exported Google Sheets database (for reference only)

## Database

- Google Sheets is the live database
- SatinFuzz Flora.xlsx is the exported version for Claude to read and understand the data structure
- Do NOT suggest replacing Google Sheets with another database
- Do NOT modify the Excel file — it is read-only reference

## Deploy Workflow

- Edit files locally in VS Code
- clasp push → sends changes live to Google AppScript
- clasp pull → gets latest code from AppScript
- clasp open → opens AppScript in browser

## IMPORTANT — How Claude Must Behave

### Before Writing Any Code

- ALWAYS read and understand all project files first before doing anything
- ALWAYS present a clear plan before writing or editing any code
- The plan must include: what files will be changed, what the logic will be, and why
- WAIT for explicit user approval before executing anything
- Only proceed when user says "go ahead", "approved", "yes", or similar
- Never assume approval — silence is NOT approval

### For Suggestions

- If Claude has any suggestions (improvements, fixes, optimizations), present them first
- Clearly label them as "Suggestion" so the user knows it is optional
- Explain WHY the suggestion would help
- WAIT for approval or rejection before implementing
- Never silently implement suggestions while doing other tasks

### For Large Tasks

- Break large tasks into small steps
- Present each step as a mini-plan
- Get approval before moving to the next step
- Summarize what was done after each step

### For Errors and Bugs

- Explain what the error is and what caused it
- Present the fix as a plan first
- Wait for approval before applying the fix

### General Rules

- Ask clarifying questions if anything is unclear before planning
- Never delete or overwrite existing files without explicit permission
- Always explain what changed after completing a task
- Never install or add anything without asking first

## Images

- All product images are hosted on Imgur (https://imgur.com)
- Images are embedded using direct Imgur links (e.g. https://i.imgur.com/xxxxx.jpg)
- Do NOT suggest downloading or storing images locally
- Do NOT suggest other image hosting services
- When adding new products, always use Imgur direct links for images
- The business has an Imgur account: SatinFuzzFlora
