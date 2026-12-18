# Technical Plan

- `config.js`: Shared Apps Script Web App URL, target sheet `650_EasyEdu Part 3-4_No.2_69Qs`, and Part 3/4 ranges (`32–70`, `71–100`).
- `data.js`: `part34_single` schema (`window.GRAPHIC_DIMS`, `window.TEST_PARTS`, `window.ANSWER_KEY`) extracted directly from the PDF text layer + verified yellow highlight keys + native image xrefs.
- `index.html` / `styles.css` / `app.js`: Student test flow, image zoom lightbox, auto-save session, single 69-Q grading with full answer reveal, and zero-passcode Admin scoreboard.
- `review-mode.css` / `review-mode.js`: Teacher Review & 5-color interval highlighter on `#FFFFFF` / `#000000`.
