# [ * ] Starmark — Confidential Word Redaction

A browser-based tool for redacting confidential information from Word (.docx)
documents. **Nothing is ever uploaded** — parsing, detection and export all
happen locally in the browser tab. The page works offline after the first
visit, which you can verify by switching Wi-Fi off and using it.

## What it does

- Detects **personal names, companies/firms, figures & amounts, addresses,
  and contacts/IDs** in English and Chinese using rules and dictionaries —
  no LLM, no API calls, no document data transmitted.
- Optional **enhanced English name detection** using a small AI model that
  downloads once (~110 MB) and runs entirely inside the browser. The document
  never leaves the device either way.
- **Preview / Final / Side-by-side** views of the full document, with a
  sidebar listing every redaction. Click **×** to keep an item, click **✎**
  to give it a custom replacement, or select any text on the page to redact
  every occurrence of it.
- Replacement defaults to `[***]`, editable globally. **Anonymise labels**
  mode replaces each unique item consistently — `[Company A]`,
  `[Individual 1]`, `[Amount 1]` — keeping the document readable.
- **Custom terms list** (project codenames, party names) stored only in the
  local browser; import/export as .txt to share within a team.
- Export **preserves the original formatting**: the redacted text is removed
  from the document's own XML; everything else is untouched. Metadata scrub
  (on by default) clears author fields, removes comments and accepts tracked
  changes.
- A **safety check** dialog summarises what will happen before every download.

## Deploying on GitHub Pages

1. Create a new repository on GitHub (e.g. `starmark`).
2. Upload the contents of this folder (`index.html`, `sw.js`, `assets/`,
   `README.md`) to the repository root — via `git push` or GitHub's
   *Add file → Upload files* in the browser.
3. In the repository: **Settings → Pages → Source: Deploy from a branch →
   Branch: main / (root) → Save**.
4. After ~1 minute the site is live at
   `https://<your-username>.github.io/starmark/`. Share that link with the team.

> Note: GitHub Pages sites are publicly reachable. That is fine here — the
> repository contains only this code, never any document. Documents are opened
> with the browser's local File API and are never sent anywhere.

## Confidentiality model (for IT / team review)

| Question | Answer |
|---|---|
| Is the document uploaded? | No. There is no server. Files are read with the local File API. |
| Any LLM or external AI API? | No. Detection is rule-based. The optional name model runs locally in-browser. |
| Network requests? | Only static assets: this page, fonts, the JSZip library, and (if enabled) the one-time model download. None contain or receive document content. Verify in DevTools → Network, or use the tool offline. |
| Is redaction real? | Yes — redacted text is deleted from the .docx XML, not visually masked. |
| Where are settings stored? | In the browser's localStorage on each user's own machine. |

## Limitations

- `.docx` only (save `.doc` as `.docx` in Word first).
- The on-screen preview approximates Word's layout; the **exported file** is
  authoritative and keeps the original formatting exactly.
- Chinese personal names without contextual cues are flagged as
  low-confidence suggestions (gold edge) — review them rather than trusting
  them blindly. Contextual confidentiality judgments remain the reviewer's:
  the select-to-redact feature exists precisely for what rules cannot see.
- Text inside images (scans, chops/seals, signatures) is not detected.

## Local development

No build step. Serve the folder with any static server, e.g.
`python3 -m http.server`, and open `http://localhost:8000`.
