# Kancelaria DMS — Apps Script Document Management for Polish Law Firms

A complete Document Management System for law firms, built on Google Workspace
(Sheets + Apps Script + Drive + Gmail Add-on). Manages cases, clients,
deadlines, correspondence, leads (CRM), and Polish Post tracking.

Built and used in production by a Polish attorney (radca prawny) for his own
practice (ktzr.pl).

## Features

- **Case management** — cases, parties, courts, signatures, attorneys
- **Task & deadline tracking** — calendar integration, email reminders
- **Email integration** — Gmail Add-on, automatic email-to-case matching with Gemini AI
- **Document AI** — automatic summarization of Drive documents (Gemini)
- **CRM** — leads, contacts, follow-ups
- **Polish Post tracking** — shipment book with status updates
- **Dashboard** — modern responsive UI in sidebar / web app

## Tech Stack

- Google Apps Script (V8 runtime)
- Google Sheets (as database)
- Google Drive (file storage)
- Gmail API + CardService (add-on)
- Gemini API (document summarization, email matching)
- Bootstrap 5 + Chart.js (UI)

## Setup

1. Create a new Google Sheet — this will be your DMS database.
2. **Extensions → Apps Script** — paste contents of `Code.gs`, `Index.html`,
   and `appsscript.json` (you'll need to enable manifest editing in
   Project Settings).
3. **Project Settings → Script Properties** — add:
   - `GEMINI_API_KEY` — get from https://aistudio.google.com/apikey
   - `CRM_DRIVE_PARENT_ID` — Drive folder ID where lead folders will be created
4. To wire those properties into the code, change in `Code.gs`:
   ```js
   var GEMINI_API_KEY = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
   var CRM_DRIVE_PARENT_ID = PropertiesService.getScriptProperties().getProperty('CRM_DRIVE_PARENT_ID') || '';
   ```
5. **Deploy → New deployment → Web app** (Execute as: User accessing the web app).
6. First run will create all required sheets automatically.
7. Populate the `Prawnicy_DMS` sheet with your team's names and emails (the
   `PRAWNICY` array in code is just a fallback when the sheet is empty).
8. To use as a Gmail Add-on: **Deploy → Test deployments → Install** —
   the add-on icon appears in Gmail's right sidebar.

## Project Structure

```
.
├── Code.gs           # All server-side Apps Script logic (~1050 lines)
├── Index.html        # Single-page UI (Bootstrap 5 + vanilla JS, ~1550 lines)
├── appsscript.json   # Manifest — scopes, add-on config
├── README.md         # This file
├── LICENSE           # Apache 2.0
├── SECURITY.md       # Security policy
└── .gitignore
```

## ⚠️ Disclaimer

This is a personal project shared as-is, with no warranty. It was built for
my own law practice and reflects Polish legal practice conventions
(case numbering, court names, post tracking integration with Poczta Polska, etc.).

**Before using in production:**

- Run your own security audit
- Ensure GDPR compliance for your jurisdiction
- Verify alignment with your professional secrecy obligations
- This is NOT a certified legal software product
- All client data stays in YOUR Google Workspace — nothing leaves it except
  document content sent to Gemini API for summarization (consider whether
  this aligns with your data processing obligations)

## Roadmap

The codebase is feature-complete for my own use. Future direction is moving
toward a separate project: an external Cloud Run service with proactive AI
agents (Gemini + scheduled audits + watcher findings). This repository will
remain as a stable reference implementation of "Workspace-native DMS for a
small law firm."

## Author

Adam Piotrowski — radca prawny, [ktzr.pl](https://ktzr.pl)

Contact: a.piotrowski@ktzr.pl

## License

Apache License 2.0 — see [LICENSE](LICENSE).
