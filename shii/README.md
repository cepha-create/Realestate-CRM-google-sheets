# AI Real Estate Document Analyzer + CRM

A Google Sheets CRM for real estate agents, investors and transaction coordinators
with an AI "Analyze Document" feature that reads a Drive PDF inspection report
and fills in an estimate and a draft email.

This repo contains the Google Apps Script (V8) that runs inside the buyer's own
copy of the sheet. Phase 1 ships the AI engine (Settings + AI Document Hub +
Gemini/OpenAI backend). Later phases add the full CRM tabs and contract-date
extraction.

## Layout

| File | Role |
|------|------|
| `Code.gs` | Orchestration (menu entry points, row analysis, locking, time guard) |
| `Config.gs` | Provider names/limits, column headers, severity colors |
| `DriveUrl.gs` | PURE - parse Drive link into a file ID (Node-tested) |
| `Drive.gs` | Apps Script Drive access + validation |
| `Errors.gs` | PURE - map errors to plain-English messages (Node-tested) |
| `Log.gs` | PURE - per-stage timing + execution log (never keys/text) |
| `Prompts.gs` | PURE - two-stage prompt + strict JSON schemas (Node-tested) |
| `Providers.gs` | Gemini + OpenAI calls, stage 1 (PDF) + stage 2 (text), file upload/delete, retry, model list |
| `Setup.gs` | Menu, Setup Wizard, key storage, Test Connection, Repair Setup |
| `Sheet.gs` | Find tabs by marker, header lookup, read/write, formatting, link reading |
| `Validate.gs` | PURE - parse/validate AI JSON, formatters, settings parser (Node-tested) |
| `SelfCheck.gs` | PURE - selfCheck(): config paths + required functions (Node-tested) |
| `Code.gs` | Two-stage orchestration, status/progress + flush, menu actions |
| `Config.gs` | Provider names/limits, column layouts, widths, status strings |
| `appsscript.json` | Manifest with minimal OAuth scopes |
| `tests/` | Local Node unit tests + integration (loads all .gs in Apps Script order) |
| `docs/` | User guide, test plan, listing notes |

## Local development

1. Install Node 18+ and `clasp`:

   ```bash
   npm i -g @google/clasp
   ```

2. Log in:

   ```bash
   clasp login
   ```

3. Put your Apps Script project ID in `.clasp.json`:

   ```json
   {
     "scriptId": "YOUR_SCRIPT_ID_HERE"
   }
   ```

   You can create a new project from the Apps Script dashboard, or link to an
   existing script bound to a Google Sheet.

4. Push the code:

   ```bash
   clasp push -f
   ```

5. Open in the editor:

   ```bash
   clasp open
   ```

   (You may need to grant additional scopes when you first run a function.)

## Local unit tests

Run the pure-logic tests (no Google services needed):

```bash
npm test
```

## How to create the template sheet

1. Create a new Google Sheet in the account you will sell from.
2. Extensions > Apps Script > paste or push the code, save.
3. Reload the sheet; the **Real Estate AI** menu appears.
4. Run **Repair Setup** (menu > Real Estate AI > Repair Setup) to build the
   `AI Document Hub` and `Settings` tabs, attach hidden markers, add sample rows,
   and apply warning-only protection to AI columns.
5. Run **Setup Wizard** to choose a provider and save an API key (your dev key).
6. Test with a real PDF (see `docs/TEST_PLAN.md`).
7. Duplicate the sheet to create the buyer template; clear your dev key before
   shipping if you do not want buyers to use it.

## Security notes

- API keys are stored in `PropertiesService.getUserProperties()` and never in
  cells, error messages, or logs.
- Gemini requests send the key in the `x-goog-api-key` header, never the URL.
- `.clasp.json` and `.clasprc.json` are git-ignored and clasp-ignored.
- Minimal OAuth scopes only (current spreadsheet, Drive read, external requests,
  UI). `PropertiesService` needs no scope - see below.

### OAuth scopes in `appsscript.json`

Every scope listed in `appsscript.json` **must be a real scope**. `PropertiesService`
requires **no** scope (do NOT add `script.properties` — it is not a real scope and
causes an `invalid_scope` error). The current manifest uses exactly these, each
verified against Google's Apps Script reference docs:

| Scope | Why it's needed | Verified in |
|---|---|---|
| `spreadsheets.currentonly` | `SpreadsheetApp` on the bound sheet | SpreadsheetApp reference |
| `drive.readonly` | `DriveApp.getFileById` reads the PDF | DriveApp reference |
| `script.external_request` | `UrlFetchApp` calls Gemini/OpenAI | UrlFetchApp reference |
| `script.container.ui` | `getUi()` menus/dialogs | Dialogs reference |

Before changing any scope, confirm the exact string appears in Google's published
docs (the generic OAuth scopes page only lists REST API scopes, so Apps Script
`script.*` scopes are verified in the Apps Script service references instead).
