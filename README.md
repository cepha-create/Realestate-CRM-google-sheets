# AI Real Estate Document Analyzer + CRM

A Google Sheets template for real estate agents, investors and transaction coordinators. It combines a full CRM with an AI feature that reads a home inspection report (or other documents) from Google Drive and fills in a summary, the major defects, a repair cost range and a draft client email.

Everything runs as Google Apps Script inside the user's own copy of the sheet. There is no separate server, and no data is sent to the author. Documents go only to the AI provider the user chooses.

## Features

### AI Document Hub
- **Analyze a document.** Link a file from Google Drive, then choose **Analyze Selected Row** or **Analyze All Ready Rows**. A cell can hold several links, one per line, and each can be a PDF, text or CSV file, Google Doc, or Word document (Word is converted on a best-effort basis).
- **Two-stage analysis with live progress.** Stage 1 returns a summary, defects with severity, routine maintenance, limitations and a low and high repair estimate. Stage 2 drafts the client email. If the email step fails, the stage-1 results are kept and you can retry just the email.
- **Follow-up actions.** View a formatted report in a sidebar, draft a client email, draft a repair request, or fill custom fields. Custom fields are columns you name in Settings, and the AI fills them from the stored analysis.
- **Plain-English errors.** The Status cell stays short and the Error Details column explains what went wrong and what to do next.

### Real estate CRM
- **Tabs:** Dashboard, Contacts, Follow-ups, Communication Log, Showings & Open Houses, Properties & Deals, Transactions & Deadlines, Referrals and Vendors.
- **Buyer and Seller Onboarding checklists** with 12 tasks each and a progress bar, plus a **Calendar** and **Insights** charts.
- **Linked dropdowns.** A hidden `_Lists` tab feeds contact, property and vendor dropdowns. Dashboard rates appear only once there is enough data to mean something.
- **Safe to re-run.** Setup never overwrites rows you have entered, and tabs are found by hidden markers, so you can rename them.

### AI extras
- **Extract contract deadlines.** The AI only reads dates from the contract. The script works out relative dates, such as "10 days after acceptance", itself.
- **Draft follow-up message** in a sidebar.
- **Today's brief**, a Today tab with a daily brief.

## Requirements

- A Google account with Google Sheets and Drive
- An API key for **Gemini** (Google AI Studio) or **OpenAI**. The user brings their own key.

## Getting started (for users)

1. Make a copy of the template sheet in your own Google Drive.
2. Open **Extensions → Apps Script**, then reload the sheet. A **Real Estate AI** menu appears.
3. Run **Repair Setup**. It creates the `AI Document Hub` and `Settings` tabs, adds sample rows and applies formatting.
4. Run **Setup Wizard**. Choose a provider, enter your name, region and currency, and paste your API key.
5. The first time you use a menu item, Google shows an "app isn't verified" screen. This is normal for custom scripts. Click **Advanced → Go to (project name) → Allow**.
6. Upload your PDF to Drive, share it so the sheet can read it, and paste the link into the **PDF Link** cell as plain text. Select the row and run **Analyze Selected Row**.
7. Run **Create CRM tabs** to add the CRM.

Other menu items: Test Connection, Test File Access, Restore Default Columns, Refresh Formatting, Run Self Check and Clear Saved Key. The full walkthrough and troubleshooting are in [`shii/docs/USER_GUIDE.md`](shii/docs/USER_GUIDE.md).

## Development

The Apps Script source is in [`shii/`](shii/).

```bash
npm i -g @google/clasp
clasp login
cd shii
# create .clasp.json with your own Apps Script project ID:
#   { "scriptId": "YOUR_SCRIPT_ID_HERE" }
clasp push -f
clasp open
```

`.clasp.json` and `.clasprc.json` are git-ignored. Never commit them.

### Tests

The pure-logic modules run in Node with no Google services or API key:

```bash
cd shii
npm test
```

The tests cover Drive link parsing, prompts and schemas, response validation, error mapping, CRM layout, multi-file handling, named ranges and report parsing. An integration test loads every `.gs` file in Apps Script order and checks for duplicate globals. Tests that need a real key and a live sheet are listed in [`shii/docs/TEST_PLAN.md`](shii/docs/TEST_PLAN.md).

## Project structure

| File | Role |
|---|---|
| `Code.gs` | Orchestration: menu actions, row analysis, locking, time guard |
| `Config.gs` | Providers and limits, column layouts, status strings, colours |
| `Setup.gs` | Menu, Setup Wizard, key storage, Test Connection, Repair Setup |
| `Providers.gs` | Gemini and OpenAI calls, file upload, retry |
| `Prompts.gs`, `PromptsAi.gs` | Prompts and JSON schemas for analysis, deadlines and messages |
| `Validate.gs` | Validates AI JSON and parses settings |
| `Errors.gs` | Maps errors to plain-English messages |
| `Log.gs` | Per-stage timing log (never logs keys or document text) |
| `DriveUrl.gs`, `Drive.gs`, `Files.gs` | Link parsing, Drive access, multi-file support |
| `Sheet.gs`, `polish.gs` | Tab lookup, reading and writing, formatting |
| `Crm.gs`, `CrmExtras.gs` | CRM tabs, onboarding checklists, calendar, insights |
| `AiExtras.gs` | Contract deadlines, follow-up message, Today's brief |
| `CustomFields.gs`, `Report.gs` | Custom AI fields and the report sidebar |
| `SelfCheck.gs` | Checks that configuration and required functions are present |
| `ReportPanel.html`, `FollowUpPanel.html` | Sidebar interfaces |
| `appsscript.json` | Manifest with minimal OAuth scopes |
| `tests/`, `docs/` | Node tests, user guide, test plan, listing notes |

## Security and privacy

- API keys are stored in the user's own script properties (`PropertiesService.getUserProperties()`), never in cells, error messages or logs.
- Gemini requests send the key in a header, never in the URL.
- Minimal OAuth scopes: the current spreadsheet, read-only Drive access, external requests and the UI.
- Documents are sent to the selected AI provider. Free tiers may use submitted data to improve their products, so use a paid key for confidential documents.

## Limitations

- AI output can be wrong and should be checked. Repair estimates are estimates only, not an inspection, an engineering opinion or a professional repair quote.
- The script runs inside Google's Apps Script limits. A run stops before the six-minute limit, so very large batches may need more than one run.
- Provider free tiers, pricing and model names change over time. Models are configured in `Config.gs`.

## License

Released under the [MIT License](LICENSE).
