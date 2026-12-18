# Test Plan - Phase 1 (AI Engine, current)

[AUTO] = covered by the local Node tests in `tests/`. [MANUAL] = needs a real
provider key and a live sheet + PDF.

## Local automated tests (no key needed)
- [AUTO] Drive URL parsing (`tests/parseDriveUrl.test.js`).
- [AUTO] Two-stage prompt/schema quality + custom-instruction cap
  (`tests/prompts.test.js`).
- [AUTO] Stage-1/stage-2 validation, safety-ranking, no-major-defects kept minor,
  duplicate-label Settings parser, page-reference normalization
  (`tests/validate.test.js`).
- [AUTO] Error mapping incl. rate-limit differences + key redaction
  (`tests/errors.test.js`).
- [AUTO] Integration: all `.gs` load in Apps Script order; no duplicate globals;
  no load-time CONFIG capture; no global named `AI`/`GEMINI`; link reading
  (plain text + hyperlink runs); selfCheck passes (`tests/integration.test.js`).
- [AUTO] Error display rules: stage-1 failure (outputs untouched, Status =
  "Error: see Error Details"), stage-2 failure (stage-1 kept), error cleared on
  re-run, new error replaces old (`tests/code-behavior.test.js`).

## Manual tests with a real key (Ottawa 14-page report used)

### Analyze Selected Row (Status ignored)
- [MANUAL] Analyze a blank row, a Done row (confirmation shown, re-run only
  overwrites output columns, never Address/Client/PDF/user columns), and an
  Error row. Analyze Selected works for all of them.
- [MANUAL] Select several rows at once: analyze each in order, skip rows with no
  link, list skipped rows at the end, respect the 6-minute limit.
- [MANUAL] Analyze on the wrong tab / header row / empty row: friendly guidance
  saying exactly what to do.
- [MANUAL] While a row is being analyzed, a second Analyze is refused ("already
  being analyzed"); a stale Processing (>5 min) is re-runnable.
- [MANUAL] Analyze All Ready Rows processes only blank/Ready + link; never Done;
  Error rows must be re-run via Analyze Selected Row.

### Link handling
- [MANUAL] Plain-text Drive link works.
- [MANUAL] Hyperlink (a word linked with Ctrl+K to the Drive URL) works.
- [MANUAL] A smart chip in the PDF Link cell: the script shows the plain-English
  message - delete the chip, paste the full link as plain text (Ctrl+Shift+V).
- [MANUAL] Google Doc / non-PDF link -> message explains how to convert to PDF.
- [MANUAL] Inaccessible file (wrong account / sharing) -> friendly message.
- [MANUAL] PDF Link header note appears ("Paste the full link as plain text...").

### Formatting
- [MANUAL] Severity cells use the soft palette with dark text.
- [MANUAL] Rows are ~120px, long text clipped, TOP alignment on every column.
- [MANUAL] Page references show as plain page numbers ("(p. 9)"), not section
  names. Headers are wide enough and wrap.
- [MANUAL] Estimated Repair Range shows `<symbol>Low - <symbol>High` using the
  wizard currency (e.g. C$ CAD for Ottawa).
- [MANUAL] Banding + tab colors + Settings column A wide + readable privacy note.
- [MANUAL] Setup Wizard asks for region and currency; they drive the prompt and
  the cost cells.

### Error display
- [MANUAL] On a row failure, Status shows `Error: see Error Details`; the full
  plain-English message + next step and the technical line are in Error Details.
- [MANUAL] Output columns are not written on failure (old results stay until new
  ones are ready). Error Details is cleared when a run starts/succeeds.
- [MANUAL] Stage-2 failure -> `Done (email failed, see Error Details)` with the
  reason + "use Draft email for this row" in Error Details.
- [MANUAL] 6-minute timeout: not-started rows stay Ready, no error; the dialog
  says "Analyzed N of M. Click again to continue."

### PDF types / keys / resilience / structure
- [MANUAL] Text PDF short/long, scanned PDF, oversized PDF (>30 MB error,
  5-30 MB upload), both Gemini + OpenAI, invalid/missing/rate-limited key.
- [MANUAL] Double-click / run-all concurrency; crash -> stuck progress resets.
- [MANUAL] Column insert/reorder/rename; deleted column -> Restore Default
  Columns; renamed/deleted tabs -> Repair Setup.
- [MANUAL] API key never appears in cells, messages, or logs.