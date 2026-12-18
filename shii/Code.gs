// Code.gs
// Orchestration: analyze rows in two stages (stage 1 = PDF analysis, stage 2 =
// text-only next steps), with live status/progress + flush. Every progress text is
// a real step the code performs. Analyze Selected Row runs for ANY selected row
// with a readable PDF link (Status is ignored) and supports multiple rows.
// Analyze All runs only blank/Ready rows. Errors go to the Error Details column;
// output columns are never written on failure.

var REAL_AI = REAL_AI || {};

REAL_AI.Code = (function () {

  function cfg() { return REAL_AI.CONFIG; }
  function ui() { return SpreadsheetApp.getUi(); }
  function ss() { return SpreadsheetApp.getActiveSpreadsheet(); }
  var FIVE_MIN = 5 * 60 * 1000;

  function getHub() {
    var hub = REAL_AI.Sheet.getHub(ss());
    if (!hub) throw REAL_AI.Errors.localError('SETUP_MISSING', 'AI Document Hub tab not found.');
    return hub;
  }

  function nowText() { return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm'); }

  // A status that starts with one of the configured progress prefixes is a run in
  // progress (never a final state).
  function isStuckProgress(status) {
    var s = String(status || '').trim().toLowerCase();
    if (!s) return false;
    var prefixes = cfg().PROGRESS_PREFIXES || [];
    for (var i = 0; i < prefixes.length; i++) {
      if (s.indexOf(String(prefixes[i]).toLowerCase()) === 0) return true;
    }
    return false;
  }

  // A row the Analyze-All scan may pick up: Status blank or Ready AND has a link.
  function isAnalyzable(status) {
    var s = String(status || '').trim().toLowerCase();
    return s === '' || s === 'ready';
  }

  function requiredHeadersMissing(hub) {
    var missing = [];
    for (var i = 0; i < cfg().HUB_HEADERS.length; i++) {
      if (REAL_AI.Sheet.findHeaderColumn(hub, cfg().HUB_HEADERS[i]) === 0) missing.push(cfg().HUB_HEADERS[i]);
    }
    return missing;
  }

  function timeExceeded(startTime) {
    return startTime && (Date.now() - startTime) > (cfg().MAX_RUN_MS - cfg().STOP_BUFFER_MS);
  }

  // ---- Menu: analyze selected row(s) (Status ignored) ----
  function analyzeSelectedRow() {
    var active = SpreadsheetApp.getActiveSheet();
    var hub = getHub();
    if (!active || active.getSheetId() !== hub.getSheetId()) {
      ui().alert('Go to the AI Document Hub tab and select one or more rows to analyze.');
      return;
    }
    var rng = SpreadsheetApp.getActiveRange();
    if (!rng) { ui().alert('Select a row in the AI Document Hub.'); return; }
    var startRow = rng.getRow();
    var endRow = rng.getLastRow();
    if (startRow < 2 && endRow < 2) { ui().alert('Row 1 is the header. Select a data row below it.'); return; }

    var lock = LockService.getDocumentLock();
    if (!lock.tryLock(cfg().LOCK_WAIT_MS)) { ui().alert('This row is already being analyzed (another run is in progress).'); return; }
    try {
      var rowList = [];
      var lastHub = hub.getLastRow();
      for (var r = startRow; r <= endRow; r++) { if (r >= 2 && r <= lastHub) rowList.push(r); }
      if (!rowList.length) { ui().alert('No data rows selected.'); return; }

      // One confirmation if any selected row already has results.
      var resultsRows = rowList.filter(function (rr) { return hasResults(hub, rr); });
      if (resultsRows.length) {
        var ans = ui().alert(
          'Re-run analysis?',
          resultsRows.length + ' selected row(s) already have results. Re-run and replace them?\nYour Property, Client, PDF Link and any user-added columns will not change.',
          ui().ButtonSet.YES_NO);
        if (ans !== ui().Button.YES) {
          rowList = rowList.filter(function (rr) { return !hasResults(hub, rr); });
        }
      }

      var start = Date.now();
      var settings = REAL_AI.Sheet.readSettings(ss());
      var doneCount = 0, skipped = [];
      for (var i = 0; i < rowList.length; i++) {
        var rr = rowList[i];
        if (timeExceeded(start)) { ui().alert('Stopped before the 6-minute limit. Run again to continue.'); break; }
        if (inProgress(hub, rr)) { skipped.push(rr); continue; }
        if (!REAL_AI.Sheet.readPdfLink(hub, rr)) { skipped.push(rr); continue; }
        var res = processRow(hub, rr, settings, start);
        if (res && res.timeout) { ui().alert('Stopped before the 6-minute limit. Run again to continue.'); break; }
        doneCount++;
      }
      var msg = 'Analyzed ' + doneCount + ' of ' + rowList.length + '.';
      if (skipped.length) msg += ' Skipped (in progress or no readable link): row(s) ' + skipped.join(', ') + '.';
      ui().alert(msg);
    } catch (e) {
      ui().alert('Problem: ' + REAL_AI.Errors.mapError(e, readProvider(), { detail: String(e) }).userMessage);
    } finally {
      lock.releaseLock();
    }
  }

  function readProvider() {
    try { return REAL_AI.Sheet.readSettings(ss()).provider; } catch (e) { return 'GEMINI'; }
  }

  function hasResults(hub, row) {
    var m = REAL_AI.Sheet.readRowByHeaders(hub, row);
    if (String(m.status || '').toLowerCase() === 'done') return true;
    return !!(String(m['major defects (with severity)'] || '').trim() || String(m['draft email to client'] || '').trim());
  }

  function inProgress(hub, row) {
    var m = REAL_AI.Sheet.readRowByHeaders(hub, row);
    if (!isStuckProgress(m.status)) return false;
    return isRecentRun(hub, row);
  }

  function isRecentRun(hub, row) {
    var lr = String(REAL_AI.Sheet.readRowByHeaders(hub, row)['last run'] || '');
    var t = parseLastRun(lr);
    return t && (Date.now() - t.getTime()) < FIVE_MIN;
  }

  function parseLastRun(text) {
    var m = String(text || '').match(/(\d{4})-(\d{2})-(\d{2})[ T](\d{1,2}):(\d{2})/);
    if (!m) return null;
    var d = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]), Number(m[4]), Number(m[5]));
    return isNaN(d.getTime()) ? null : d;
  }

  // ---- Menu: analyze all blank/Ready rows (never Done/Error) ----
  function analyzeAllReadyRows() {
    var hub = getHub();
    var lock = LockService.getDocumentLock();
    if (!lock.tryLock(cfg().LOCK_WAIT_MS)) { ui().alert('Another run is in progress. Please wait.'); return; }
    var start = Date.now();
    try {
      resetStuckProcessing(hub);
      var settings = REAL_AI.Sheet.readSettings(ss());
      var lastRow = hub.getLastRow();
      var pending = [];
      for (var row = 2; row <= lastRow; row++) {
        var m = REAL_AI.Sheet.readRowByHeaders(hub, row);
        if (isAnalyzable(m.status) && REAL_AI.Sheet.readPdfLink(hub, row)) pending.push(row);
      }
      var doneCount = 0;
      for (var i = 0; i < pending.length; i++) {
        if (timeExceeded(start)) {
          ui().alert('Analyzed ' + doneCount + ' of ' + pending.length + '. Click again to continue.');
          return;
        }
        processRow(hub, pending[i], settings, start);
        doneCount++;
      }
      if (!pending.length) ui().alert('No analyzable rows. A row needs a PDF link and Status blank or Ready.');
      else ui().alert('Analyzed ' + doneCount + ' of ' + pending.length + '.');
    } catch (e) {
      ui().alert('Problem: ' + REAL_AI.Errors.mapError(e, readProvider(), { detail: String(e) }).userMessage);
    } finally {
      lock.releaseLock();
    }
  }

  function resetStuckProcessing(hub) {
    var lastRow = hub.getLastRow();
    var statusCol = REAL_AI.Sheet.findHeaderColumn(hub, 'Status');
    if (statusCol === 0 || lastRow < 2) return;
    var col = hub.getRange(2, statusCol, lastRow - 1, 1).getValues();
    for (var i = 0; i < col.length; i++) {
      if (isStuckProgress(col[i][0])) hub.getRange(i + 2, statusCol).setValue(cfg().STATUS_READY);
    }
  }

  // Read the stored analysis cells for a row into a compact text summary used by
  // on-demand text-only calls (client email / repair request). No raw JSON is
  // persisted, so we use the formatted display cells already in the Hub.
  function storedAnalysisSummary(hub, row) {
    var cells = REAL_AI.Sheet.readRowByHeaders(hub, row);
    var parts = [
      'Property: ' + String(cells['property address'] || ''),
      'Client: ' + String(cells['client name'] || ''),
      'Defects found: ' + String(cells['defects found'] || ''),
      'Highest severity: ' + String(cells['highest severity'] || ''),
      'Major defects (with severity):',
      String(cells['major defects (with severity)'] || ''),
      'Maintenance items:',
      String(cells['maintenance items'] || ''),
      'Repair range: ' + String(cells['estimated repair range (low / high)'] || ''),
      'Cost notes: ' + String(cells['cost notes'] || ''),
      'Inspection limitations:',
      String(cells['inspection limitations'] || '')
    ];
    return parts.join('\n');
  }

  function storedResultsPresent(hub, row) {
    var cells = REAL_AI.Sheet.readRowByHeaders(hub, row);
    return !!(String(cells['major defects (with severity)'] || '').trim() ||
      String(cells['maintenance items'] || '').trim() ||
      String(cells['estimated repair range (low / high)'] || '').trim());
  }

  // ---- Menu: draft client email for this row (text-only, uses stored results) ----
  function draftEmailForSelectedRow() {
    var active = SpreadsheetApp.getActiveSheet();
    var hub = getHub();
    if (!active || active.getSheetId() !== hub.getSheetId()) { ui().alert('Go to the AI Document Hub tab and select a row.'); return; }
    var row = SpreadsheetApp.getActiveRange().getRow();
    if (row < 2) { ui().alert('Select a data row (not the header).'); return; }
    if (!storedResultsPresent(hub, row)) { ui().alert('No stored analysis in this row. Run Analyze first.'); return; }
    var summary = storedAnalysisSummary(hub, row);

    var lock = LockService.getDocumentLock();
    if (!lock.tryLock(cfg().LOCK_WAIT_MS)) { ui().alert('Another run is in progress.'); return; }
    var rowStart = Date.now();
    try {
      var settings = REAL_AI.Sheet.readSettings(ss());
      var key = REAL_AI.Setup.keyProp();
      if (!key) { ui().alert('No API key saved. Run Setup Wizard.'); return; }
      REAL_AI.Log.reset();
      setStatus(hub, row, cfg().STATUS_DRAFT_EMAIL);
      var prompt = REAL_AI.Prompts.buildEmailOnlyPrompt(settings, summary, settings.customInstructions);
      var text = REAL_AI.Log.timed('Email model call', function () {
        return REAL_AI.Providers.callText(settings.provider, prompt, key);
      });
      var parsed = REAL_AI.Validate.parseJson(text);
      if (!parsed.ok) throw REAL_AI.Errors.localError('BAD_RESPONSE', parsed.error);
      var email = parsed.data && parsed.data.draft_email_to_client;
      if (typeof email !== 'string' || !email.trim()) throw REAL_AI.Errors.localError('BAD_RESPONSE', 'The AI did not return a draft email.');
      REAL_AI.Sheet.writeValueByHeader(hub, row, 'Draft Email to Client', email);
      wrapTextColumns(hub, row);
      finishRow(hub, row, cfg().STATUS_OK, ((Date.now() - rowStart) / 1000).toFixed(1));
      ui().alert('Client email drafted for row ' + row + '.');
    } catch (e) {
      var m = REAL_AI.Errors.mapError(e, readProvider(), { detail: String(e) });
      markRowError(hub, row, m.userMessage, m.detail, ((Date.now() - rowStart) / 1000).toFixed(1));
      ui().alert('Email failed. ' + m.userMessage + (m.detail ? '\nDetails: ' + m.detail : ''));
    } finally {
      lock.releaseLock();
    }
  }

  // ---- Menu: draft a repair request for this row (text-only, uses stored results) ----
  function draftRepairRequestForSelectedRow() {
    var active = SpreadsheetApp.getActiveSheet();
    var hub = getHub();
    if (!active || active.getSheetId() !== hub.getSheetId()) { ui().alert('Go to the AI Document Hub tab and select a row.'); return; }
    var row = SpreadsheetApp.getActiveRange().getRow();
    if (row < 2) { ui().alert('Select a data row (not the header).'); return; }
    if (!storedResultsPresent(hub, row)) { ui().alert('No stored analysis in this row. Run Analyze first.'); return; }
    var summary = storedAnalysisSummary(hub, row);

    var lock = LockService.getDocumentLock();
    if (!lock.tryLock(cfg().LOCK_WAIT_MS)) { ui().alert('Another run is in progress.'); return; }
    var rowStart = Date.now();
    try {
      var settings = REAL_AI.Sheet.readSettings(ss());
      var key = REAL_AI.Setup.keyProp();
      if (!key) { ui().alert('No API key saved. Run Setup Wizard.'); return; }
      REAL_AI.Log.reset();
      setStatus(hub, row, cfg().STATUS_DRAFT_REQUEST);
      var prompt = REAL_AI.Prompts.buildRepairRequestPrompt(settings, summary, settings.customInstructions);
      var text = REAL_AI.Log.timed('Repair request model call', function () {
        return REAL_AI.Providers.callText(settings.provider, prompt, key);
      });
      var parsed = REAL_AI.Validate.parseJson(text);
      if (!parsed.ok) throw REAL_AI.Errors.localError('BAD_RESPONSE', parsed.error);
      var request = parsed.data && parsed.data.draft_repair_request;
      if (typeof request !== 'string' || !request.trim()) throw REAL_AI.Errors.localError('BAD_RESPONSE', 'The AI did not return a draft repair request.');
      REAL_AI.Sheet.writeValueByHeader(hub, row, 'Draft Repair Request', request);
      wrapTextColumns(hub, row);
      finishRow(hub, row, cfg().STATUS_OK, ((Date.now() - rowStart) / 1000).toFixed(1));
      ui().alert('Repair request drafted for row ' + row + '.');
    } catch (e) {
      var m = REAL_AI.Errors.mapError(e, readProvider(), { detail: String(e) });
      markRowError(hub, row, m.userMessage, m.detail, ((Date.now() - rowStart) / 1000).toFixed(1));
      ui().alert('Repair request failed. ' + m.userMessage + (m.detail ? '\nDetails: ' + m.detail : ''));
    } finally {
      lock.releaseLock();
    }
  }

  // ---- Panel helpers: draft by row number, return a message (no modal). ----
  function draftEmailForRowReturn(row) {
    var hub = getHub();
    if (row < 2) return { ok: false, message: 'Select a data row (not the header).' };
    if (!storedResultsPresent(hub, row)) return { ok: false, message: 'No stored analysis in this row. Run Analyze first.' };
    var summary = storedAnalysisSummary(hub, row);
    var lock = LockService.getDocumentLock();
    if (!lock.tryLock(cfg().LOCK_WAIT_MS)) return { ok: false, message: 'Another run is in progress.' };
    var rowStart = Date.now();
    try {
      var settings = REAL_AI.Sheet.readSettings(ss());
      var key = REAL_AI.Setup.keyProp();
      if (!key) return { ok: false, message: 'No API key saved. Run Setup Wizard.' };
      REAL_AI.Log.reset();
      setStatus(hub, row, cfg().STATUS_DRAFT_EMAIL);
      var prompt = REAL_AI.Prompts.buildEmailOnlyPrompt(settings, summary, settings.customInstructions);
      var text = REAL_AI.Log.timed('Email model call', function () {
        return REAL_AI.Providers.callText(settings.provider, prompt, key);
      });
      var parsed = REAL_AI.Validate.parseJson(text);
      if (!parsed.ok) return { ok: false, message: 'The AI response was not valid JSON: ' + parsed.error };
      var email = parsed.data && parsed.data.draft_email_to_client;
      if (typeof email !== 'string' || !email.trim()) return { ok: false, message: 'The AI did not return a draft email.' };
      REAL_AI.Sheet.writeValueByHeader(hub, row, 'Draft Email to Client', email);
      wrapTextColumns(hub, row);
      finishRow(hub, row, cfg().STATUS_OK, ((Date.now() - rowStart) / 1000).toFixed(1));
      return { ok: true, message: 'Client email drafted for row ' + row + ' (' + nowText() + ').' };
    } catch (e) {
      var m = REAL_AI.Errors.mapError(e, readProvider(), { detail: String(e) });
      markRowError(hub, row, m.userMessage, m.detail, ((Date.now() - rowStart) / 1000).toFixed(1));
      return { ok: false, message: m.userMessage };
    } finally {
      lock.releaseLock();
    }
  }

  function draftRepairRequestForRowReturn(row) {
    var hub = getHub();
    if (row < 2) return { ok: false, message: 'Select a data row (not the header).' };
    if (!storedResultsPresent(hub, row)) return { ok: false, message: 'No stored analysis in this row. Run Analyze first.' };
    var summary = storedAnalysisSummary(hub, row);
    var lock = LockService.getDocumentLock();
    if (!lock.tryLock(cfg().LOCK_WAIT_MS)) return { ok: false, message: 'Another run is in progress.' };
    var rowStart = Date.now();
    try {
      var settings = REAL_AI.Sheet.readSettings(ss());
      var key = REAL_AI.Setup.keyProp();
      if (!key) return { ok: false, message: 'No API key saved. Run Setup Wizard.' };
      REAL_AI.Log.reset();
      setStatus(hub, row, cfg().STATUS_DRAFT_REQUEST);
      var prompt = REAL_AI.Prompts.buildRepairRequestPrompt(settings, summary, settings.customInstructions);
      var text = REAL_AI.Log.timed('Repair request model call', function () {
        return REAL_AI.Providers.callText(settings.provider, prompt, key);
      });
      var parsed = REAL_AI.Validate.parseJson(text);
      if (!parsed.ok) return { ok: false, message: 'The AI response was not valid JSON: ' + parsed.error };
      var request = parsed.data && parsed.data.draft_repair_request;
      if (typeof request !== 'string' || !request.trim()) return { ok: false, message: 'The AI did not return a draft repair request.' };
      REAL_AI.Sheet.writeValueByHeader(hub, row, 'Draft Repair Request', request);
      wrapTextColumns(hub, row);
      finishRow(hub, row, cfg().STATUS_OK, ((Date.now() - rowStart) / 1000).toFixed(1));
      return { ok: true, message: 'Repair request drafted for row ' + row + ' (' + nowText() + ').' };
    } catch (e) {
      var m = REAL_AI.Errors.mapError(e, readProvider(), { detail: String(e) });
      markRowError(hub, row, m.userMessage, m.detail, ((Date.now() - rowStart) / 1000).toFixed(1));
      return { ok: false, message: m.userMessage };
    } finally {
      lock.releaseLock();
    }
  }

  // Core: analyze one row. Returns { ok } | { ok, partial } | { timeout } | { ok:false }.
  // Status is NOT checked here - callers decide which rows to process.
  function processRow(hub, row, settings, startTime) {
    if (timeExceeded(startTime)) return { timeout: true };
    var rowStart = Date.now();
    function elapsed() { return ((Date.now() - rowStart) / 1000).toFixed(1); }

    var links = REAL_AI.Files.readLinks(hub, row);
    if (!links.length) {
      markRowError(hub, row, 'Couldn\'t read the link in this cell. Delete it, paste the full link as plain text (Ctrl+Shift+V), and ignore the offer to convert it to a chip. You can paste several links, one per line.', 'NO_LINK', elapsed());
      return { ok: false };
    }

    var missing = requiredHeadersMissing(hub);
    if (missing.length) {
      markRowError(hub, row, 'A required column is missing: ' + missing.join(', ') + '. Run Restore Default Columns.', missing.join(','), elapsed());
      return { ok: false };
    }

    var key = REAL_AI.Setup.keyProp();
    if (!key) { markRowError(hub, row, 'No API key saved. Run Setup Wizard.', 'NO_KEY', elapsed()); return { ok: false }; }

    var providerCfg = cfg().PROVIDERS[settings.provider] || cfg().PROVIDERS.GEMINI;
    REAL_AI.Log.reset();
    // Clear any previous error output at the start of a run.
    REAL_AI.Sheet.writeValueByHeader(hub, row, 'Error Details', '');
    styleErrorDetails(hub, row, false);
    var stage1Saved = false;

    try {
      // Step 1: open the linked file(s) from Drive (checks each link, access,
      // type and size; converts text/docs to a readable form). A single PDF
      // behaves exactly as before.
      setStatus(hub, row, cfg().STATUS_OPENING_PDF);
      var filesResult = REAL_AI.Log.timed('Drive read', function () { return REAL_AI.Files.openFiles(links, providerCfg); });
      if (!filesResult.ok) {
        markRowError(hub, row, filesResult.message, filesResult.detail, elapsed());
        return { ok: false };
      }
      var fileList = filesResult.files;

      // Step 2: the long model call (upload, wait and analysis happen inside it).
      setStatus(hub, row, cfg().STATUS_READING_REPORT);
      var prompt1 = REAL_AI.Prompts.buildStage1Prompt(settings, settings.customInstructions);
      var text1 = REAL_AI.Log.timed('Stage 1 model call', function () {
        if (fileList.length === 1 && fileList[0].kind === 'pdf') {
          return REAL_AI.Providers.callInspection(settings.provider, fileList[0].blob, fileList[0].sizeBytes, prompt1, key);
        }
        return REAL_AI.Providers.callInspectionFiles(settings.provider, fileList, prompt1, key);
      });

      // Step 3: check the response.
      setStatus(hub, row, cfg().STATUS_CHECKING_RESULTS);
      var parsed1 = REAL_AI.Validate.parseJson(text1);
      if (!parsed1.ok) throw REAL_AI.Errors.localError('BAD_RESPONSE', parsed1.error);
      var v1 = REAL_AI.Validate.validateInspection(parsed1.data);
      if (!v1.ok) throw REAL_AI.Errors.localError('BAD_RESPONSE', v1.error);

      // Step 4: write ALL stage-1 cells (incl. the severity cell) before any
      // further status change, so a row is never left with results but a
      // progress status.
      setStatus(hub, row, cfg().STATUS_WRITING_RESULTS);
      writeStage1(hub, row, v1.data, settings);
      stage1Saved = true;
      SpreadsheetApp.flush();

      if (timeExceeded(startTime)) {
        var msg = 'Stopped near the time limit. Analysis saved; use Draft client email / Draft repair request to finish.';
        REAL_AI.Sheet.writeValueByHeader(hub, row, 'Error Details', msg);
        styleErrorDetails(hub, row, true);
        finishRow(hub, row, cfg().STATUS_OK, elapsed(), '(analysis only)');
        return { ok: true, partial: true };
      }

      // Step 5: cheap, optional next-steps call. The client email is NOT part of
      // the default run - it is generated on demand.
      setStatus(hub, row, cfg().STATUS_NEXT_STEPS);
      try {
        var summary = buildStage1Summary(v1.data);
        var promptN = REAL_AI.Prompts.buildNextStepsPrompt(settings, summary, settings.customInstructions);
        var textN = REAL_AI.Log.timed('Next steps model call', function () {
          return REAL_AI.Providers.callText(settings.provider, promptN, key);
        });
        var parsedN = REAL_AI.Validate.parseJson(textN);
        if (parsedN.ok && parsedN.data && Array.isArray(parsedN.data.recommended_next_steps)) {
          REAL_AI.Sheet.writeValueByHeader(hub, row, 'Recommended Next Steps', REAL_AI.Validate.formatSteps(parsedN.data.recommended_next_steps));
          wrapTextColumns(hub, row);
        }
            } catch (e2) {
        // Next steps are optional - never fail the row because of them.
        REAL_AI.Log.print('[run] next steps skipped: ' + String((e2 && e2.message) || e2));
      }

      // Step 6 (additive): fill the buyer's custom fields, if any are configured
      // in Settings. Optional - never fails the row.
      try {
        var CF = REAL_AI.CustomFields;
        if (CF && typeof CF.fillRowCustomFields === 'function' &&
            CF.getCustomFieldDefs().length && !timeExceeded(startTime)) {
          setStatus(hub, row, 'Writing custom fields\u2026');
          var cfRes = REAL_AI.Log.timed('Custom fields model call', function () {
            return CF.fillRowCustomFields(hub, row, settings, key);
          });
          if (!cfRes.ok) {
            REAL_AI.Sheet.writeValueByHeader(hub, row, 'Error Details', 'Custom fields not filled. ' + cfRes.message);
            styleErrorDetails(hub, row, true);
          }
        }
      } catch (e4) {
        REAL_AI.Log.print('[run] custom fields skipped: ' + String((e4 && e4.message) || e4));
        try {
          REAL_AI.Sheet.writeValueByHeader(hub, row, 'Error Details', 'Custom fields not filled. ' + String((e4 && e4.message) || e4));
          styleErrorDetails(hub, row, true);
        } catch (e5) { /* ignore */ }
      }

      finishRow(hub, row, cfg().STATUS_OK, elapsed());
      REAL_AI.Log.print('[run] complete');
      return { ok: true };
    } catch (e) {
      var out = REAL_AI.Errors.mapError(e, settings.provider, { detail: (e && e.detail) ? String(e.detail) : String(e) });
      if (stage1Saved) {
        var msgP = out.userMessage + '\nAnalysis is saved. Retry next steps / client email / repair request on demand.';
        REAL_AI.Sheet.writeValueByHeader(hub, row, 'Error Details', msgP);
        styleErrorDetails(hub, row, true);
        finishRow(hub, row, cfg().STATUS_OK, elapsed(), '(analysis saved)');
        REAL_AI.Log.print('[run] post-stage-1 non-fatal error');
        return { ok: false, partial: true };
      }
      markRowError(hub, row, out.userMessage, out.detail, elapsed());
      REAL_AI.Log.print('[run] stage 1 failed');
      return { ok: false };
    } finally {
      // A failed or timed-out run must never leave a progress status behind.
      try {
        var st = String(REAL_AI.Sheet.readRowByHeaders(hub, row).status || '').trim();
        if (isStuckProgress(st)) {
          var terminal = stage1Saved ? cfg().STATUS_OK : 'Error: see Error Details';
          REAL_AI.Sheet.writeValueByHeader(hub, row, 'Status', terminal);
          styleStatus(hub, row, terminal);
          if (!stage1Saved) {
            REAL_AI.Sheet.writeValueByHeader(hub, row, 'Error Details', 'Run did not complete. Please re-run.');
            styleErrorDetails(hub, row, true);
          }
        }
      } catch (e3) { /* ignore */ }
    }
  }

  function buildStage1Summary(data) {
    return JSON.stringify({
      property_summary: data.property_summary,
      report_states_no_major_defects: data.report_states_no_major_defects,
      major_defects: data.major_defects,
      maintenance_items: data.maintenance_items,
      estimated_repair_total_low: data.estimated_repair_total_low,
      estimated_repair_total_high: data.estimated_repair_total_high,
      cost_is_estimate: data.cost_is_estimate,
      cost_confidence_note: data.cost_confidence_note,
      inspection_limitations: data.inspection_limitations
    });
  }

  // Write a status and flush right away so the user sees each real step as it starts.
  function setStatus(hub, row, status) {
    REAL_AI.Sheet.writeValueByHeader(hub, row, 'Status', status);
    styleStatus(hub, row, status);
    SpreadsheetApp.flush();
  }

  function finishRow(hub, row, status, elapsed, note) {
    REAL_AI.Sheet.writeValueByHeader(hub, row, 'Last Run', nowText() + ' (' + (elapsed || '0.0') + ' s)' + (note ? ' ' + note : ''));
    REAL_AI.Sheet.writeValueByHeader(hub, row, 'Status', status);
    styleStatus(hub, row, status);
    hub.setRowHeight(row, cfg().HUB_DATA_ROW_HEIGHT);
  }

  function markRowError(hub, row, userMessage, detail, elapsed) {
    REAL_AI.Sheet.writeValueByHeader(hub, row, 'Status', 'Error: see Error Details');
    var text = String(userMessage || '');
    if (detail) text += '\n' + String(detail);
    REAL_AI.Sheet.writeValueByHeader(hub, row, 'Error Details', text.slice(0, 2000));
    REAL_AI.Sheet.writeValueByHeader(hub, row, 'Last Run', nowText() + ' (' + (elapsed || '0.0') + ' s)');
    styleStatus(hub, row, 'Error');
    styleErrorDetails(hub, row, true);
    hub.setRowHeight(row, cfg().HUB_DATA_ROW_HEIGHT);
  }

  function writeStage1(hub, row, data, settings) {
    REAL_AI.Sheet.writeValueByHeader(hub, row, 'Defects Found', data.major_defects.length);
    REAL_AI.Sheet.writeValueByHeader(hub, row, 'Major Defects (with severity)', REAL_AI.Validate.formatDefects(data.major_defects));
    REAL_AI.Sheet.writeValueByHeader(hub, row, 'Maintenance Items', REAL_AI.Validate.formatMaintenance(data.maintenance_items));
    REAL_AI.Sheet.writeValueByHeader(hub, row, 'Estimated Repair Range (Low / High)', formatRange(data.estimated_repair_total_low, data.estimated_repair_total_high, settings.currency));
    REAL_AI.Sheet.writeValueByHeader(hub, row, 'Cost Notes', (data.cost_is_estimate ? 'Estimated. ' : '') + data.cost_confidence_note);
    REAL_AI.Sheet.writeValueByHeader(hub, row, 'Inspection Limitations', REAL_AI.Validate.formatLimitations(data.inspection_limitations));
    wrapTextColumns(hub, row);
    colorSeverity(hub, row, data.major_defects);
  }

  // Wrap long-text cells but keep the fixed row height from the design spec.
  // Writing wrapped text makes Sheets auto-grow a row, so the height is reset here.
  function wrapTextColumns(hub, row) {
    var cols = ['Major Defects (with severity)', 'Maintenance Items', 'Cost Notes',
      'Inspection Limitations', 'Recommended Next Steps', 'Draft Repair Request',
      'Draft Email to Client', 'Error Details'];
    for (var i = 0; i < cols.length; i++) {
      var c = REAL_AI.Sheet.findHeaderColumn(hub, cols[i]);
      if (c) {
        hub.getRange(row, c).setWrap(true);
        hub.getRange(row, c).setVerticalAlignment('top');
      }
    }
    hub.setRowHeight(row, cfg().HUB_DATA_ROW_HEIGHT);
  }

  function styleStatus(hub, row, status) {
    var col = REAL_AI.Sheet.findHeaderColumn(hub, 'Status');
    if (col === 0) return;
    var s = String(status).toLowerCase();
    var bg;
    if (s.indexOf('error') === 0) bg = cfg().STATUS_BG_ERROR;
    else if (s.indexOf('done') === 0) bg = cfg().STATUS_BG_DONE;
    else if (s.indexOf('ready') === 0) bg = cfg().STATUS_BG_READY;
    else if (isStuckProgress(status)) bg = cfg().STATUS_BG_PROGRESS;
    else bg = cfg().STATUS_BG_DEFAULT;
    hub.getRange(row, col).setBackground(bg);
    hub.getRange(row, col).setFontColor(cfg().SEVERITY_TEXT);
  }

  function styleErrorDetails(hub, row, hasContent) {
    var col = REAL_AI.Sheet.findHeaderColumn(hub, 'Error Details');
    if (col === 0) return;
    var range = hub.getRange(row, col);
    range.setWrap(true);
    range.setVerticalAlignment('top');
    range.setBackground(hasContent ? cfg().STATUS_BG_ERROR : cfg().STATUS_BG_DEFAULT);
    range.setFontColor(cfg().SEVERITY_TEXT);
  }

  function worstSeverity(defects) {
    var order = { critical: 0, major: 1, moderate: 2, minor: 3 };
    var worst = null;
    for (var i = 0; i < defects.length; i++) {
      var s = String(defects[i].severity || '').toLowerCase();
      if (order[s] !== undefined && (worst === null || order[s] < order[worst])) worst = s;
    }
    return worst;
  }

  function colorSeverity(hub, row, defects) {
    var worst = worstSeverity(defects || []);
    var c = REAL_AI.Sheet.findHeaderColumn(hub, 'Major Defects (with severity)');
    if (c && worst && cfg().SEVERITY_BG[worst]) {
      hub.getRange(row, c).setBackground(cfg().SEVERITY_BG[worst]);
      hub.getRange(row, c).setFontColor(cfg().SEVERITY_TEXT);
    }
    // Severity cell in the 'Highest Severity' column (colors also come from
    // conditional formatting, which survives Repair Setup).
    var cc = REAL_AI.Sheet.findHeaderColumn(hub, 'Highest Severity');
    if (cc) {
      var chip = hub.getRange(row, cc);
      if (worst) {
        chip.setValue(worst.charAt(0).toUpperCase() + worst.slice(1));
        chip.setHorizontalAlignment('center');
        chip.setVerticalAlignment('middle');
        chip.setFontWeight('bold');
        if (cfg().SEVERITY_BG[worst]) {
          chip.setBackground(cfg().SEVERITY_BG[worst]);
          chip.setFontColor(cfg().SEVERITY_TEXT);
        }
      } else {
        chip.setValue('');
      }
    }
  }

  function formatRange(low, high, currency) {
    return formatCurrency(low, currency) + ' - ' + formatCurrency(high, currency);
  }

  function formatCurrency(amount, currency) {
    var code = String(currency || 'USD').toUpperCase().trim();
    var sym = { USD: '$', CAD: 'C$', AUD: 'A$', GBP: '\u00a3', EUR: '\u20ac' };
    var s = sym[code] || (code + ' ');
    var n = Math.round(Number(amount) || 0);
    return s + n.toLocaleString('en-US');
  }

  return {
    analyzeSelectedRow: analyzeSelectedRow,
    analyzeAllReadyRows: analyzeAllReadyRows,
    draftEmailForSelectedRow: draftEmailForSelectedRow,
    draftRepairRequestForSelectedRow: draftRepairRequestForSelectedRow,
    draftEmailForRowReturn: draftEmailForRowReturn,
    draftRepairRequestForRowReturn: draftRepairRequestForRowReturn,
    // Test hook - lets the local suite drive a single row with a fake hub.
    processRow: processRow
  };
})();