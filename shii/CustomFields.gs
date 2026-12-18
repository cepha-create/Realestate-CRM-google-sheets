// CustomFields.gs
// OPTION B (additive, on-demand): lets a buyer ask the AI for custom fields and
// fill them into their own extra columns on the AI Document Hub. The user names
// the fields (Settings -> a row labelled "Custom Fields", comma-separated), and
// a menu action runs one small text-only AI call against the stored analysis to
// fill those columns. Runs only when the buyer clicks the menu - it never changes
// the default analyze flow, and it never modifies any tab's layout or formatting.
//
// Fully additive: does not edit processRow, Prompts, Validate, Sheet, Config or
// any existing function. Custom fields are written into columns looked up by
// header name (created if missing), so user columns/formatting stay intact.

var REAL_AI = REAL_AI || {};

REAL_AI.CustomFields = (function () {

  function cfg() { return REAL_AI.CONFIG; }
  function ui() { return SpreadsheetApp.getUi(); }
  function ss() { return SpreadsheetApp.getActiveSpreadsheet(); }

  // Default list used when Settings has no "Custom Fields" row. Edit here or add
  // a Settings row labelled "Custom Fields" with a comma-separated list.
  var DEFAULT_CUSTOM_FIELDS = [];

  // Built-in Hub columns whose formatting is copied onto new custom columns.
  // The first one found (and not the target column itself) is used.
  var STYLE_SOURCE_HEADERS = ['Error Details', 'Cost Notes', 'Inspection Limitations'];

  function norm(v) { return String(v || '').trim().toLowerCase(); }

  // Read the buyer's custom-field names: a "Custom Fields" row in Settings
  // (label in column B, values in column C) takes priority; otherwise fall back
  // to DEFAULT_CUSTOM_FIELDS. Values may be separated by commas, semicolons or
  // new lines. Read-only - never writes.
  function getCustomFieldDefs(ssx) {
    var list = [];
    try {
      var settings = REAL_AI.Sheet.getSettings(ssx || ss());
      if (settings) {
        var lastRow = settings.getLastRow();
        for (var r = 1; r <= lastRow; r++) {
          var label = norm(settings.getRange(r, 2).getValue());
          // Accept "Custom Fields", "Custom Fields:", "Custom Fields ,", etc.
          if (label === 'custom fields' || label.indexOf('custom field') === 0) {
            String(settings.getRange(r, 3).getValue() || '').split(/[\n;,]+/).forEach(function (part) {
              var p = String(part || '').trim();
              if (p) list.push(p);
            });
            break;
          }
        }
      }
    } catch (e) { /* fall through to default */ }
    if (!list.length) {
      (DEFAULT_CUSTOM_FIELDS || []).forEach(function (f) { if (norm(f)) list.push(f); });
    }
    var seen = {};
    return list.filter(function (f) {
      var k = norm(f);
      if (!k || seen[k]) return false;
      seen[k] = true;
      return true;
    });
  }

  // Build the custom-fields prompt + strict schema for a single text-only call.
  function buildCustomFieldsPrompt(settings, defs, summary) {
    var props = {};
    var required = [];
    defs.forEach(function (f) {
      props[f] = { type: 'string', description: 'Relevant info about "' + f + '" from the report, using the report wording.' };
      required.push(f);
    });
    var schema = {
      type: 'object',
      additionalProperties: false,
      properties: {
        custom_fields: {
          type: 'object',
          additionalProperties: false,
          properties: props,
          required: required
        }
      },
      required: ['custom_fields']
    };
    var lines = [
      'You are an expert real estate transaction coordinator.',
      'Using the inspection analysis below, for each requested custom field provide the relevant information from the report.',
      'Rules:',
      '- Use the report wording. Do not invent information that is not in the document.',
      '- If the report does not state something, write exactly: "not stated in the report".',
      '- Return ONLY valid JSON matching the provided schema, with a custom_fields object keyed by the exact field names.',
      'Custom fields: ' + defs.join(', '),
      '--- INSPECTION ANALYSIS ---',
      String(summary || ''),
      '--- END ANALYSIS ---'
    ];
    return { system: 'Return ONLY valid JSON matching the provided schema.', user: lines.join('\n'), schema: schema };
  }

  // Compact summary of the stored analysis for the prompt (built from row cells).
  function buildSummary(hub, row) {
    var cells = REAL_AI.Sheet.readRowByHeaders(hub, row);
    return [
      'Property: ' + String(cells['property address'] || ''),
      'Client: ' + String(cells['client name'] || ''),
      'Defects found: ' + String(cells['defects found'] || ''),
      'Major defects (with severity):',
      String(cells['major defects (with severity)'] || ''),
      'Maintenance items:',
      String(cells['maintenance items'] || ''),
      'Repair range: ' + String(cells['estimated repair range (low / high)'] || ''),
      'Cost notes: ' + String(cells['cost notes'] || ''),
      'Inspection limitations:',
      String(cells['inspection limitations'] || '')
    ].join('\n');
  }

  // Find (or create) a Hub column by header name. New (or existing) custom-field
  // columns are formatted to match the rest of the Hub (header style, font,
  // width, banding, alignment, clipped wrap) so everything looks uniform.
  function findOrCreateColumn(hub, headerName) {
    var col = REAL_AI.Sheet.findHeaderColumn(hub, headerName);
    if (!col) {
      col = hub.getLastColumn() + 1;
      // Make sure the sheet actually has room for the new column.
      var maxCols = hub.getMaxColumns();
      if (col > maxCols) hub.insertColumnsAfter(maxCols, col - maxCols);
      hub.getRange(1, col).setValue(headerName);
    }
    formatColumn(hub, col);
    return col;
  }

  // Pick a built-in Hub column to copy formatting from (never the target itself).
  function findStyleSourceColumn(hub, targetCol) {
    for (var i = 0; i < STYLE_SOURCE_HEADERS.length; i++) {
      var c = REAL_AI.Sheet.findHeaderColumn(hub, STYLE_SOURCE_HEADERS[i]);
      if (c && c !== targetCol) return c;
    }
    return 0;
  }

  // Format a custom column so it matches the Hub.
  // 1) Preferred: copy the formatting of a built-in column (header style, font,
  //    banding, alignment, wrap). This always matches the Hub exactly.
  // 2) Fallback: build the style from Config constants (clamped to the real
  //    sheet size so it can never run past the last row).
  // Failures are logged (Apps Script -> Executions) instead of silently ignored.
  function formatColumn(hub, col) {
    var maxRows = hub.getMaxRows();

    try {
      var src = findStyleSourceColumn(hub, col);
      if (src) {
        hub.getRange(1, src, maxRows, 1).copyTo(
          hub.getRange(1, col, maxRows, 1),
          SpreadsheetApp.CopyPasteType.PASTE_FORMAT,
          false
        );
        hub.setColumnWidth(col, 200);
        return;
      }
    } catch (e) {
      Logger.log('CustomFields.formatColumn (copy format) failed: ' + e);
    }

    try {
      var D = cfg().SETT_DESIGN;
      var font = cfg().FONT_FAMILY;

      // Header: match the Hub header styling.
      var header = hub.getRange(1, col);
      header.setBackground(cfg().HEADER_BG).setFontColor(cfg().HEADER_TEXT)
        .setFontWeight('bold').setFontSize(11).setWrap(true).setVerticalAlignment('middle');
      if (font) header.setFontFamily(font);
      hub.setColumnWidth(col, 200);

      // Data cells: only format rows that exist.
      var dataRows = Math.max(1, Math.min(cfg().MAX_FORMAT_ROWS, maxRows - 1));
      var data = hub.getRange(2, col, dataRows, 1);
      data.setVerticalAlignment('top');
      data.setFontColor(D.body);
      if (font) data.setFontFamily(font);
      if (cfg().HUB_WRAP_STRATEGY === 'CLIP') {
        try { data.setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP); } catch (e1) { data.setWrap(false); }
      } else {
        data.setWrap(true);
      }
      // Banding to match the even/odd rows.
      var bg = [];
      for (var r = 1; r <= dataRows; r++) bg.push([(r % 2 === 1) ? cfg().BANDING_ODD : cfg().BANDING_EVEN]);
      data.setBackgrounds(bg);
    } catch (e2) {
      Logger.log('CustomFields.formatColumn (manual format) failed: ' + e2);
    }
  }

  // Run the custom-field fill for a row. Returns { ok, message, filled }.
  function fillRowCustomFields(hub, row, settings, key) {
    var defs = getCustomFieldDefs();
    if (!defs.length) return { ok: false, message: 'No custom fields configured. In the Settings tab, fill the "Custom Fields" row (label in column B, value in column C) with a comma-separated list, e.g. Roof Age, HVAC Condition.' };
    if (row < 2) return { ok: false, message: 'Select a data row (not the header).' };

    var summary = buildSummary(hub, row);
    var prompt = buildCustomFieldsPrompt(settings, defs, summary);
    var text = REAL_AI.Providers.callText(settings.provider, prompt, key);
    var parsed = REAL_AI.Validate.parseJson(text);
    if (!parsed.ok) return { ok: false, message: 'The AI response was not valid JSON: ' + parsed.error };
    var cf = parsed.data && parsed.data.custom_fields;
    if (!cf || typeof cf !== 'object') return { ok: false, message: 'The AI did not return a custom_fields object.' };

    var byNorm = {};
    Object.keys(cf).forEach(function (k) { byNorm[norm(k)] = cf[k]; });
    var filled = 0;
    defs.forEach(function (f) {
      var val = (byNorm[norm(f)] !== undefined) ? byNorm[norm(f)] : 'not stated in the report';
      val = String(val === undefined || val === null ? '' : val).trim();
      if (val.length > 1000) val = val.slice(0, 1000);
      var col = findOrCreateColumn(hub, f);
      var cell = hub.getRange(row, col);
      cell.setValue(val);
      try { cell.setVerticalAlignment('top'); } catch (e) {}
      filled++;
    });
    return { ok: true, message: 'Custom fields filled for row ' + row + ' (' + filled + ').', filled: filled };
  }

  // Show live progress on the row (like the normal inspection status) so the
  // user can see the AI is working during the long model call.
  function showRowProgress(hub, row, defsLabel) {
    try {
      REAL_AI.Sheet.writeValueByHeader(hub, row, 'Status', 'Filling ' + defsLabel + '\u2026');
      var col = REAL_AI.Sheet.findHeaderColumn(hub, 'Status');
      if (col) { hub.getRange(row, col).setBackground('#FFF3C4'); hub.getRange(row, col).setFontColor(cfg().SEVERITY_TEXT); }
      SpreadsheetApp.flush();
    } catch (e) {}
  }

  function restoreRowStatus(hub, row, status) {
    try {
      REAL_AI.Sheet.writeValueByHeader(hub, row, 'Status', status || 'Done');
      var col = REAL_AI.Sheet.findHeaderColumn(hub, 'Status');
      if (col) { hub.getRange(row, col).setBackground('#FFFFFF'); hub.getRange(row, col).setFontColor(cfg().SEVERITY_TEXT); }
      SpreadsheetApp.flush();
    } catch (e) {}
  }

  // Menu action: validate selection, then fill custom fields for the selected row.
  function fillCustomFieldsForSelectedRow() {
    var active = SpreadsheetApp.getActiveSheet();
    var hub = REAL_AI.Sheet.getHub(ss());
    if (!hub) { ui().alert('AI Document Hub tab not found. Run Repair Setup.'); return; }
    if (!active || active.getSheetId() !== hub.getSheetId()) { ui().alert('Go to the AI Document Hub tab and select a row.'); return; }
    var row = SpreadsheetApp.getActiveRange().getRow();
    if (row < 2) { ui().alert('Select a data row (not the header).'); return; }

    var defs = getCustomFieldDefs();
    if (!defs.length) { ui().alert('No custom fields configured. In the Settings tab, fill the "Custom Fields" row (label in column B, value in column C) with a comma-separated list, e.g. Roof Age, HVAC Condition.'); return; }
    var defsLabel = defs.join(', ');

    var settings = REAL_AI.Sheet.readSettings(ss());
    var key = REAL_AI.Setup.keyProp();
    if (!key) { ui().alert('No API key saved. Run Setup Wizard.'); return; }

    var lock = LockService.getDocumentLock();
    if (!lock.tryLock(cfg().LOCK_WAIT_MS)) { ui().alert('Another run is in progress.'); return; }
    var prevStatus = '';
    try { prevStatus = String(REAL_AI.Sheet.readRowByHeaders(hub, row).status || ''); } catch (e) {}
    try {
      showRowProgress(hub, row, defsLabel);
      try { SpreadsheetApp.getActiveSpreadsheet().toast('Filling custom fields: ' + defsLabel + '\u2026', 'Real Estate AI', 30); } catch (e2) {}
      var res = fillRowCustomFields(hub, row, settings, key);
      ui().alert(res.ok ? res.message : ('Custom fields not filled. ' + res.message));
    } catch (e) {
      var m = REAL_AI.Errors.mapError(e, settings.provider, { detail: String(e) });
      ui().alert('Custom fields failed. ' + m.userMessage + (m.detail ? '\nDetails: ' + m.detail : ''));
    } finally {
      restoreRowStatus(hub, row, prevStatus);
      lock.releaseLock();
    }
  }

  return {
    getCustomFieldDefs: getCustomFieldDefs,
    buildCustomFieldsPrompt: buildCustomFieldsPrompt,
    fillRowCustomFields: fillRowCustomFields,
    fillCustomFieldsForSelectedRow: fillCustomFieldsForSelectedRow,
    norm: norm
  };
})();

// --- Top-level entry point (menu) ---
function realAiFillCustomFields() { REAL_AI.CustomFields.fillCustomFieldsForSelectedRow(); }