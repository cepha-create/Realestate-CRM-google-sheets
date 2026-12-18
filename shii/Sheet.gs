// Sheet.gs
// Apps Script work with the spreadsheet: locate the Hub/Settings tabs by marker,
// look up columns by header name, read/write rows, format results, restore
// default columns, and seed sample data. Column letters are never hardcoded.

var REAL_AI = REAL_AI || {};

REAL_AI.Sheet = (function () {

  function cfg() { return REAL_AI.CONFIG; }

  // Dropdown lists on the Settings tab: one option per cell, this many cells per
  // list (extra empty cells are spare room for new options).
  var LIST_ROWS = 12;

  // Named ranges created for the Settings values and lists. Formulas and dropdowns
  // elsewhere in the workbook point at these names, so a change on the Settings tab
  // applies everywhere without rebuilding any tab.
  var NAMES = {
    commissionRate: 'SettingsCommissionRate',
    currency: 'SettingsCurrency',
    overdueDays: 'SettingsOverdueDays',
    lists: {
      'deal stage': 'ListDealStage',
      'contact type': 'ListContactType',
      'lead source': 'ListLeadSource',
      'status': 'ListStatus',
      'lead temperature': 'ListLeadTemperature',
      'currency options': 'ListCurrencyOptions'
    }
  };

  function normalizeHeader(v) {
    return String(v).trim().toLowerCase();
  }

  // Find a sheet by its developer-metadata marker, falling back to title.
  function findSheet(ss, markerKey, fallbackTitle) {
    var metas = ss.getDeveloperMetadata();
    for (var i = 0; i < metas.length; i++) {
      var m = metas[i];
      if (m.getKey() === markerKey) {
        var loc = m.getLocation();
        if (loc && loc.getSheet) {
          var s = loc.getSheet();
          if (s) return s;
        }
      }
    }
    return ss.getSheetByName(fallbackTitle) || null;
  }

  // Attach the marker to a sheet (replacing any existing one on it).
  function tagSheet(sheet, markerKey, value) {
    var metas = sheet.getDeveloperMetadata();
    for (var i = 0; i < metas.length; i++) {
      var m = metas[i];
      if (m.getKey() === markerKey) { m.remove(); }
    }
    sheet.addDeveloperMetadata(markerKey, value || sheet.getSheetId().toString());
  }

  // Single shared lookup for the AI Document Hub used by analyze, repair setup,
  // restore columns, etc. Returns the Hub sheet or null if missing.
  function getHub(ss) {
    return findSheet(ss, cfg().METADATA_HUB_KEY, cfg().HUB_FALLBACK_TITLE);
  }

  // Single shared lookup for the Settings tab (same purpose as getHub).
  function getSettings(ss) {
    return findSheet(ss, cfg().METADATA_SETTINGS_KEY, cfg().SETTINGS_FALLBACK_TITLE);
  }

  // Apply the single product font to a whole sheet. Silently ignored if the
  // font is unavailable.
  function applyFont(sheet) {
    try {
      sheet.getRange(1, 1, sheet.getMaxRows(), sheet.getMaxColumns())
        .setFontFamily(cfg().FONT_FAMILY);
    } catch (e) { /* font unavailable - ignore */ }
  }

  // Read the PDF link from a row. Drive links are often inserted as Google
  // "smart chips" or rich-text hyperlinks; getValues() returns only the label.
  // So read the rich-text value, scan every run for a link URL, and only fall
  // back to the plain cell value if no URL is found.
  function readPdfLink(sheet, row) {
    var col = findHeaderColumn(sheet, 'PDF Link (Google Drive)');
    if (col === 0) return '';
    var range = sheet.getRange(row, col);
    try {
      var rich = range.getRichTextValue();
      if (rich) {
        // Whole-cell link:
        var whole = rich.getLinkUrl && rich.getLinkUrl();
        if (whole) return String(whole).trim();
        // Per-run links:
        var runs = rich.getRuns && rich.getRuns();
        if (runs) {
          for (var i = 0; i < runs.length; i++) {
            var u = runs[i].getLinkUrl && runs[i].getLinkUrl();
            if (u) return String(u).trim();
          }
        }
      }
    } catch (e) { /* some cells are plain text; fall through */ }
    var v = range.getValue();
    return String(v || '').trim();
  }

  // 1-based column index for a header on a sheet, or 0 if missing.
  function findHeaderColumn(sheet, headerName) {
    var lastCol = sheet.getLastColumn();
    if (lastCol < 1) return 0;
    var row1 = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
    var target = normalizeHeader(headerName);
    for (var i = 0; i < row1.length; i++) {
      if (normalizeHeader(row1[i]) === target) return i + 1;
    }
    return 0;
  }

  // Ensure every header exists; add any missing ones at the end.
  function ensureHeaders(sheet, headers) {
    var lastCol = sheet.getLastColumn();
    var row1 = (lastCol >= 1) ? sheet.getRange(1, 1, 1, lastCol).getValues()[0] : [];
    var existing = {};
    for (var i = 0; i < row1.length; i++) existing[normalizeHeader(row1[i])] = i + 1;
    var added = [];
    for (var j = 0; j < headers.length; j++) {
      if (!existing[normalizeHeader(headers[j])]) {
        sheet.getRange(1, lastCol + added.length + 1).setValue(headers[j]);
        added.push(headers[j]);
      }
    }
    return added;
  }

  // Read the whole row into a map of headerName -> value.
  function readRowByHeaders(sheet, row) {
    var lastCol = sheet.getLastColumn();
    if (lastCol < 1) return {};
    var row1 = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
    var vals = sheet.getRange(row, 1, 1, lastCol).getValues()[0];
    var map = {};
    for (var i = 0; i < row1.length; i++) map[normalizeHeader(row1[i])] = vals[i];
    return map;
  }

  function writeValueByHeader(sheet, row, headerName, value) {
    var col = findHeaderColumn(sheet, headerName);
    if (col === 0) throw REAL_AI.Errors.localError('BAD_RESPONSE', 'Missing header: ' + headerName);
    sheet.getRange(row, col).setValue(value);
    // Keep AI-written rows looking polished (see Polish.gs).
    if (normalizeHeader(headerName) === 'status') {
      try {
        if (/^done/i.test(String(value))) polishHubRow(sheet, row);
        else polishHubRowLight_(sheet, row);
      } catch (e) { /* styling must never break an analysis run */ }
    }
  }

  // Read the Settings tab into an object. New layout: labels in column B, values
  // in column C (help in D). The pure map parser stops at the "Dropdown options"
  // band so list headers can't override real settings.
  function readSettings(ss) {
    var sheet = getSettings(ss);
    var out = { provider: 'GEMINI', userName: '', businessName: '', commissionRate: '2.5', currency: 'USD', region: '', customInstructions: '', thresholdDays: 14, model: '' };
    if (!sheet) return out;
    var lastRow = sheet.getLastRow();
    if (lastRow < 1) return out;
    var rows = [];
    for (var r = 1; r <= lastRow; r++) {
      rows.push([sheet.getRange(r, 2).getValue(), sheet.getRange(r, 3).getValue()]);
    }
    var map = REAL_AI.Validate.buildSettingsMap(rows);
    var u = function (k) { return String(map[k] !== undefined ? map[k] : ''); };
    out.provider = (u('ai provider') || u('provider') || 'GEMINI').toUpperCase();
    out.userName = u('user name');
    out.businessName = u('brokerage or business name');
    out.commissionRate = u('default commission rate (%)') || '2.5';
    out.currency = u('currency') || 'USD';
    out.region = u('region / location') || u('region/location');
    // customInstructions intentionally removed (replaced by Custom Fields).
    out.thresholdDays = Number(u('follow-up overdue threshold (days)')) || 14;
    out.model = u('model');
    return out;
  }

  // Labels (normalized) that are structural, not user setting values. These are
  // skipped when recovering existing values before a rebuild.
  var SETTINGS_CAPTURE_SKIP = {
    'settings': 1, 'your profile': 1, 'ai connection': 1, 'defaults': 1,
    'dropdown options': 1, 'privacy and usage': 1, 'field': 1, 'value': 1,
    'deal stage': 1, 'contact type': 1, 'lead source': 1, 'lead temperature': 1, 'currency options': 1
  };

  // Read existing user-entered values from the Settings sheet so a rebuild never
  // loses them. Handles both the new layout (label in B, value in C) and the old
  // Field/Value layout (label in A, value in B). Returns label -> value by
  // normalized label. Stops at the dropdown-options table (those are lists, not
  // settings; see captureSettingsLists).
  function captureSettingsValues(sheet) {
    var map = {};
    if (!sheet) return map;
    var lastRow = sheet.getLastRow();
    var lastCol = sheet.getLastColumn();
    if (lastRow < 1 || lastCol < 1) return map;
    var maxCol = Math.max(lastCol, 4);
    var values = sheet.getRange(1, 1, lastRow, maxCol).getValues();
    for (var r = 0; r < lastRow; r++) {
      var a = String(values[r][0] || '').trim();
      var b = String(values[r][1] || '').trim();
      if (/^list options/i.test(a) || /^dropdown options$/i.test(b)) break;
      var c = '';
      if (values[r].length > 2) c = String(values[r][2] || '');
      var label, val;
      if (a && b && !c) { label = a; val = b; }        // old Field/Value layout (label in A, value in B)
      else if (b) { label = b; val = c; }              // new layout (label in B, value in C)
      else { continue; }
      if (!label || /^edit these/i.test(label)) continue;
      var k = normalizeHeader(label);
      if (!k || SETTINGS_CAPTURE_SKIP[k]) continue;
      // First non-empty value wins (new-layout rows are read first).
      if (map[k] === undefined && String(val).trim() !== '') map[k] = val;
    }
    return map;
  }

  // Read the dropdown lists from the Settings tab so a rebuild keeps the user's
  // own options. Understands the current layout (one option per cell down each
  // column) and the earlier one (one comma-separated cell under each header).
  // Returns { 'deal stage': ['Prospect', ...], ... } keyed by normalized header.
  function captureSettingsLists(sheet) {
    var out = {};
    if (!sheet) return out;
    var lastRow = sheet.getLastRow();
    if (lastRow < 3) return out;
    var vals = sheet.getRange(1, 1, lastRow, 8).getValues();
    var bandIdx = -1;
    for (var r = 0; r < vals.length; r++) {
      if (/^dropdown options$/i.test(String(vals[r][1] || '').trim())) { bandIdx = r; break; }
    }
    if (bandIdx < 0) return out;
    var hdrIdx = bandIdx + 1;
    if (hdrIdx >= vals.length) return out;
    var oldFormat = false;
    if (hdrIdx + 2 < vals.length) oldFormat = /^edit these/i.test(String(vals[hdrIdx + 2][1] || '').trim());

    for (var c = 1; c <= 6; c++) {
      var header = normalizeHeader(vals[hdrIdx][c] || '');
      if (!header) continue;
      var items = [];
      if (oldFormat) {
        var cell = (hdrIdx + 1 < vals.length) ? String(vals[hdrIdx + 1][c] || '') : '';
        items = cell.split(',');
      } else {
        for (var i = 1; i <= LIST_ROWS && hdrIdx + i < vals.length; i++) {
          items.push(String(vals[hdrIdx + i][c] || ''));
        }
      }
      var seen = {}, clean = [];
      for (var k = 0; k < items.length; k++) {
        var t = String(items[k]).trim();
        if (!t || /^(edit these|add, rename)/i.test(t) || seen[t.toLowerCase()]) continue;
        seen[t.toLowerCase()] = true;
        clean.push(t);
      }
      if (clean.length) out[header] = clean;
    }
    return out;
  }

  // Public helper: the current options for a dropdown list (by its header, e.g.
  // 'Deal Stage'), or the fallback if the Settings tab has none.
  function readList(ss, header, fallback) {
    try {
      var lists = captureSettingsLists(getSettings(ss));
      var l = lists[normalizeHeader(header)];
      if (l && l.length) return l;
    } catch (e) { /* use the fallback */ }
    return fallback;
  }

  // Create (or re-point) the named ranges for the Settings values and lists, so
  // formulas and dropdowns elsewhere keep working after the Settings tab is
  // rebuilt. Safe to run any number of times.
  function defineSettingsNamedRanges(ss, sheet) {
    sheet = sheet || getSettings(ss);
    if (!sheet) return;
    function setName(name, range) {
      try {
        // Remove by object reference (not by name) first. Calling
        // removeNamedRange(name) can throw "does not exist" right after the old
        // Settings tab was deleted, and setNamedRange can then fail trying to
        // re-register the name - this pattern avoids both.
        var existing = ss.getNamedRanges();
        for (var i = 0; i < existing.length; i++) {
          if (existing[i].getName() === name) {
            try { existing[i].remove(); } catch (e) { /* ignore */ }
          }
        }
        ss.setNamedRange(name, range);
      } catch (e) { /* named ranges unavailable - ignore */ }
    }
    var rc = findSettingsLabelRow(sheet, 'Default Commission Rate (%)');
    if (rc) setName(NAMES.commissionRate, sheet.getRange(rc, 3));
    var cu = findSettingsLabelRow(sheet, 'Currency');
    if (cu) setName(NAMES.currency, sheet.getRange(cu, 3));
    var od = findSettingsLabelRow(sheet, 'Follow-up overdue threshold (days)');
    if (od) setName(NAMES.overdueDays, sheet.getRange(od, 3));

    var lastRow = sheet.getLastRow();
    if (lastRow < 3) return;
    var vals = sheet.getRange(1, 2, lastRow, 6).getValues();
    for (var r = 0; r < vals.length; r++) {
      if (/^dropdown options$/i.test(String(vals[r][0] || '').trim())) {
        var hdrRow = r + 2;                      // sheet row of the list headers
        for (var c = 0; c < 6; c++) {
          var name = NAMES.lists[normalizeHeader(vals[r + 1] ? vals[r + 1][c] : '')];
          if (name) setName(name, sheet.getRange(hdrRow + 1, 2 + c, LIST_ROWS, 1));
        }
        break;
      }
    }
  }

  // Find a label row in the Settings tab by its exact label text (column B).
  function findSettingsLabelRow(sheet, label) {
    var lastRow = sheet.getLastRow();
    var target = normalizeHeader(label);
    for (var r = 1; r <= lastRow; r++) {
      if (normalizeHeader(sheet.getRange(r, 2).getValue()) === target) return r;
    }
    return 0;
  }

  // Build the Settings tab on a TEMPORARY sheet first, verify it, then swap it in.
  // If anything fails, the temp sheet is removed and the existing Settings tab is
  // left untouched - we never clear first and fail halfway. Existing user values,
  // the user's dropdown options and the script-property API-key state are
  // captured up front, so re-running Repair Setup never overwrites values the user
  // entered (idempotent). After the swap, the named ranges are re-pointed and, if
  // the CRM module is present, its dropdowns are re-linked (see Crm.refreshLinks).
  function buildSettingsSheet(ss) {
    var existing = getSettings(ss);
    var saved = existing ? captureSettingsValues(existing) : {};
    var savedLists = existing ? captureSettingsLists(existing) : {};
    var keySaved = !!(REAL_AI.Setup && REAL_AI.Setup.keyProp && REAL_AI.Setup.keyProp());

    var tmpName = settingsTempName(ss);
    var tmp = ss.insertSheet(tmpName);
    try {
      drawSettingsLayout(tmp, saved, keySaved, savedLists);
      verifySettingsLayout(tmp);

      // Commit: remove the old tab, adopt the canonical name and marker.
      if (existing) ss.deleteSheet(existing);
      tmp.setName(cfg().SETTINGS_FALLBACK_TITLE);
      tagSheet(tmp, cfg().METADATA_SETTINGS_KEY, tmp.getSheetId().toString());
    } catch (e) {
      try { ss.deleteSheet(tmp); } catch (e2) { /* best-effort cleanup */ }
      var rebuildErr = new Error('Could not rebuild the Settings tab. Your existing Settings were left unchanged.');
      rebuildErr.detail = String((e && (e.message || e.detail)) || e);
      throw rebuildErr;
    }

    // The swap is done: re-point the named ranges and re-link dependent dropdowns.
    try {
      defineSettingsNamedRanges(ss, tmp);
    } catch (e) {
      // Named-range bookkeeping must never fail a rebuild that already succeeded.
    }
    try {
      if (REAL_AI.Crm && typeof REAL_AI.Crm.refreshLinks === 'function') REAL_AI.Crm.refreshLinks(ss);
    } catch (e3) { /* CRM links are refreshed on the next Create CRM Tabs */ }
    return tmp;
  }

  // Pick a collision-free name for the temporary rebuild sheet.
  function settingsTempName(ss) {
    var base = cfg().SETTINGS_FALLBACK_TITLE;
    var name = base + ' (new)';
    var i = 1;
    while (ss.getSheetByName(name)) { i++; name = base + ' (new ' + i + ')'; }
    return name;
  }

  // Make sure every required setting label was actually drawn before we swap the
  // temporary sheet in. Throws if any is missing.
  function verifySettingsLayout(sheet) {
    var required = ['User Name', 'Currency', 'AI Provider', 'API Key status',
      'Default Commission Rate (%)', 'Follow-up overdue threshold (days)', 'Dropdown options'];
    for (var i = 0; i < required.length; i++) {
      if (findSettingsLabelRow(sheet, required[i]) === 0) {
        throw new Error('Settings rebuild was incomplete: missing "' + required[i] + '".');
      }
    }
  }

  // Warning-only protection on labels, section bands and help text. Value cells
  // (column C) and the dropdown-options table (skipFrom..skipTo) are intentionally
  // left unprotected so users can edit them freely.
  function applySettingsProtection(sheet, bandRows, skipFrom, skipTo) {
    var lastRow = sheet.getLastRow();
    if (lastRow < 1) return;
    function warn(range, desc) {
      try {
        var p = range.protect();
        p.setWarningOnly(true);
        try { p.setDescription(desc); } catch (e) { /* older editor ignores */ }
      } catch (e) { /* protection unavailable - ignore */ }
    }
    for (var r = 1; r <= lastRow; r++) {
      if (skipFrom && r >= skipFrom && r <= skipTo) continue;
      if (bandRows.indexOf(r) !== -1) {
        warn(sheet.getRange(r, 2, 1, 3), 'Settings section');
      } else {
        if (String(sheet.getRange(r, 2).getValue() || '').trim()) warn(sheet.getRange(r, 2), 'Settings label');
        if (String(sheet.getRange(r, 4).getValue() || '').trim()) warn(sheet.getRange(r, 4), 'Settings help');
      }
    }
  }

  // Draw the entire Settings layout on the given (fresh/temp) sheet: title and
  // subtitle, section bands, three-column field rows in columns B..D, dropdown
  // options table, privacy notice, styling, validation, badge conditional
  // formatting and warning-only protection. Restores captured user values and
  // the user's own dropdown options.
  function drawSettingsLayout(sheet, saved, keySaved, savedLists) {
    var D = cfg().SETT_DESIGN;
    var row = 0;
    var bandRows = [];
    var FIELD_H = 34;
    var BAND_H = 26;
    function setRowH(r, h) { try { sheet.setRowHeight(r, h); } catch (e) { /* ignore */ } }

    function band(title) {
      row++;
      bandRows.push(row);
      var rg = sheet.getRange(row, 2, 1, 3);
      rg.setBackground(D.lightBlue).setFontColor(D.deep).setFontWeight('bold').setFontSize(11).merge();
      sheet.getRange(row, 2).setValue(title);
      setRowH(row, BAND_H);
    }
    function field(label, def, help, opts) {
      opts = opts || {}; row++;
      var lab = sheet.getRange(row, 2).setValue(label);
      // Labels are regular weight (bold is reserved for headers and bands).
      lab.setFontWeight('normal').setFontColor(D.body).setFontSize(10).setWrap(true).setVerticalAlignment('top');
      var vc = sheet.getRange(row, 3);
      var captured = saved[normalizeHeader(label)];
      var hasCaptured = captured !== undefined && captured !== null && String(captured).trim() !== '';
      if (!String(vc.getValue()).trim()) {
        if (hasCaptured) vc.setValue(captured);
        else if (def !== undefined && def !== null) vc.setValue(def);
      }
      vc.setBackground(D.banded).setFontColor(D.body).setFontSize(10).setVerticalAlignment('top');
      vc.setHorizontalAlignment('left');
      try { vc.setBorder(true, true, true, true, false, false, D.border, SpreadsheetApp.BorderStyle.SOLID); } catch (e) { /* ignore */ }
      if (opts.list) {
        try {
          var vlist = SpreadsheetApp.newDataValidation().requireValueInList(opts.list, true).setAllowInvalid(false).setHelpText('Choose one option from the list.').build();
          vc.setDataValidation(vlist);
        } catch (e) { /* validation unavailable */ }
      } else if (opts.numMin !== undefined) {
        try {
          var vnum = SpreadsheetApp.newDataValidation().requireNumberBetween(opts.numMin, opts.numMax).setAllowInvalid(false).setHelpText(opts.numHelp || ('Enter a number between ' + opts.numMin + ' and ' + opts.numMax + '.')).build();
          vc.setDataValidation(vnum);
        } catch (e) { /* validation unavailable */ }
      }
      var hc = sheet.getRange(row, 4);
      if (help) hc.setValue(help);
      hc.setWrap(true).setFontColor(D.muted).setFontSize(9).setVerticalAlignment('top');
      setRowH(row, FIELD_H);
      return row;
    }

    row = 1;
    sheet.getRange(row, 2).setValue('Settings').setFontSize(18).setFontWeight('bold').setFontColor(D.deep);
    setRowH(1, 40);
    row = 2;
    sheet.getRange(row, 2).setValue('Set these once. The AI features read from here.').setFontColor(D.muted);
    setRowH(2, 20);
    row = 3; setRowH(3, 10);

    row = 3; band('Your profile');
    field('User Name', '', 'Your name, used to sign the AI email.');
    field('Brokerage or Business Name', '', 'Optional.');
    field('Region / Location', '', 'e.g. Ottawa, ON, Canada. Used for cost estimates.');
    row = field('Currency', 'USD', 'Used for repair costs and commission.', { list: ['USD', 'CAD', 'AUD', 'GBP', 'EUR'] });

    row++; band('AI connection');
    field('AI Provider', 'Gemini', 'Gemini or OpenAI. Gemini has a free tier.', { list: ['Gemini', 'OpenAI'] });
    field('Model', cfg().PROVIDERS.GEMINI.primaryModel, 'Advanced: model name used for analysis.');
    var keyStatusRow = field('API Key status', 'Not saved', 'Set from the menu: Real Estate AI > Setup Wizard. Your key is never stored in a cell.');
    field('Last connection test', '', 'Date and result of the last Test Connection.');

    row++; band('Defaults');
    field('Default Commission Rate (%)', '2.5', 'Used by the CRM formulas.', { numMin: 0, numMax: 100, numHelp: 'Enter a number (percent) between 0 and 100.' });
    field('Follow-up overdue threshold (days)', '14', 'No follow-up for this many days is overdue.', { numMin: 0, numMax: 365, numHelp: 'Enter a whole number of days between 0 and 365.' });
    field('Custom Fields', '', 'Optional: comma-separated extra details the AI keeps in their own Hub columns, e.g. Roof Age, HVAC Condition. Leave blank to turn it off.');

    // Dropdown options: one option per cell down each column (spare cells below
    // each list are for new options). The CRM dropdowns read from these cells.
    row++; band('Dropdown options');
    row++;
    var listCols = ['Deal Stage', 'Contact Type', 'Lead Source', 'Status', 'Lead Temperature', 'Currency Options'];
    var listDefaults = {
      'deal stage': ['Prospect', 'Showing', 'Offer', 'Under Contract', 'Closed', 'Lost'],
      'contact type': ['Buyer', 'Seller', 'Lead', 'Referral', 'Vendor'],
      'lead source': ['Zillow', 'Realtor.com', 'Referral', 'Sign', 'Open House', 'Social', 'Other'],
      'status': ['Active', 'Pending', 'Closed', 'Nurture', 'Lost'],
      'lead temperature': ['Hot', 'Warm', 'Cold'],
      'currency options': ['USD', 'CAD', 'AUD', 'GBP', 'EUR']
    };
    var listHeaderRow = row;
    for (var lc = 0; lc < listCols.length; lc++) {
      sheet.getRange(row, 2 + lc).setValue(listCols[lc]).setFontWeight('bold').setFontColor(D.deep).setFontSize(10);
    }
    sheet.setRowHeight(row, 22);
    var listRanges = {};
    for (var lv = 0; lv < listCols.length; lv++) {
      var lkey = normalizeHeader(listCols[lv]);
      var items = (savedLists && savedLists[lkey] && savedLists[lkey].length) ? savedLists[lkey].slice(0, LIST_ROWS) : listDefaults[lkey];
      var listCells = sheet.getRange(row + 1, 2 + lv, LIST_ROWS, 1);
      var listVals = [];
      for (var li = 0; li < LIST_ROWS; li++) listVals.push([li < items.length ? items[li] : '']);
      listCells.setValues(listVals).setBackground(D.banded).setFontColor(D.body).setFontSize(10).setFontWeight('normal')
        .setHorizontalAlignment('left').setVerticalAlignment('middle').setWrap(false);
      try { listCells.setBorder(true, true, true, true, true, true, D.border, SpreadsheetApp.BorderStyle.SOLID); } catch (e) { /* ignore */ }
      listRanges[lkey] = listCells;
    }
    for (var lr = 1; lr <= LIST_ROWS; lr++) setRowH(row + lr, 24);
    row = row + LIST_ROWS;
    row++;
    sheet.getRange(row, 2, 1, 6).merge().setValue('Add, rename or remove options in these columns (up to ' + LIST_ROWS + ' each). The dropdowns update everywhere.').setFontColor(D.muted).setFontStyle('italic');
    var listEndRow = row;

    // The Currency dropdown reads from the Currency Options list above, so a new
    // currency added there is available straight away.
    try {
      var curRow = findSettingsLabelRow(sheet, 'Currency');
      if (curRow && listRanges['currency options']) {
        sheet.getRange(curRow, 3).setDataValidation(SpreadsheetApp.newDataValidation()
          .requireValueInRange(listRanges['currency options'], true).setAllowInvalid(false)
          .setHelpText('Choose a currency from the list. Add more under Dropdown options.').build());
      }
    } catch (e) { /* keep the fixed list */ }

    row++; band('Privacy and usage');
    row++;
    sheet.getRange(row, 2, 1, 5).merge().setWrap(true).setVerticalAlignment('top').setFontColor(D.muted).setValue(
      'Documents are sent to the selected AI provider (Gemini or OpenAI).\n' +
      'Uploaded files are deleted after each analysis.\n' +
      'Output is an estimate, not a professional inspection or repair estimate.');
    setRowH(row, 110);

    // API key badge: exact-match rules (a "contains Saved" rule would also match "Not saved").
    try {
      var kCell = 'C' + keyStatusRow;
      var ruleSaved = SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('Saved').setBackground(D.lightGreen).setFontColor(D.green).build();
      var ruleNotSaved = SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('Not saved').setBackground(D.amber).setFontColor('#8A6D00').build();
      sheet.getRange(kCell).setConditionalFormatRules([ruleSaved, ruleNotSaved]);
    } catch (e) { /* conditional formatting unavailable - ignore */ }

    // Restore the API-key status from the real source of truth (UserProperties).
    try {
      var kStatusRow = findSettingsLabelRow(sheet, 'API Key status');
      if (kStatusRow) sheet.getRange(kStatusRow, 3).setValue(keySaved ? 'Saved' : 'Not saved');
    } catch (e) { /* ignore */ }

    applySettingsFormatting(sheet);
    applySettingsProtection(sheet, bandRows, listHeaderRow, listEndRow);
    return row;
  }

  // Settings formatting: hide gridlines, set column widths, gray tab, font,
  // consistent row heights already applied during drawing, open at the top on a
  // value cell.
  function applySettingsFormatting(sheet) {
    setSheetTabColor(sheet, '#9AA7B0');
    try { sheet.setHiddenGridlines(true); } catch (e) { /* ignore */ }
    sheet.setColumnWidth(1, cfg().SETT_A_SPACER_WIDTH);
    sheet.setColumnWidth(2, cfg().SETT_B_LABEL_WIDTH);
    sheet.setColumnWidth(3, cfg().SETT_C_VALUE_WIDTH);
    sheet.setColumnWidth(4, cfg().SETT_D_HELP_WIDTH);
    sheet.setColumnWidth(5, 200);
    sheet.setColumnWidth(6, 200);
    sheet.setColumnWidth(7, 220);
    applyFont(sheet);
    try { sheet.setActiveSelection('C5'); } catch (e) { /* ignore */ }
  }

  // Reorder existing Hub columns to match HUB_HEADERS order (preserving data), so
  // a previously-built Hub adopts the new main-table + group layout.
  // Extra user-added columns that aren't in HUB_HEADERS are left where they fall.
  function reorderColumnsToTarget(sheet, targetHeaders) {
    function currentPositions() {
      var lastCol = sheet.getLastColumn();
      if (lastCol < 1) return {};
      var h = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
      var map = {};
      for (var i = 0; i < h.length; i++) {
        var nm = normalizeHeader(h[i]);
        if (nm) map[nm] = i + 1;
      }
      return map;
    }
    var placed = 0;
    for (var j = 0; j < targetHeaders.length; j++) {
      var key = normalizeHeader(targetHeaders[j]);
      var pos = currentPositions();
      if (pos[key] === undefined) continue;
      var cur = pos[key];
      var dest = placed + 1;
      if (cur !== dest) {
        try { sheet.moveColumns(sheet.getRange(1, cur, 1, 1), dest); } catch (e) { /* skip this column */ }
      }
      placed++;
    }
  }

  // Build the Hub tab with the official headers.
  function buildHubSheet(ss) {
    var sheet = getHub(ss);
    if (!sheet) {
      sheet = ss.insertSheet(cfg().HUB_FALLBACK_TITLE);
    }
    tagSheet(sheet, cfg().METADATA_HUB_KEY, sheet.getSheetId().toString());
    var added = ensureHeaders(sheet, cfg().HUB_HEADERS);
    reorderColumnsToTarget(sheet, cfg().HUB_HEADERS);
    styleHeaderRow(sheet, cfg().HUB_HEADERS.length);
    applyHubFormatting(sheet);
    return sheet;
  }

  function styleHeaderRow(sheet, cols) {
    if (cols < 1) return;
    sheet.setFrozenRows(1);
    var r = sheet.getRange(1, 1, 1, cols);
    r.setBackground(cfg().HEADER_BG);
    r.setFontColor(cfg().HEADER_TEXT);
    r.setFontWeight('bold');
    r.setWrap(true);
    r.setVerticalAlignment('middle');
  }

  // Status and Highest Severity colors as conditional formatting, so they sit on
  // top of the row banding and survive Repair Setup.
  function applyHubConditionalFormats(sheet) {
    var rows = Math.max(cfg().MAX_FORMAT_ROWS, sheet.getLastRow() - 1);
    var rules = [];
    var txt = cfg().SEVERITY_TEXT;

    function startsWith(range, text, bg) {
      return SpreadsheetApp.newConditionalFormatRule()
        .whenTextStartsWith(text).setBackground(bg).setFontColor(txt)
        .setRanges([range]).build();
    }
    function equalTo(range, text, bg) {
      return SpreadsheetApp.newConditionalFormatRule()
        .whenTextEqualTo(text).setBackground(bg).setFontColor(txt)
        .setRanges([range]).build();
    }

    var stCol = findHeaderColumn(sheet, 'Status');
    if (stCol) {
      var st = sheet.getRange(2, stCol, rows, 1);
      rules.push(startsWith(st, 'Done', cfg().STATUS_BG_DONE));
      rules.push(startsWith(st, 'Error', cfg().STATUS_BG_ERROR));
      rules.push(startsWith(st, 'Ready', cfg().STATUS_BG_READY));
      var prefixes = cfg().PROGRESS_PREFIXES || [];
      for (var p = 0; p < prefixes.length; p++) {
        rules.push(startsWith(st, prefixes[p], cfg().STATUS_BG_PROGRESS));
      }
    }

    var svCol = findHeaderColumn(sheet, 'Highest Severity');
    if (svCol) {
      var sv = sheet.getRange(2, svCol, rows, 1);
      var sevs = ['critical', 'major', 'moderate', 'minor', 'routine'];
      for (var i = 0; i < sevs.length; i++) {
        var label = sevs[i].charAt(0).toUpperCase() + sevs[i].slice(1);
        rules.push(equalTo(sv, label, cfg().SEVERITY_BG[sevs[i]]));
      }
    }
    try { sheet.setConditionalFormatRules(rules); } catch (e) { /* ignore */ }
  }

  // Set sensible widths, top vertical alignment, row height, banding, the plain-
  // text PDF Link column + header note, colors, and one column group for the
  // detail columns, so long text and new rows below the sample data stay readable.
  function applyHubFormatting(sheet) {
    var lastRow = Math.max(sheet.getLastRow(), 1);
    var lastCol = Math.max(sheet.getLastColumn(), 1);
    for (var i = 0; i < cfg().HUB_HEADERS.length; i++) {
      var c = findHeaderColumn(sheet, cfg().HUB_HEADERS[i]);
      if (c === 0) continue;
      var w = cfg().HUB_COLUMN_WIDTHS[cfg().HUB_HEADERS[i]];
      if (w) sheet.setColumnWidth(c, w);
    }

    // Top-align + fixed row height across the full used width (all columns).
    var rows = Math.max(cfg().MAX_FORMAT_ROWS, lastRow - 1);
    var dataRange = sheet.getRange(2, 1, rows, lastCol);
    dataRange.setVerticalAlignment('top');
    if (cfg().HUB_WRAP_STRATEGY === 'CLIP') {
      try { dataRange.setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP); } catch (e) { dataRange.setWrap(false); }
    } else {
      dataRange.setWrap(true);
    }
    sheet.setRowHeights(2, rows, cfg().HUB_DATA_ROW_HEIGHT);

    // Center the severity column.
    var chipCol = findHeaderColumn(sheet, 'Highest Severity');
    if (chipCol) {
      var chipRange = sheet.getRange(2, chipCol, rows, 1);
      chipRange.setHorizontalAlignment('center');
      chipRange.setVerticalAlignment('middle');
    }

    // Banding for existing data rows.
    if (lastRow >= 2) {
      var bg = [];
      for (var rr = 2; rr <= lastRow; rr++) {
        var color = (rr % 2 === 0) ? cfg().BANDING_EVEN : cfg().BANDING_ODD;
        var row = [];
        for (var cc = 0; cc < lastCol; cc++) row.push(color);
        bg.push(row);
      }
      sheet.getRange(2, 1, lastRow - 1, lastCol).setBackgrounds(bg);
    }

    // The Status dropdown is not applied to empty rows. It is added per row, only
    // for rows that have data (see Polish.gs).
    var statusCol = findHeaderColumn(sheet, 'Status');
    if (statusCol) {
      sheet.getRange(2, statusCol, rows, 1).clearDataValidations();
      sheet.getRange(2, statusCol, rows, 1).setHorizontalAlignment('center');
    }

    // PDF Link column: force plain text + explain in a header note.
    var pdfCol = findHeaderColumn(sheet, 'PDF Link (Google Drive)');
    if (pdfCol) {
      sheet.getRange(2, pdfCol, rows, 1).setNumberFormat('@');
      sheet.getRange(1, pdfCol).setNote('Paste the full link as plain text. If Sheets offers to convert it to a chip, ignore it.');
    }

    // Detail columns in ONE group (never nested, even after repeated Repair Setup
    // runs). Left expanded until the report side panel exists.
    if (cfg().HUB_COLLAPSE_GROUP) {
      var gStart = findHeaderColumn(sheet, cfg().HUB_HEADERS[cfg().HUB_MAIN_COLUMN_COUNT]);
      var gEnd = findHeaderColumn(sheet, cfg().HUB_HEADERS[cfg().HUB_HEADERS.length - 1]);
      if (gStart && gEnd && gEnd >= gStart) {
        try {
          var groupRange = sheet.getRange(1, gStart, 1, gEnd - gStart + 1);
          sheet.setColumnGroupControlPosition(SpreadsheetApp.GroupControlTogglePosition.BEFORE);
          var depth = sheet.getColumnGroupDepth(gStart);
          if (depth > 1) groupRange.shiftColumnGroupDepth(-(depth - 1));
          if (depth === 0) groupRange.shiftColumnGroupDepth(1);
        } catch (e) { /* column grouping unavailable - ignore */ }
      }
    }

    applyHubConditionalFormats(sheet);
    applyFont(sheet);

    // Premium look for rows that already have data (Polish.gs).
    polishHubRows(sheet);

    // Freeze header + set tab color.
    sheet.setRowHeight(1, 48);
    setSheetTabColor(sheet, cfg().TAB_COLOR_HUB);
  }

  function setSheetTabColor(sheet, color) {
    try { sheet.setTabColor(color); } catch (e) { /* older editor ignores it */ }
  }

  // Warning-only protection for AI output columns and headers, so accidental edits
  // are discouraged but never block the owner.
  function applyWarningProtection(ss) {
    var hub = findSheet(ss, cfg().METADATA_HUB_KEY, cfg().HUB_FALLBACK_TITLE);
    if (!hub) return;
    var lastRow = hub.getLastRow();
    var cols = [];
    for (var i = 0; i < cfg().AI_WRITABLE_HEADERS.length; i++) {
      var c = findHeaderColumn(hub, cfg().AI_WRITABLE_HEADERS[i]);
      if (c) cols.push(c);
    }
    for (var j = 0; j < cols.length; j++) {
      var range = hub.getRange(1, cols[j], Math.max(lastRow, 1), 1);
      var prot = range.protect();
      prot.setWarningOnly(true);
      try {
        prot.setDescription('AI output - edit anyway?');
      } catch (e) { /* older script editor ignores description */ }
    }
  }

  // Restore any missing AI/required headers at the end of the Hub, without
  // touching existing data.
  function restoreDefaultColumns(ss) {
    var hub = findSheet(ss, cfg().METADATA_HUB_KEY, cfg().HUB_FALLBACK_TITLE);
    if (!hub) throw REAL_AI.Errors.localError('SETUP_MISSING', 'Hub tab not found.');
    var added = ensureHeaders(hub, cfg().HUB_HEADERS);
    styleHeaderRow(hub, cfg().HUB_HEADERS.length);
    return added;
  }

  // Find the highest severity in formatted defect text, in the new format
  // ("• Major · Title ...") or the older one ("• [Major] ..."), for sample rows.
  function worstSeverityFromText(text) {
    var order = { critical: 0, major: 1, moderate: 2, minor: 3 };
    var worst = null;
    String(text || '').replace(/(?:\u2022\s*|\[)(Critical|Major|Moderate|Minor)(?:\]|\s*\u00b7)/gi, function (m, s) {
      var k = String(s).toLowerCase();
      if (order[k] !== undefined && (worst === null || order[k] < order[worst])) worst = k;
      return m;
    });
    return worst;
  }

  function capitalizeLabel(s) {
    s = String(s || '');
    return s ? s.charAt(0).toUpperCase() + s.slice(1).toLowerCase() : '';
  }

  // Seed sample rows so buyers can see results before entering a key. Text is in
  // the same short style the live output uses.
  function seedSampleRows(ss) {
    var hub = findSheet(ss, cfg().METADATA_HUB_KEY, cfg().HUB_FALLBACK_TITLE);
    if (!hub) return 0;
    var lastRow = hub.getLastRow();
    if (lastRow > 1) return 0; // only seed when empty
    var B = '\u2022 ';
    var DOT = ' \u00b7 ';
    var sample = [
      {
        address: '123 Sample St (SAMPLE)', client: 'Alex & Morgan (SAMPLE)',
        status: 'Done', defects: 3,
        major: B + 'Major' + DOT + 'Cracked roof shingles (Roof): Several shingles are cracked and need repair. (p. 12)\n' +
          B + 'Moderate' + DOT + 'Aging furnace (Basement): Unit is near the end of its expected life. (p. 18)\n' +
          B + 'Moderate' + DOT + 'Hairline foundation crack (Basement wall): Crack should be monitored. (p. 22)',
        maintenance: B + 'Clean dryer vent and HRV intake (p. 31)\n' + B + 'Clean eaves and gutters (p. 33)',
        limits: B + 'Attic only partly accessible (p. 10)\n' + B + 'Heat exchanger not fully visible (p. 18)',
        range: '$8,000 - $18,000', notes: 'Estimated. The report lists no prices; ranges reflect typical local contractor rates.',
        steps: B + 'Get two roofing quotes.\n' + B + 'Hire a licensed gas technician to inspect the furnace.\n' + B + 'Monitor the foundation crack.',
        email: 'Hi Alex & Morgan, I reviewed the inspection report. The main items are the roof shingles and the furnace; cost figures are estimates only...',
        request: '',
        error: ''
      },
      {
        address: '456 Lake Dr (SAMPLE)', client: 'Sam Rivera (SAMPLE)',
        status: 'Done', defects: 2,
        major: B + 'Critical' + DOT + 'Open junction box (Basement): Exposed wiring needs a licensed electrician. (p. 9)\n' +
          B + 'Major' + DOT + 'Aging water heater (Utility room): Unit is near the end of its life. (p. 15)',
        maintenance: B + 'Replace dirty furnace filter (p. 19)\n' + B + 'Book an A/C technician inspection (p. 21)',
        limits: B + 'Crawlspace not fully entered (p. 24)\n' + B + 'HVAC coil not accessible (p. 21)',
        range: '$12,000 - $24,000', notes: 'Estimated. The report lists no prices; ranges reflect typical local contractor rates.',
        steps: B + 'Hire a licensed electrician.\n' + B + 'Budget for a water heater replacement.\n' + B + 'Order a sewer scope.',
        email: 'Hi Sam, I reviewed the inspection report. The electrical item should be addressed first; cost figures are estimates only...',
        request: '',
        error: ''
      },
      {
        address: '789 Oak Ave (SAMPLE)', client: 'Priya & Dev (SAMPLE)',
        status: 'Done', defects: 2,
        major: B + 'Moderate' + DOT + 'Clogged gutters (Exterior): Gutters are clogged and rusting. (p. 6)\n' +
          B + 'Minor' + DOT + 'Peeling paint (Trim): Paint is peeling near the trim. (p. 11)',
        maintenance: B + 'Rekey exterior door locks\n' + B + 'Touch up trim caulk',
        limits: B + 'Attic not accessed during the inspection',
        range: '$2,500 - $6,000', notes: 'Estimated. The report lists no prices; ranges reflect typical local contractor rates.',
        steps: B + 'Budget for gutter replacement.\n' + B + 'Schedule cosmetic paint touch-ups.',
        email: 'Hi Priya & Dev, I reviewed the inspection report. No major defects were reported; cost figures are estimates only...',
        request: '',
        error: ''
      }
    ];
    var headers = cfg().HUB_HEADERS;
    for (var r = 0; r < sample.length; r++) {
      var row = r + 2;
      var rowMap = {
        'Property Address': sample[r].address,
        'Client Name': sample[r].client,
        'Status': sample[r].status,
        'Last Run': 'SAMPLE DATA',
        'Defects Found': sample[r].defects,
        'Highest Severity': capitalizeLabel(worstSeverityFromText(sample[r].major) || ''),
        'Major Defects (with severity)': sample[r].major,
        'Maintenance Items': sample[r].maintenance,
        'Estimated Repair Range (Low / High)': sample[r].range,
        'Cost Notes': sample[r].notes,
        'Inspection Limitations': sample[r].limits,
        'Recommended Next Steps': sample[r].steps,
        'Draft Email to Client': sample[r].email,
        'Draft Repair Request': sample[r].request,
        'Error Details': sample[r].error
      };
      for (var h = 0; h < headers.length; h++) {
        var col = findHeaderColumn(hub, headers[h]);
        if (col === 0) continue;
        hub.getRange(row, col).setValue(rowMap[headers[h]] !== undefined ? rowMap[headers[h]] : '');
      }
      for (var c2 = 1; c2 <= headers.length; c2++) {
        hub.getRange(row, c2).setFontColor('#888888');
      }
    }
    // Style the freshly written sample rows (bold address, Status dropdown, colored defects).
    polishHubRows(hub);
    return sample.length;
  }

  return {
    findSheet: findSheet,
    getHub: getHub,
    getSettings: getSettings,
    readPdfLink: readPdfLink,
    findHeaderColumn: findHeaderColumn,
    ensureHeaders: ensureHeaders,
    readRowByHeaders: readRowByHeaders,
    writeValueByHeader: writeValueByHeader,
    readSettings: readSettings,
    readList: readList,
    captureSettingsLists: captureSettingsLists,
    defineSettingsNamedRanges: defineSettingsNamedRanges,
    NAMES: NAMES,
    LIST_ROWS: LIST_ROWS,
    buildSettingsSheet: buildSettingsSheet,
    buildHubSheet: buildHubSheet,
    applyWarningProtection: applyWarningProtection,
    applyHubFormatting: applyHubFormatting,
    applySettingsFormatting: applySettingsFormatting,
    restoreDefaultColumns: restoreDefaultColumns,
    seedSampleRows: seedSampleRows
  };
})();