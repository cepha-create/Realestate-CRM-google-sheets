// Report.gs
// "View report for this row" sidebar. Reads the stored analysis cells from the
// selected AI Document Hub row and renders a themed summary (defects, routine
// maintenance, limitations) with Copy / Draft client email / Draft repair request
// actions. Uses only the existing scope (script.container.ui) - no extra OAuth.

var REAL_AI = REAL_AI || {};

REAL_AI.Report = (function () {

  function ui() { return SpreadsheetApp.getUi(); }
  function ss() { return SpreadsheetApp.getActiveSpreadsheet(); }
  function nowText() { return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm'); }

  // Parse one formatted defect line into { severity, text, page }.
  // Supports the current "• Minor · Title (location): text. (p. 5)" format and the
  // older "• [Minor] text (p. 5)" format.
  function parseDefectLine(line) {
    var text = String(line || '').trim();
    if (!text) return null;
    var severity = null;
    var m;
    // "• [Critical] text" / "• [Critical]: text"
    m = /^•\s*\[([A-Za-z]+)\]\s*[:•]?\s*/.exec(text);
    if (m) { severity = String(m[1]).toLowerCase(); text = text.slice(m[0].length).trim(); }
    else {
      // "• Critical · title: text"  (middle dot) or "• Critical • ..." (bullet)
      m = /^•\s*([A-Za-z]+)\s*[•·]\s*/.exec(text);
      if (m) { severity = String(m[1]).toLowerCase(); text = text.slice(m[0].length).trim(); }
    }
    if (!severity) {
      // bare "[Critical] text" (no leading bullet)
      m = /^\[([A-Za-z]+)\]\s*[:•]?\s*/.exec(text);
      if (m) { severity = String(m[1]).toLowerCase(); text = text.slice(m[0].length).trim(); }
    }
    if (!severity) text = text.replace(/^•\s+/, '').trim();
    var pg = /\(p\.\s*([0-9][0-9\-–]*)\)/.exec(text);
    var page = pg ? pg[1] : '';
    if (pg) text = text.replace(/\(p\.\s*[0-9][0-9\-–]*\)/, '').trim();
    return { severity: severity, text: text, page: page };
  }

  function stripBullet(line) {
    return String(line || '').replace(/^\u2022\s+/, '').trim();
  }
  function extractPage(line) {
    var pg = /\(p\.\s*([0-9][0-9\-–]*)\)/.exec(String(line || ''));
    return pg ? pg[1] : '';
  }

  // Build the report object for a Hub row from its stored (formatted) cells.
  function buildData(hub, row) {
    var cells = REAL_AI.Sheet.readRowByHeaders(hub, row);
    var defects = [];
    String(cells['major defects (with severity)'] || '').split('\n').forEach(function (l) {
      var p = parseDefectLine(l);
      if (p && p.text) defects.push(p);
    });
    var maintenance = [];
    String(cells['maintenance items'] || '').split('\n').forEach(function (l) {
      l = String(l || '').trim();
      if (!l) return;
      maintenance.push({ text: stripBullet(l).replace(/\(p\.\s*[0-9][0-9\-–]*\)/, '').trim(), page: extractPage(l) });
    });
    var limitations = String(cells['inspection limitations'] || '').split('\n')
      .map(function (l) { return stripBullet(l); })
      .filter(function (x) { return x; });
    var hasResults = defects.length > 0 || maintenance.length > 0 ||
      !!String(cells['estimated repair range (low / high)'] || '').trim();
    return {
      ok: true,
      address: String(cells['property address'] || ''),
      client: String(cells['client name'] || ''),
      status: String(cells['status'] || ''),
      range: String(cells['estimated repair range (low / high)'] || ''),
      costNote: String(cells['cost notes'] || ''),
      defectsCount: String(cells['defects found'] || '').trim() || String(defects.length),
      severity: String(cells['highest severity'] || ''),
      lastRun: String(cells['last run'] || ''),
      defects: defects,
      maintenance: maintenance,
      limitations: limitations,
      hasResults: hasResults,
      error: String(cells['error details'] || '')
    };
  }

  // Menu action: open the sidebar for the currently selected Hub row.
  function viewReportForSelectedRow() {
    var active = SpreadsheetApp.getActiveSheet();
    var hub = REAL_AI.Sheet.getHub(ss());
    if (!hub) { ui().alert('AI Document Hub tab not found. Run Repair Setup.'); return; }
    if (!active || active.getSheetId() !== hub.getSheetId()) { ui().alert('Go to the AI Document Hub tab and select a row.'); return; }
    var row = SpreadsheetApp.getActiveRange().getRow();
    if (row < 2) { ui().alert('Select a data row (not the header).'); return; }
    var html = HtmlService.createHtmlOutputFromFile('ReportPanel')
      .setTitle('Inspection Report  —  Row ' + row);
    ui().showSidebar(html);
  }

  // Called by the sidebar's google.script.run to fetch the report for the
  // currently selected row.
  function getReportDataForPanel() {
    var hub = REAL_AI.Sheet.getHub(ss());
    if (!hub) return { ok: false, message: 'AI Document Hub tab not found.' };
    var row = SpreadsheetApp.getActiveRange().getRow();
    if (row < 2) return { ok: false, message: 'Select a data row (not the header).' };
    return buildData(hub, row);
  }

  // Draft client email / repair request from the panel (writes to the Hub and
  // returns a message - no blocking modal).
  function runDraftForPanel(kind) {
    var hub = REAL_AI.Sheet.getHub(ss());
    if (!hub) return { ok: false, message: 'AI Document Hub tab not found.' };
    var row = SpreadsheetApp.getActiveRange().getRow();
    if (row < 2) return { ok: false, message: 'Select a data row (not the header).' };
    if (kind === 'email') return REAL_AI.Code.draftEmailForRowReturn(row);
    if (kind === 'repair') return REAL_AI.Code.draftRepairRequestForRowReturn(row);
    return { ok: false, message: 'Unknown action.' };
  }

  return {
    viewReportForSelectedRow: viewReportForSelectedRow,
    getReportDataForPanel: getReportDataForPanel,
    runDraftForPanel: runDraftForPanel,
    buildData: buildData,
    parseDefectLine: parseDefectLine
  };
})();

// --- Top-level entry points (menu + google.script.run) ---
function realAiViewReport() { REAL_AI.Report.viewReportForSelectedRow(); }
function getReportData() { return REAL_AI.Report.getReportDataForPanel(); }
function runDraftFromPanel(kind) { return REAL_AI.Report.runDraftForPanel(kind); }