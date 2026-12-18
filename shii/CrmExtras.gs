// CrmExtras.gs
// Buyer / Seller Onboarding checklists, Calendar, Insights charts. Built by
// REAL_AI.Crm.buildCrmSheets() and uses its helpers (REAL_AI.Crm.H). Everything is
// safe to re-run; the checklist rows you fill in are kept.

var REAL_AI = REAL_AI || {};

REAL_AI.CrmExtras = (function () {

  function H() { return REAL_AI.Crm.H; }
  var SOLID = SpreadsheetApp.BorderStyle.SOLID;
  var CANVAS = '#F1F4F8';

  // Layout of a checklist tab: Client, Start Date, 12 tasks, % Done, Progress bar.
  var COL_T1 = 3, COL_TN = 14, COL_PCT = 15, COL_BAR = 16, TASKS = 12, COLS = 16;

  var CHECKLISTS = [
    {
      key: 'buyeronb', color: '#4A90C2', sample: { client: 'Alex Morgan', done: 5 },
      tasks: ['Intro call', 'Buyer consultation', 'Pre-approval letter', 'Representation agreement', 'Search criteria set',
        'Search alerts set up', 'First showings booked', 'Offer submitted', 'Inspection scheduled', 'Appraisal ordered',
        'Final walk-through', 'Keys handed over']
    },
    {
      key: 'selleronb', color: '#5FA87A', sample: { client: 'Sam Rivera', done: 8 },
      tasks: ['Listing consultation', 'Listing agreement signed', 'CMA completed', 'Disclosures signed', 'Photos booked',
        'MLS listing live', 'Sign installed', 'Open house held', 'Offers reviewed', 'Inspection done',
        'Final walk-through', 'Closed, keys handed over']
    }
  ];

  function soon(days) { var x = new Date(); x.setDate(x.getDate() + days); return x; }

  // ---------- checklists ----------
  function buildChecklist(ssx, def) {
    var h = H(), p = h.P(), n = h.ROWS;
    var title = h.TITLE[def.key];
    var sheet = h.findOrCreate(ssx, h.MARKER[def.key], title);
    if (sheet.getMaxRows() < n + 1) sheet.insertRowsAfter(sheet.getMaxRows(), n + 1 - sheet.getMaxRows());
    if (sheet.getMaxColumns() < COLS) sheet.insertColumnsAfter(sheet.getMaxColumns(), COLS - sheet.getMaxColumns());
    try { sheet.setHiddenGridlines(true); } catch (e) {}

    // Headers. The 12 task names are the user's to rename, so they are only written the first time.
    var fresh = String(sheet.getRange(1, COL_T1).getValue()).trim() === '';
    if (fresh) {
      sheet.getRange(1, 1, 1, COLS).setValues([['Client', 'Start Date'].concat(def.tasks, ['% Done', 'Progress'])]);
    } else {
      sheet.getRange(1, 1).setValue('Client'); sheet.getRange(1, 2).setValue('Start Date');
      sheet.getRange(1, COL_PCT).setValue('% Done'); sheet.getRange(1, COL_BAR).setValue('Progress');
    }

    sheet.getRange(1, 1, sheet.getMaxRows(), sheet.getMaxColumns()).setFontFamily(h.cfg().FONT_FAMILY);
    var body = sheet.getRange(2, 1, n, COLS);
    body.setBackground(null).setFontSize(10).setFontColor(p.body).setFontWeight('normal')
      .setVerticalAlignment('middle').setHorizontalAlignment('left')
      .setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP);
    body.setBorder(false, false, false, false, false, false);
    sheet.setRowHeights(2, n, 30);

    var head = sheet.getRange(1, 1, 1, COLS);
    head.setBackground(p.lightBlue).setFontColor(p.deep).setFontWeight('bold').setFontSize(9)
      .setVerticalAlignment('bottom').setHorizontalAlignment('left').setWrap(false);
    head.setTextRotation(0);
    sheet.getRange(1, COL_T1, 1, TASKS).setTextRotation(45).setHorizontalAlignment('left');
    sheet.setRowHeight(1, 120);
    sheet.setFrozenRows(1);
    sheet.setFrozenColumns(1);

    sheet.setColumnWidth(1, 220); sheet.setColumnWidth(2, 120);
    for (var c = COL_T1; c <= COL_TN; c++) sheet.setColumnWidth(c, 46);
    sheet.setColumnWidth(COL_PCT, 80); sheet.setColumnWidth(COL_BAR, 170);
    sheet.getRange(2, COL_T1, n, TASKS).setHorizontalAlignment('center');
    sheet.getRange(2, COL_PCT, n, 1).setHorizontalAlignment('center').setNumberFormat('0%');
    sheet.getRange(2, 2, n, 1).setNumberFormat('MMM d, yyyy').setHorizontalAlignment('center');

    // Client dropdown (from Contacts) and start date picker
    var lr = h.listsRange(ssx, 'contacts');
    if (lr) {
      sheet.getRange(2, 1, n, 1).setDataValidation(SpreadsheetApp.newDataValidation()
        .requireValueInRange(lr, true).setAllowInvalid(true).build());
    }
    sheet.getRange(2, 2, n, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireDate()
      .setAllowInvalid(false).setHelpText('Pick a date from the calendar.').build());

    // % done and progress bar formulas
    var pct = [], bar = [];
    for (var r = 2; r <= n + 1; r++) {
      pct.push(['=IF(A' + r + '="","",COUNTIF(C' + r + ':N' + r + ',TRUE)/COLUMNS(C' + r + ':N' + r + '))']);
      bar.push(['=IF(A' + r + '="","",SPARKLINE(O' + r + ',{"charttype","bar";"max",1;"color1","#5FA87A"}))']);
    }
    sheet.getRange(2, COL_PCT, n, 1).setValues(pct);
    sheet.getRange(2, COL_BAR, n, 1).setValues(bar);

    // Sample row, only into an empty tab
    if (String(sheet.getRange(2, 1).getValue()).trim() === '') {
      var vals = [def.sample.client, soon(-10)];
      for (var t = 0; t < TASKS; t++) vals.push(t < def.sample.done);
      sheet.getRange(2, 1, 1, 2 + TASKS).setValues([vals]);
      sheet.getRange(2, 1).setFontColor('#888888');
    }

    // Checkboxes only on rows that have a client
    var clients = sheet.getRange(2, 1, n, 1).getValues();
    var lastClient = 1;
    for (var i = 0; i < clients.length; i++) {
      if (String(clients[i][0]).trim()) {
        sheet.getRange(i + 2, COL_T1, 1, TASKS).insertCheckboxes();
        lastClient = i + 2;
      }
    }

    sheet.setConditionalFormatRules([
      SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=C2=TRUE')
        .setBackground('#DDF0E4').setRanges([sheet.getRange(2, COL_T1, n, TASKS)]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=AND(LEN($A2)>0,$O2=1)')
        .setFontColor('#2E7D52').setBold(true).setRanges([sheet.getRange(2, 1, n, 1)]).build()
    ]);

    var gridRows = Math.min(n, Math.max(25, lastClient + 14));
    sheet.getRange(1, 1, gridRows + 1, COLS).setBorder(true, true, true, true, true, true, p.border, SOLID);
    sheet.getRange(1, 1).setNote('Pick a client from your Contacts. Tick the boxes as each step is done. Rename the task headers to match how you work.');
    h.setTabColor(sheet, def.color);
    return sheet;
  }

  // ---------- calendar ----------
  function buildCalendar(ssx) {
    var h = H(), p = h.P();
    var sheet = h.findOrCreate(ssx, h.MARKER.calendar, h.TITLE.calendar);
    var lists = h.listsSheet(ssx);
    try { sheet.getDataRange().breakApart(); } catch (e) {}
    sheet.clear();
    sheet.setConditionalFormatRules([]);
    sheet.setFrozenRows(0);
    if (sheet.getMaxColumns() < 9) sheet.insertColumnsAfter(sheet.getMaxColumns(), 9 - sheet.getMaxColumns());
    if (sheet.getMaxRows() < 24) sheet.insertRowsAfter(sheet.getMaxRows(), 24 - sheet.getMaxRows());
    try { sheet.setHiddenGridlines(true); } catch (e) {}
    sheet.getRange(1, 1, sheet.getMaxRows(), sheet.getMaxColumns())
      .setBackground('#FFFFFF').setFontFamily(h.cfg().FONT_FAMILY).setFontColor(p.body).setFontSize(10)
      .setVerticalAlignment('middle');
    [24, 150, 150, 150, 150, 150, 150, 150, 24].forEach(function (w, i) { sheet.setColumnWidth(i + 1, w); });

    sheet.setRowHeight(1, 14);
    sheet.getRange(2, 2, 1, 7).merge().setValue('Calendar').setFontSize(24).setFontWeight('bold').setFontColor(p.deep).setHorizontalAlignment('left');
    sheet.setRowHeight(2, 42);
    sheet.getRange(3, 2, 1, 7).merge().setValue('Follow-ups, deadlines, showings and closings in one view. Completed items are left out.')
      .setFontSize(11).setFontColor(p.muted).setHorizontalAlignment('left');
    sheet.setRowHeight(3, 24);

    // Month picker
    sheet.getRange(4, 2).setValue('Month to show:').setFontColor(p.muted).setHorizontalAlignment('right');
    var pick = sheet.getRange(4, 3);
    pick.setFormula('=DATE(YEAR(TODAY()),MONTH(TODAY()),1)').setNumberFormat('MMMM yyyy').setHorizontalAlignment('center')
      .setBackground('#FFF3C4').setFontWeight('bold').setBorder(true, true, true, true, false, false, '#E7D58A', SOLID);
    pick.setDataValidation(SpreadsheetApp.newDataValidation().requireDate().setAllowInvalid(false)
      .setHelpText('Type or pick any date in the month you want to see.').build());
    sheet.getRange(4, 4, 1, 5).merge().setValue('Type any date in another month to jump to it. Clear the cell and type =TODAY() to come back.')
      .setFontSize(9).setFontColor(p.muted).setHorizontalAlignment('left');
    sheet.setRowHeight(4, 30);

    sheet.getRange(5, 2, 1, 7).merge().setFormula('=TEXT($C$4,"mmmm yyyy")')
      .setFontSize(16).setFontWeight('bold').setFontColor(p.deep).setHorizontalAlignment('center');
    sheet.setRowHeight(5, 34);
    sheet.setRowHeight(6, 8);

    var days = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
    sheet.getRange(7, 2, 1, 7).setValues([days]).setBackground(p.lightBlue).setFontColor(p.deep)
      .setFontWeight('bold').setHorizontalAlignment('center');
    sheet.setRowHeight(7, 26);

    var base = 'DATE(YEAR($C$4),MONTH($C$4),1)';
    var L = lists ? "'" + lists.getName().replace(/'/g, "''") + "'!" : null;
    var rules = [];
    for (var w = 0; w < 6; w++) {
      var dr = 8 + 2 * w, er = dr + 1;
      var dateRow = [], evRow = [];
      for (var d = 0; d < 7; d++) {
        var colL = h.colLetter(2 + d);
        dateRow.push('=' + base + '-WEEKDAY(' + base + ')+1+' + (7 * w + d));
        evRow.push(L ? '=IFERROR(TEXTJOIN(CHAR(10),TRUE,FILTER(' + L + '$H$2:$H,' + L + '$G$2:$G=' + colL + dr + ')),"")' : '=""');
      }
      var dRange = sheet.getRange(dr, 2, 1, 7), eRange = sheet.getRange(er, 2, 1, 7);
      dRange.setFormulas([dateRow]).setNumberFormat('d').setFontSize(10).setFontWeight('bold').setFontColor(p.muted)
        .setBackground('#F7FAFD').setHorizontalAlignment('left').setVerticalAlignment('top');
      eRange.setFormulas([evRow]).setFontSize(9).setWrap(true).setVerticalAlignment('top').setHorizontalAlignment('left');
      sheet.setRowHeight(dr, 22); sheet.setRowHeight(er, 76);
      sheet.getRange(dr, 2, 2, 7).setBorder(true, true, true, true, true, false, p.border, SOLID);

      var tl = 'B' + dr;
      rules.push(SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=' + tl + '=TODAY()')
        .setBackground('#DDEAF7').setFontColor(p.deep).setRanges([dRange]).build());
      rules.push(SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=' + tl + '=TODAY()')
        .setBackground('#EEF5FC').setRanges([eRange]).build());
      rules.push(SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=MONTH(' + tl + ')<>MONTH($C$4)')
        .setFontColor('#B8C0CC').setRanges([dRange]).build());
      rules.push(SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=MONTH(' + tl + ')<>MONTH($C$4)')
        .setFontColor('#B8C0CC').setRanges([eRange]).build());
    }
    sheet.setConditionalFormatRules(rules);
    sheet.setRowHeight(20, 14);

    var maxC = sheet.getMaxColumns(), maxR = sheet.getMaxRows();
    sheet.getRange(1, 1, maxR, 1).setBackground(CANVAS);
    sheet.getRange(1, 9, maxR, maxC - 8).setBackground(CANVAS);
    if (maxR > 20) sheet.getRange(21, 1, maxR - 20, maxC).setBackground(CANVAS);
    h.setTabColor(sheet, '#4A90C2');
    return sheet;
  }

  // ---------- insights (charts) ----------
  function addChart(sheet, type, range, title, row, col, opts) {
    var b = sheet.newChart().setChartType(type).addRange(range).setNumHeaders(1)
      .setPosition(row, col, 0, 0)
      .setOption('title', title)
      .setOption('width', 585).setOption('height', 300)
      .setOption('backgroundColor', '#FFFFFF')
      .setOption('titleTextStyle', { color: '#1F4E79', fontSize: 14, bold: true });
    Object.keys(opts || {}).forEach(function (k) { b.setOption(k, opts[k]); });
    sheet.insertChart(b.build());
  }

  function buildInsights(ssx) {
    var h = H(), p = h.P();
    var sheet = h.findOrCreate(ssx, h.MARKER.insights, h.TITLE.insights);
    var lists = h.listsSheet(ssx);
    if (!lists) return sheet;
    try { sheet.getCharts().forEach(function (c) { sheet.removeChart(c); }); } catch (e) {}
    try { sheet.getDataRange().breakApart(); } catch (e) {}
    sheet.clear();
    if (sheet.getMaxColumns() < 14) sheet.insertColumnsAfter(sheet.getMaxColumns(), 14 - sheet.getMaxColumns());
    if (sheet.getMaxRows() < 40) sheet.insertRowsAfter(sheet.getMaxRows(), 40 - sheet.getMaxRows());
    try { sheet.setHiddenGridlines(true); } catch (e) {}
    sheet.getRange(1, 1, sheet.getMaxRows(), sheet.getMaxColumns())
      .setBackground('#FFFFFF').setFontFamily(h.cfg().FONT_FAMILY).setFontColor(p.body).setFontSize(10);
    sheet.setColumnWidth(1, 24);
    for (var c = 2; c <= 13; c++) sheet.setColumnWidth(c, 100);
    sheet.setColumnWidth(14, 24);

    sheet.setRowHeight(1, 14);
    sheet.getRange(2, 2, 1, 12).merge().setValue('Insights').setFontSize(24).setFontWeight('bold').setFontColor(p.deep).setHorizontalAlignment('left');
    sheet.setRowHeight(2, 42);
    sheet.getRange(3, 2, 1, 12).merge()
      .setValue('Charts update from your Contacts and Deals. If you add new options in Settings, run Real Estate AI > Create CRM tabs to refresh the chart categories.')
      .setFontSize(10).setFontColor(p.muted).setHorizontalAlignment('left');
    sheet.setRowHeight(3, 24);

    var meta = lists.getRange('W2:W4').getValues();
    var nS = Math.max(1, Number(meta[0][0]) || 1), nSrc = Math.max(1, Number(meta[1][0]) || 1), nT = Math.max(1, Number(meta[2][0]) || 1);
    var blue = '#4A90C2';
    var palette = ['#4A90C2', '#5FA87A', '#F8CBA4', '#C084A8', '#8AA2C0', '#E0A800', '#D08770', '#7A8699', '#B42318', '#2E7D52', '#1F4E79', '#9A3412'];

    addChart(sheet, Charts.ChartType.COLUMN, lists.getRange(1, 10, nS + 1, 2), 'Deals by stage', 5, 2,
      { legend: { position: 'none' }, colors: [blue] });
    addChart(sheet, Charts.ChartType.PIE, lists.getRange(1, 13, nSrc + 1, 2), 'Contacts by lead source', 5, 8,
      { pieHole: 0.5, colors: palette, legend: { position: 'right' } });
    addChart(sheet, Charts.ChartType.COLUMN, lists.getRange(1, 16, 13, 2), 'Commission earned by month (closed deals)', 22, 2,
      { legend: { position: 'none' }, colors: ['#5FA87A'] });
    addChart(sheet, Charts.ChartType.BAR, lists.getRange(1, 19, nT + 1, 2), 'Contacts by type', 22, 8,
      { legend: { position: 'none' }, colors: ['#8AA2C0'] });

    var maxC = sheet.getMaxColumns(), maxR = sheet.getMaxRows();
    sheet.getRange(1, 1, maxR, 1).setBackground(CANVAS);
    sheet.getRange(1, 14, maxR, maxC - 13).setBackground(CANVAS);
    h.setTabColor(sheet, '#1F4E79');
    return sheet;
  }

  // ---------- public ----------
  function build(ssx) {
    CHECKLISTS.forEach(function (def) { buildChecklist(ssx, def); });
    buildCalendar(ssx);
    buildInsights(ssx);
  }

  // After the Settings tab is replaced, re-link the client dropdown on the checklists.
  function refreshLinks(ssx) {
    var h = H();
    var lr = h.listsRange(ssx, 'contacts');
    if (!lr) return;
    CHECKLISTS.forEach(function (def) {
      var sheet = h.sheetFor(ssx, def.key);
      if (!sheet) return;
      sheet.getRange(2, 1, h.ROWS, 1).setDataValidation(SpreadsheetApp.newDataValidation()
        .requireValueInRange(lr, true).setAllowInvalid(true).build());
    });
  }

  // Picking a client on a checklist tab adds the checkboxes to that row; clearing it removes them.
  function handleEdit(e) {
    if (!e || !e.range) return;
    var r = e.range, sheet = r.getSheet(), ssx = e.source || H().ss();
    if (r.getColumn() > 1 || r.getLastColumn() < 1 || r.getLastRow() < 2) return;
    var h = H(), match = false;
    for (var i = 0; i < CHECKLISTS.length && !match; i++) {
      var s = h.sheetFor(ssx, CHECKLISTS[i].key);
      if (s && s.getSheetId() === sheet.getSheetId()) match = true;
    }
    if (!match) return;
    var first = Math.max(r.getRow(), 2);
    for (var row = first; row <= r.getLastRow(); row++) {
      var rg = sheet.getRange(row, COL_T1, 1, TASKS);
      if (String(sheet.getRange(row, 1).getValue()).trim()) {
        rg.insertCheckboxes();
      } else {
        rg.removeCheckboxes();
        rg.clearContent();
      }
    }
  }

  return { build: build, refreshLinks: refreshLinks, handleEdit: handleEdit };
})();