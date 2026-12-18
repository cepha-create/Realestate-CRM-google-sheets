// Polish.gs
// Premium look for the Hub: font size/color, bold address, borders, per-row
// Status dropdown (only rows that have data), colored defect lists, clipped
// fixed-height rows, and auto-styling of rows typed in by hand or written by
// the AI run.

var POLISH = { BODY: '#111827', GRAY: '#6B7280', NAVY: '#1F4E79', BORDER: '#D5DEE6' };

function polishStatusRule_() {
  var c = REAL_AI.CONFIG;
  return SpreadsheetApp.newDataValidation()
    .requireValueInList([c.STATUS_OK, c.STATUS_READY], true)
    .setAllowInvalid(true).build();
}

// Menu entry: re-style every row that has data.
function realAiRefreshFormatting() {
  polishHubRows();
  SpreadsheetApp.getActiveSpreadsheet().toast('Formatting refreshed.', 'Real Estate AI', 3);
}

// Style every row that has data; strip dropdowns from empty rows.
function polishHubRows(sheet) {
  sheet = sheet || REAL_AI.Sheet.getHub(SpreadsheetApp.getActiveSpreadsheet());
  if (!sheet) return;
  try { sheet.setHiddenGridlines(true); } catch (e) { /* ignore */ }

  var S = REAL_AI.Sheet;
  var addrCol = S.findHeaderColumn(sheet, 'Property Address');
  var statusCol = S.findHeaderColumn(sheet, 'Status');
  if (!addrCol) return;

  var maxRows = sheet.getMaxRows();
  var addr = sheet.getRange(1, addrCol, maxRows, 1).getValues();
  var last = 1;
  for (var i = 0; i < addr.length; i++) {
    if (String(addr[i][0]).trim()) last = i + 1;
  }

  for (var r = 2; r <= last; r++) polishHubRow(sheet, r);

  if (statusCol && maxRows > last) {
    sheet.getRange(last + 1, statusCol, maxRows - last, 1).clearDataValidations();
  }
}

// Cheap version used while a run is in progress: keep the row compact and clipped.
function polishHubRowLight_(sheet, row) {
  var lastCol = sheet.getLastColumn();
  sheet.getRange(row, 1, 1, lastCol)
    .setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP)
    .setVerticalAlignment('middle');
  sheet.setRowHeightsForced(row, 1, REAL_AI.CONFIG.HUB_DATA_ROW_HEIGHT);
}

// Full styling for one row. Called for typed rows, rebuilds, and finished AI runs.
function polishHubRow(sheet, row) {
  var S = REAL_AI.Sheet;
  var lastCol = sheet.getLastColumn();
  var addrCol = S.findHeaderColumn(sheet, 'Property Address');
  var statusCol = S.findHeaderColumn(sheet, 'Status');
  var runCol = S.findHeaderColumn(sheet, 'Last Run');
  var dfCol = S.findHeaderColumn(sheet, 'Defects Found');

  var isSample = runCol && String(sheet.getRange(row, runCol).getValue()) === 'SAMPLE DATA';
  var rg = sheet.getRange(row, 1, 1, lastCol);
  rg.setFontSize(11).setVerticalAlignment('middle')
    .setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP);
  rg.setBorder(true, true, true, true, true, true, POLISH.BORDER, SpreadsheetApp.BorderStyle.SOLID);
  if (!isSample) rg.setFontColor(POLISH.BODY);          // sample rows stay gray

  var mainCount = REAL_AI.CONFIG.HUB_MAIN_COLUMN_COUNT;
  if (lastCol > mainCount) {
    // long text columns: top-aligned so clipped lists start cleanly
    sheet.getRange(row, mainCount + 1, 1, lastCol - mainCount).setVerticalAlignment('top');
  }
  if (addrCol) sheet.getRange(row, addrCol).setFontWeight('bold');
  if (dfCol) sheet.getRange(row, dfCol).setHorizontalAlignment('center');
  if (statusCol) {
    var sc = sheet.getRange(row, statusCol);
    sc.setHorizontalAlignment('center');
    if (!sc.getDataValidation()) sc.setDataValidation(polishStatusRule_());
  }
  sheet.setRowHeightsForced(row, 1, REAL_AI.CONFIG.HUB_DATA_ROW_HEIGHT);
  prettifyDefectsCell_(sheet, row);
}

// Colored defect list: severity word bold + colored, title bold, page refs small gray.
function prettifyDefectsCell_(sheet, row) {
  var col = REAL_AI.Sheet.findHeaderColumn(sheet, 'Major Defects (with severity)');
  if (!col) return;
  var cell = sheet.getRange(row, col);
  var text = String(cell.getValue());
  if (text.indexOf('\u2022') === -1 || text.indexOf('\u00b7') === -1) return;

  var font = REAL_AI.CONFIG.FONT_FAMILY;
  var colors = { Critical: '#B42318', Major: '#B42318', Moderate: '#B54708', Minor: POLISH.NAVY };
  var st = function (size, bold, color) {
    return SpreadsheetApp.newTextStyle().setFontFamily(font).setFontSize(size)
      .setBold(bold).setForegroundColor(color).build();
  };
  var b = SpreadsheetApp.newRichTextValue().setText(text);
  b.setTextStyle(0, text.length, st(10, false, POLISH.BODY));

  var re = /\u2022\s*(Critical|Major|Moderate|Minor)\s*\u00b7\s*([^(:\n]+)/g, m;
  while ((m = re.exec(text)) !== null) {
    var sevEnd = m.index + m[0].indexOf(m[1]) + m[1].length;
    var titleStart = m.index + m[0].length - m[2].length;
    b.setTextStyle(m.index, sevEnd, st(10, true, colors[m[1]]));
    b.setTextStyle(titleStart, m.index + m[0].length, st(10, true, POLISH.BODY));
  }
  var pr = /\(p\. [^)]*\)/g;
  while ((m = pr.exec(text)) !== null) {
    b.setTextStyle(m.index, m.index + m[0].length, st(9, false, POLISH.GRAY));
  }
  cell.setRichTextValue(b.build());
}

// Runs automatically when someone types in the Hub. The dropdown and styling
// appear only once a row has data. (Do not press Run on this one.)
function polishOnEdit_(e) {
  if (!e || !e.range) return;
  var hub = REAL_AI.Sheet.getHub(e.source);
  var sheet = e.range.getSheet();
  if (!hub || sheet.getSheetId() !== hub.getSheetId()) return;

  var S = REAL_AI.Sheet;
  var addrCol = S.findHeaderColumn(sheet, 'Property Address');
  var clientCol = S.findHeaderColumn(sheet, 'Client Name');
  var statusCol = S.findHeaderColumn(sheet, 'Status');
  if (!addrCol || !clientCol) return;

  var first = Math.max(e.range.getRow(), 2);
  for (var r = first; r <= e.range.getLastRow(); r++) {
    var a = String(sheet.getRange(r, addrCol).getValue()).trim();
    var c = String(sheet.getRange(r, clientCol).getValue()).trim();
    if (a || c) polishHubRow(sheet, r);
    else if (statusCol) sheet.getRange(r, statusCol).clearDataValidations();
  }
}