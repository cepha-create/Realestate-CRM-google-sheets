// Crm.gs
// CRM tabs: Dashboard, Contacts, Follow-ups, Communication Log, Showings & Open
// Houses, Properties & Deals, Transactions & Deadlines, Referrals, Vendors.
// The extra tabs (Buyer/Seller Onboarding checklists, Calendar, Insights charts)
// are built in CrmExtras.gs. Idempotent (safe to re-run), never overwrites user
// rows, and finds tabs by hidden markers so users can rename them.
//
// Linked data: a hidden "_Lists" tab holds the contact names, property addresses,
// vendors, calendar events and chart data. Dropdowns and charts read from it.
//
// Settings link (works with the Sheet.gs named ranges, no rebuild needed):
//   SettingsCommissionRate, SettingsOverdueDays, SettingsCurrency and the
//   ListDealStage / ListContactType / ListLeadSource / ListStatus /
//   ListLeadTemperature dropdown lists.

var REAL_AI = REAL_AI || {};

REAL_AI.Crm = (function () {

  function ss() { return SpreadsheetApp.getActiveSpreadsheet(); }
  function cfg() { return REAL_AI.CONFIG; }
  function P() { return cfg().SETT_DESIGN; }

  var ROWS = 300;   // pre-formatted data rows per table tab
  var SOLID = SpreadsheetApp.BorderStyle.SOLID;
  var THICK = SpreadsheetApp.BorderStyle.SOLID_THICK;
  var DASH_NOTE = 'real_ai_dashboard_v2';      // older marker (a cell note), still recognised
  var DASH_META = 'real_ai_dashboard_layout';  // current marker (hidden developer metadata)
  var DASH_VERSION = 'v4';

  // Real rates are shown only once there is enough data to mean something.
  var MIN_CONTACTS = 10;
  var MIN_STAGE_SAMPLE = 5;
  var MIN_FINISHED_DEALS = 5;
  var FUNNEL_STAGES = ['Lead', 'Qualified', 'Appointment', 'Onboarded', 'Offer', 'Closed'];
  var VENDOR_TYPES = ['Lender', 'Title Company', 'Lawyer', 'Inspector', 'Appraiser', 'Surveyor', 'Insurance Agent',
    'Contractor', 'Plumber', 'Electrician', 'Stager', 'Photographer', 'Mover', 'Other'];

  var PILL = {
    blue: ['#DDEAF7', '#1F4E79'], green: ['#E3F1E8', '#2E7D52'], amber: ['#FFF3C4', '#7A5C00'],
    red: ['#FBDADA', '#B42318'], gray: ['#EEF1F4', '#4B5563'], orange: ['#FBE0CC', '#9A3412']
  };

  var MARKER = {
    dashboard: 'real_ai_crm_dashboard',
    contacts: 'real_ai_crm_contacts',
    followups: 'real_ai_crm_followups',
    commlog: 'real_ai_crm_commlog',
    showings: 'real_ai_crm_showings',
    properties: 'real_ai_crm_properties',
    transactions: 'real_ai_crm_transactions',
    referrals: 'real_ai_crm_referrals',
    vendors: 'real_ai_crm_vendors',
    buyeronb: 'real_ai_crm_buyer_onboarding',
    selleronb: 'real_ai_crm_seller_onboarding',
    calendar: 'real_ai_crm_calendar',
    insights: 'real_ai_crm_insights',
    lists: 'real_ai_crm_lists'
  };

  var TITLE = {
    dashboard: 'Dashboard',
    contacts: 'Contacts',
    followups: 'Follow-ups',
    commlog: 'Communication Log',
    showings: 'Showings & Open Houses',
    properties: 'Properties & Deals',
    transactions: 'Transactions & Deadlines',
    referrals: 'Referrals',
    vendors: 'Vendors',
    buyeronb: 'Buyer Onboarding',
    selleronb: 'Seller Onboarding',
    calendar: 'Calendar',
    insights: 'Insights',
    lists: '_Lists'
  };

  // Columns of the hidden _Lists tab used for dropdowns.
  var LISTCOL = { contacts: 'A', deals: 'B', vendors: 'C', lenders: 'D', inspectors: 'E' };

  function sheetFor(ssx, key) { return findSheet(ssx, MARKER[key], TITLE[key]); }

  // ---------- named ranges (created by Sheet.gs) ----------
  function nameOf(key, fallback) {
    try { return (REAL_AI.Sheet.NAMES && REAL_AI.Sheet.NAMES[key]) || fallback; } catch (e) { return fallback; }
  }
  function rateName() { return nameOf('commissionRate', 'SettingsCommissionRate'); }
  function currencyName() { return nameOf('currency', 'SettingsCurrency'); }
  function daysName() { return nameOf('overdueDays', 'SettingsOverdueDays'); }

  var LIST_NAMES = {
    'deal stage': 'ListDealStage',
    'contact type': 'ListContactType',
    'lead source': 'ListLeadSource',
    'status': 'ListStatus',
    'lead temperature': 'ListLeadTemperature'
  };
  function listName(key) {
    try { return (REAL_AI.Sheet.NAMES.lists && REAL_AI.Sheet.NAMES.lists[key]) || LIST_NAMES[key]; } catch (e) { return LIST_NAMES[key]; }
  }

  function hasName(ssx, name) {
    try { return !!ssx.getRangeByName(name); } catch (e) { return false; }
  }

  // ---------- small helpers ----------
  function normalizeHeader(v) { return String(v).trim().toLowerCase(); }

  function colLetter(n) {
    var s = '';
    while (n > 0) { var m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
    return s;
  }

  function findSheet(ssx, markerKey, fallbackTitle) {
    var metas = ssx.getDeveloperMetadata();
    for (var i = 0; i < metas.length; i++) {
      var m = metas[i];
      if (m.getKey() === markerKey) {
        var loc = m.getLocation();
        if (loc && loc.getSheet) { var s = loc.getSheet(); if (s) return s; }
      }
    }
    return ssx.getSheetByName(fallbackTitle) || null;
  }

  function tagSheet(sheet, markerKey) {
    var metas = sheet.getDeveloperMetadata();
    for (var i = 0; i < metas.length; i++) {
      if (metas[i].getKey() === markerKey) { try { metas[i].remove(); } catch (e) {} }
    }
    sheet.addDeveloperMetadata(markerKey, sheet.getSheetId().toString());
  }

  function findOrCreate(ssx, markerKey, title) {
    var sheet = findSheet(ssx, markerKey, title);
    if (!sheet) sheet = ssx.insertSheet(title);
    tagSheet(sheet, markerKey);
    return sheet;
  }

  function setTabColor(sheet, color) { try { sheet.setTabColor(color); } catch (e) {} }

  function findHeaderCol(sheet, headerName) {
    var lastCol = sheet.getLastColumn();
    if (lastCol < 1) return 0;
    var row1 = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
    var target = normalizeHeader(headerName);
    for (var i = 0; i < row1.length; i++) if (normalizeHeader(row1[i]) === target) return i + 1;
    return 0;
  }

  // Make the header row match the spec. New headers are inserted at their place in
  // the spec (before the next header that already exists), so existing data and
  // the user's own columns are kept.
  function syncHeaders(sheet, headers) {
    if (sheet.getLastRow() < 1 || sheet.getLastColumn() < 1) {
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      return;
    }
    headers.forEach(function (h, i) {
      var current = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(normalizeHeader);
      if (current.indexOf(normalizeHeader(h)) !== -1) return;
      var at = 0;
      for (var j = i + 1; j < headers.length && !at; j++) {
        var p = current.indexOf(normalizeHeader(headers[j]));
        if (p !== -1) at = p + 1;
      }
      if (at) {
        sheet.insertColumnBefore(at);
        sheet.getRange(1, at).setValue(h);
      } else {
        var next = sheet.getLastColumn() + 1;
        if (next > sheet.getMaxColumns()) sheet.insertColumnAfter(sheet.getMaxColumns());
        sheet.getRange(1, next).setValue(h);
      }
    });
  }

  // ---------- currency ----------
  function currencyCode(ssx) {
    var code = '';
    try { var r = ssx.getRangeByName(currencyName()); if (r) code = String(r.getValue() || ''); } catch (e) {}
    if (!code) { try { code = String(REAL_AI.Sheet.readSettings(ssx).currency || ''); } catch (e) {} }
    code = String(code || 'USD').toUpperCase().replace(/[^A-Z0-9]/g, '');
    return code || 'USD';
  }

  function currencySymbol(ssx) {
    var code = currencyCode(ssx || ss());
    var map = { USD: '$', CAD: '$', AUD: '$', GBP: '\u00a3', EUR: '\u20ac' };
    return map[code] || (code + ' ');
  }

  function moneyFmt(indent, ssx) { return '"' + (indent ? '  ' : '') + currencySymbol(ssx) + '"#,##0'; }

  function applyCurrencyFormats(ssx) {
    ssx = ssx || ss();
    var fmt = moneyFmt(false, ssx), fmtI = moneyFmt(true, ssx);
    specs().forEach(function (spec) {
      if (!spec.money) return;
      var sheet = findSheet(ssx, spec.marker, spec.title);
      if (!sheet) return;
      spec.money.forEach(function (h) {
        var c = findHeaderCol(sheet, h);
        if (c) sheet.getRange(2, c, ROWS, 1).setNumberFormat(fmt);
      });
    });
    var dash = sheetFor(ssx, 'dashboard');
    if (dash && isCurrentDashboard(dash)) {
      [5, 8, 11].forEach(function (c) { dash.getRange(6, c).setNumberFormat(fmtI); });
      dash.getRange('F29:F30').setNumberFormat(fmt);
      dash.getRange('D40:D52').setNumberFormat(fmt);
      dash.getRange('F40:F52').setNumberFormat(fmt);
    }
  }

  // ---------- commission / overdue expressions ----------
  function commissionRatePct() {
    var v = 2.5;
    try { v = Number(REAL_AI.Sheet.readSettings(ss()).commissionRate); } catch (e) {}
    if (!isFinite(v) || v <= 0) v = 2.5;
    if (v < 1) v = v * 100;
    return v;
  }

  function fractionExpr(ssx) {
    if (hasName(ssx, rateName())) {
      var n = rateName();
      return 'IF(N(' + n + ')<=0,0.025,IF(' + n + '<1,' + n + ',' + n + '/100))';
    }
    return String(commissionRatePct() / 100);
  }

  function percentExpr(ssx) {
    if (hasName(ssx, rateName())) {
      var n = rateName();
      return 'IF(N(' + n + ')<=0,2.5,IF(' + n + '<1,' + n + '*100,' + n + '))';
    }
    return String(commissionRatePct());
  }

  function overdueDaysExpr(ssx) { return hasName(ssx, daysName()) ? daysName() : '14'; }
  function overdueDaysCf(ssx) { return hasName(ssx, daysName()) ? 'INDIRECT("' + daysName() + '")' : '14'; }

  function lastDataRow(sheet, n) {
    var v = sheet.getRange(2, 1, n, 2).getValues();
    var last = 1;
    for (var i = 0; i < v.length; i++) if (String(v[i][0]).trim() || String(v[i][1]).trim()) last = i + 2;
    return last;
  }

  // ---------- hidden _Lists tab (dropdown, calendar and chart data) ----------
  function listsSheet(ssx) { return sheetFor(ssx, 'lists'); }

  function listsRange(ssx, key) {
    var sh = listsSheet(ssx);
    var col = LISTCOL[key];
    if (!sh || !col) return null;
    return sh.getRange(col + '2:' + col + (ROWS + 1));
  }

  // "'Sheet name'!X2:X" for a column of a table tab, or null if it is missing.
  function R(sheet, header) {
    if (!sheet) return null;
    var c = findHeaderCol(sheet, header);
    if (!c) return null;
    var L = colLetter(c);
    return "'" + sheet.getName().replace(/'/g, "''") + "'!" + L + '2:' + L;
  }

  function buildLists(ssx) {
    var sh = findOrCreate(ssx, MARKER.lists, TITLE.lists);
    findOrCreate(ssx, MARKER.dashboard, TITLE.dashboard);   // must exist for the month links below
    sh.clear();

    var cont = sheetFor(ssx, 'contacts'), deals = sheetFor(ssx, 'properties'), vend = sheetFor(ssx, 'vendors');
    var fups = sheetFor(ssx, 'followups'), trans = sheetFor(ssx, 'transactions'), show = sheetFor(ssx, 'showings');
    var dash = sheetFor(ssx, 'dashboard');

    var heads = { A1: 'Contacts', B1: 'Properties', C1: 'Vendors', D1: 'Lenders', E1: 'Inspectors',
      G1: 'Event date', H1: 'Event', J1: 'Stage', K1: 'Deals', M1: 'Lead source', N1: 'Contacts',
      P1: 'Month', Q1: 'Commission', S1: 'Type', T1: 'Contacts', W1: 'Chart rows' };
    Object.keys(heads).forEach(function (k) { sh.getRange(k).setValue(heads[k]); });
    sh.getRange('A1:W1').setFontWeight('bold');

    function setF(a1, f) { sh.getRange(a1).setFormula(f); }

    // Dropdown sources
    var fn = R(cont, 'First Name'), ln = R(cont, 'Last Name');
    if (fn && ln) {
      setF('A2', '=IFERROR(FILTER(ARRAYFORMULA(TRIM(' + fn + '&" "&' + ln + ')),ARRAYFORMULA(LEN(TRIM(' + fn + '&' + ln + '))>0)),"")');
    }
    var addr = R(deals, 'Property Address');
    if (addr) setF('B2', '=IFERROR(FILTER(' + addr + ',' + addr + '<>""),"")');
    var vc = R(vend, 'Company'), vt = R(vend, 'Type');
    if (vc) setF('C2', '=IFERROR(FILTER(' + vc + ',' + vc + '<>""),"")');
    if (vc && vt) {
      setF('D2', '=IFERROR(FILTER(' + vc + ',' + vt + '="Lender"),"")');
      setF('E2', '=IFERROR(FILTER(' + vc + ',' + vt + '="Inspector"),"")');
    }

    // Calendar events: follow-ups, deadlines, showings, closings
    var parts = [];
    var fN = R(fups, 'Contact'), fD = R(fups, 'Next Follow-up'), fS = R(fups, 'Status');
    if (fN && fD && fS) parts.push('IFERROR(FILTER({' + fD + ',"Follow-up: "&' + fN + '},' + fD + '<>"",' + fS + '<>"Done"),{"",""})');
    var tN = R(trans, 'Deal / Property'), tM = R(trans, 'Milestone'), tD = R(trans, 'Date'), tS = R(trans, 'Status');
    if (tN && tM && tD && tS) parts.push('IFERROR(FILTER({' + tD + ',' + tM + '&" - "&' + tN + '},' + tD + '<>"",' + tS + '<>"Completed"),{"",""})');
    var sT = R(show, 'Type'), sD = R(show, 'Date'), sP = R(show, 'Property');
    if (sT && sD && sP) parts.push('IFERROR(FILTER({' + sD + ',' + sT + '&": "&' + sP + '},' + sD + '<>""),{"",""})');
    var dA = R(deals, 'Property Address'), dS = R(deals, 'Deal Stage'), dC = R(deals, 'Closing Date'), dF = R(deals, 'Follow-up Date');
    if (dA && dS && dC) parts.push('IFERROR(FILTER({' + dC + ',"Closing: "&' + dA + '},' + dC + '<>"",' + dS + '<>"Closed",' + dS + '<>"Lost"),{"",""})');
    if (dA && dF) parts.push('IFERROR(FILTER({' + dF + ',"Deal follow-up: "&' + dA + '},' + dF + '<>""),{"",""})');
    if (parts.length) setF('G2', '=ARRAYFORMULA({' + parts.join(';') + '})');

    // Chart data (sized to the current dropdown lists; charts read these rows)
    var stages = REAL_AI.Sheet.readList(ssx, 'Deal Stage', ['Prospect', 'Showing', 'Offer', 'Under Contract', 'Closed', 'Lost']);
    var sources = REAL_AI.Sheet.readList(ssx, 'Lead Source', ['Zillow', 'Realtor.com', 'Referral', 'Sign', 'Open House', 'Social', 'Other']);
    var types = REAL_AI.Sheet.readList(ssx, 'Contact Type', ['Buyer', 'Seller', 'Lead', 'Referral', 'Vendor']);
    var stageRng = R(deals, 'Deal Stage'), srcRng = R(cont, 'Source'), typeRng = R(cont, 'Type');

    function nameCell(listKey, i, fallback) {
      return hasName(ssx, listName(listKey)) ? '=IFERROR(INDEX(' + listName(listKey) + ',' + (i + 1) + '),"")' : fallback;
    }
    function block(listKey, fallbackArr, countRng, nameCol, countCol) {
      var out = [];
      for (var i = 0; i < fallbackArr.length; i++) {
        var row = 2 + i;
        out.push([nameCell(listKey, i, fallbackArr[i]),
          countRng ? '=IF(' + nameCol + row + '="","",COUNTIF(' + countRng + ',' + nameCol + row + '))' : '=0']);
      }
      return out;
    }
    var bStage = block('deal stage', stages, stageRng, 'J', 'K');
    sh.getRange(2, 10, bStage.length, 2).setValues(bStage);
    var bSrc = block('lead source', sources, srcRng, 'M', 'N');
    sh.getRange(2, 13, bSrc.length, 2).setValues(bSrc);
    var bType = block('contact type', types, typeRng, 'S', 'T');
    sh.getRange(2, 19, bType.length, 2).setValues(bType);

    var months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
    var mrows = months.map(function (m, k) { return [m, "='" + dash.getName().replace(/'/g, "''") + "'!F" + (40 + k)]; });
    sh.getRange(2, 16, 12, 2).setValues(mrows);

    sh.getRange('W2:W4').setValues([[stages.length], [sources.length], [types.length]]);

    try { sh.hideSheet(); } catch (e) { /* cannot hide the active sheet; harmless */ }
    return sh;
  }

  // ---------- dropdowns ----------
  function rangeHasValues(rng) {
    try {
      var v = rng.getValues();
      for (var i = 0; i < v.length; i++) for (var j = 0; j < v[i].length; j++) if (String(v[i][j]).trim() !== '') return true;
    } catch (e) {}
    return false;
  }

  // dd.lists  = read from the hidden _Lists tab (contacts, deals, lenders, ...)
  // dd.named  = read from a Settings list (edits apply at once)
  // dd.list   = fixed fallback list
  function listRule(ssx, dd) {
    var rng = null;
    if (dd.lists) {
      rng = listsRange(ssx, dd.lists);
      if (!rng) return null;
    } else if (dd.named) {
      try { rng = ssx.getRangeByName(dd.named); } catch (e) { rng = null; }
      if (rng && !rangeHasValues(rng)) rng = null;
    }
    var b = SpreadsheetApp.newDataValidation();
    if (rng) b.requireValueInRange(rng, true); else b.requireValueInList(dd.list || [], true);
    return b.setAllowInvalid(true).build();   // wrong text is flagged, not blocked
  }

  function applyDropdowns(ssx, sheet, spec) {
    (spec.dropdowns || []).forEach(function (dd) {
      var c = findHeaderCol(sheet, dd.col);
      if (!c) return;
      var rule = listRule(ssx, dd);
      if (rule) sheet.getRange(2, c, ROWS, 1).setDataValidation(rule);
    });
  }

  // ---------- table definitions ----------
  function specs() {
    return [
      {
        key: 'contacts', marker: MARKER.contacts, title: TITLE.contacts, tabColor: '#4A90C2',
        headers: ['Type', 'First Name', 'Last Name', 'Phone', 'Email', 'Source', 'Temperature', 'Status', 'Funnel Stage', 'Budget', 'Deals Closed', 'Volume', 'Referrals Made', 'Notes'],
        widths: { 'Type': 100, 'First Name': 120, 'Last Name': 130, 'Phone': 130, 'Email': 230, 'Source': 120, 'Temperature': 110, 'Status': 110, 'Funnel Stage': 130, 'Budget': 120, 'Deals Closed': 110, 'Volume': 130, 'Referrals Made': 120, 'Notes': 300 },
        wrap: ['Notes'], money: ['Budget', 'Volume'],
        center: ['Type', 'Temperature', 'Status', 'Funnel Stage', 'Deals Closed', 'Referrals Made'],
        computed: ['Deals Closed', 'Volume', 'Referrals Made'],
        dropdowns: [
          { col: 'Type', named: listName('contact type'), list: ['Buyer', 'Seller', 'Lead', 'Referral', 'Vendor'] },
          { col: 'Source', named: listName('lead source'), list: ['Zillow', 'Realtor.com', 'Referral', 'Sign', 'Open House', 'Social', 'Other'] },
          { col: 'Temperature', named: listName('lead temperature'), list: ['Hot', 'Warm', 'Cold'] },
          { col: 'Status', named: listName('status'), list: ['Active', 'Pending', 'Closed', 'Nurture', 'Lost'] },
          { col: 'Funnel Stage', list: FUNNEL_STAGES }
        ],
        pills: {
          'Type': { Buyer: 'blue', Seller: 'green', Lead: 'amber', Referral: 'gray', Vendor: 'gray' },
          'Temperature': { Hot: 'red', Warm: 'amber', Cold: 'blue' },
          'Status': { Active: 'green', Pending: 'amber', Closed: 'blue', Nurture: 'gray', Lost: 'red' },
          'Funnel Stage': { Lead: 'gray', Qualified: 'blue', Appointment: 'amber', Onboarded: 'orange', Offer: 'green', Closed: 'green' }
        }
      },
      {
        key: 'followups', marker: MARKER.followups, title: TITLE.followups, tabColor: '#5FA87A',
        headers: ['Contact', 'Next Follow-up', 'Last Contact', 'Cadence', 'Status'],
        widths: { 'Contact': 220, 'Next Follow-up': 140, 'Last Contact': 140, 'Cadence': 120, 'Status': 120 },
        dates: ['Next Follow-up', 'Last Contact'], center: ['Cadence', 'Status'],
        dropdowns: [{ col: 'Contact', lists: 'contacts' },
          { col: 'Cadence', list: ['Daily', 'Weekly', 'Bi-weekly', 'Monthly', 'Quarterly'] },
          { col: 'Status', list: ['Done', 'Scheduled', 'Overdue'] }],
        pills: { 'Status': { Done: 'green', Scheduled: 'blue', Overdue: 'red' } },
        overdue: { col: 'Next Follow-up', status: 'Status', done: 'Done' },
        stale: { col: 'Last Contact', status: 'Status', done: 'Done' }
      },
      {
        key: 'commlog', marker: MARKER.commlog, title: TITLE.commlog, tabColor: '#F8CBA4',
        headers: ['Date', 'Contact', 'Channel', 'Summary', 'Next Step'],
        widths: { 'Date': 120, 'Contact': 220, 'Channel': 120, 'Summary': 320, 'Next Step': 240 },
        dates: ['Date'], wrap: ['Summary', 'Next Step'], center: ['Channel'],
        dropdowns: [{ col: 'Contact', lists: 'contacts' },
          { col: 'Channel', list: ['Phone', 'Email', 'Text', 'In-Person', 'Video'] }],
        pills: { 'Channel': { Phone: 'blue', Email: 'gray', Text: 'green', 'In-Person': 'amber', Video: 'orange' } }
      },
      {
        key: 'showings', marker: MARKER.showings, title: TITLE.showings, tabColor: '#8AA2C0',
        headers: ['Type', 'Date', 'Property', 'Client', 'Visitors', 'Feedback'],
        widths: { 'Type': 140, 'Date': 120, 'Property': 240, 'Client': 200, 'Visitors': 90, 'Feedback': 320 },
        dates: ['Date'], wrap: ['Feedback'], center: ['Type', 'Visitors'],
        dropdowns: [{ col: 'Type', list: ['Buyer Showing', 'Listing Showing', 'Open House'] },
          { col: 'Property', lists: 'deals' },
          { col: 'Client', lists: 'contacts' }],
        pills: { 'Type': { 'Buyer Showing': 'blue', 'Listing Showing': 'green', 'Open House': 'amber' } }
      },
      {
        key: 'properties', marker: MARKER.properties, title: TITLE.properties, tabColor: '#1F4E79', deals: true,
        headers: ['Property Address', 'Client Name', 'Deal Stage', 'Purchase Price', 'Commission', 'Follow-up Date', 'Closing Date', 'Lender', 'Inspector', 'Inspection PDF Link', 'AI Analysis Status', 'Repair Range', 'Notes'],
        widths: { 'Property Address': 230, 'Client Name': 200, 'Deal Stage': 130, 'Purchase Price': 130, 'Commission': 120, 'Follow-up Date': 130, 'Closing Date': 130, 'Lender': 190, 'Inspector': 190, 'Inspection PDF Link': 200, 'AI Analysis Status': 140, 'Repair Range': 150, 'Notes': 280 },
        dates: ['Follow-up Date', 'Closing Date'], money: ['Purchase Price', 'Commission'], wrap: ['Notes'],
        center: ['Deal Stage', 'AI Analysis Status'],
        dropdowns: [
          { col: 'Client Name', lists: 'contacts' },
          { col: 'Deal Stage', named: listName('deal stage'), list: ['Prospect', 'Showing', 'Offer', 'Under Contract', 'Closed', 'Lost'] },
          { col: 'Lender', lists: 'lenders' },
          { col: 'Inspector', lists: 'inspectors' }
        ],
        needDate: { stageCol: 'Deal Stage', stageVal: 'Closed', dateCol: 'Closing Date',
          note: 'Enter the date the deal closed. It is filled in automatically when you set the stage to Closed, and it decides which month the deal counts in on the Dashboard.' },
        pills: {
          'Deal Stage': { Prospect: 'gray', Showing: 'blue', Offer: 'amber', 'Under Contract': 'orange', Closed: 'green', Lost: 'red' },
          'AI Analysis Status': { Done: 'green', Error: 'red', Ready: 'blue' }
        }
      },
      {
        key: 'transactions', marker: MARKER.transactions, title: TITLE.transactions, tabColor: '#D08770',
        headers: ['Deal / Property', 'Milestone', 'Date', 'Status', 'Notes'],
        widths: { 'Deal / Property': 260, 'Milestone': 180, 'Date': 130, 'Status': 120, 'Notes': 300 },
        dates: ['Date'], wrap: ['Notes'], center: ['Status'],
        dropdowns: [{ col: 'Deal / Property', lists: 'deals' },
                    { col: 'Milestone', list: ['Deposit Due', 'Inspection Period', 'Financing', 'Appraisal', 'Title / Survey', 'Insurance', 'Walk-through', 'Closing', 'Possession', 'Other'] },
          { col: 'Status', list: ['Open', 'Completed', 'Overdue'] }],
        pills: { 'Status': { Open: 'blue', Completed: 'green', Overdue: 'red' } },
        overdue: { col: 'Date', status: 'Status', done: 'Completed' }
      },
      {
        key: 'referrals', marker: MARKER.referrals, title: TITLE.referrals, tabColor: '#C084A8',
        headers: ['Referred By', 'Referred Person', 'Referral Date', 'Client Type', 'Status', 'Result', 'Notes'],
        widths: { 'Referred By': 220, 'Referred Person': 200, 'Referral Date': 130, 'Client Type': 120, 'Status': 110, 'Result': 130, 'Notes': 300 },
        dates: ['Referral Date'], wrap: ['Notes'], center: ['Client Type', 'Status', 'Result'],
        dropdowns: [{ col: 'Referred By', lists: 'contacts' },
          { col: 'Client Type', list: ['Buyer', 'Seller'] },
          { col: 'Status', list: ['Open', 'Closed'] },
          { col: 'Result', list: ['Successful', 'Pending', 'No deal'] }],
        pills: {
          'Client Type': { Buyer: 'blue', Seller: 'green' },
          'Status': { Open: 'blue', Closed: 'gray' },
          'Result': { Successful: 'green', Pending: 'amber', 'No deal': 'red' }
        }
      },
      {
        key: 'vendors', marker: MARKER.vendors, title: TITLE.vendors, tabColor: '#7A8699',
        headers: ['Company', 'Contact Name', 'Type', 'Phone', 'Email', 'Rating', 'Last Used', 'Notes'],
        widths: { 'Company': 230, 'Contact Name': 170, 'Type': 150, 'Phone': 130, 'Email': 220, 'Rating': 110, 'Last Used': 130, 'Notes': 300 },
        dates: ['Last Used'], wrap: ['Notes'], center: ['Type', 'Rating'],
        dropdowns: [{ col: 'Type', list: VENDOR_TYPES },
          { col: 'Rating', list: ['\u2605\u2605\u2605\u2605\u2605', '\u2605\u2605\u2605\u2605', '\u2605\u2605\u2605', '\u2605\u2605', '\u2605'] }],
        pills: {}
      }
    ];
  }

  function specByKey(key) {
    var all = specs();
    for (var i = 0; i < all.length; i++) if (all[i].key === key) return all[i];
    return null;
  }

  // Fill a column with a formula per row. Only fills empty cells or cells that
  // already hold a formula; amounts the user typed over are kept.
  function fillFormulaColumn(sheet, col, builder) {
    var rg = sheet.getRange(2, col, ROWS, 1);
    var fs = rg.getFormulas(), vs = rg.getValues(), out = [];
    for (var i = 0; i < ROWS; i++) {
      if (fs[i][0] || vs[i][0] === '') out.push([builder(i + 2)]);
      else out.push([vs[i][0]]);
    }
    rg.setValues(out);
  }

  // Commission = price x the Settings rate (named range, so Settings edits apply at once).
  function applyCommission(ssx, sheet) {
    var pc = findHeaderCol(sheet, 'Purchase Price'), cc = findHeaderCol(sheet, 'Commission');
    if (!pc || !cc) return;
    var frac = fractionExpr(ssx), pL = colLetter(pc);
    fillFormulaColumn(sheet, cc, function (row) {
      return '=IF(ISNUMBER(' + pL + row + '),ROUND(' + pL + row + '*' + frac + ',2),"")';
    });
  }

  // Contacts: Deals Closed, Volume and Referrals Made fill in from the other tabs.
  function applyComputed(ssx, sheet, spec) {
    if (!spec.computed) return;
    var fC = findHeaderCol(sheet, 'First Name'), lC = findHeaderCol(sheet, 'Last Name');
    if (!fC || !lC) return;
    var deals = sheetFor(ssx, 'properties'), refs = sheetFor(ssx, 'referrals');
    var dClient = R(deals, 'Client Name'), dStage = R(deals, 'Deal Stage'), dPrice = R(deals, 'Purchase Price');
    var rBy = R(refs, 'Referred By');
    var f = colLetter(fC), l = colLetter(lC);
    spec.computed.forEach(function (h) {
      var c = findHeaderCol(sheet, h);
      if (!c) return;
      fillFormulaColumn(sheet, c, function (row) {
        var name = 'TRIM(' + f + row + '&" "&' + l + row + ')';
        var body = '""';
        if (h === 'Deals Closed' && dClient && dStage) body = 'COUNTIFS(' + dClient + ',' + name + ',' + dStage + ',"Closed")';
        if (h === 'Volume' && dClient && dStage && dPrice) body = 'SUMIFS(' + dPrice + ',' + dClient + ',' + name + ',' + dStage + ',"Closed")';
        if (h === 'Referrals Made' && rBy) body = 'COUNTIFS(' + rBy + ',' + name + ')';
        return '=IF(LEN(' + f + row + '&' + l + row + ')=0,"",' + body + ')';
      });
      sheet.getRange(2, c, ROWS, 1).setFontColor(P().muted);
    });
  }

  // ---------- table tabs ----------
  function createTable(ssx, spec) {
    var sheet = findOrCreate(ssx, spec.marker, spec.title);
    syncHeaders(sheet, spec.headers);
    return sheet;
  }

  function buildCrmTable(ssx, spec) {
    var p = P();
    var sheet = findOrCreate(ssx, spec.marker, spec.title);
    syncHeaders(sheet, spec.headers);

    if (sheet.getMaxRows() < ROWS + 1) sheet.insertRowsAfter(sheet.getMaxRows(), ROWS + 1 - sheet.getMaxRows());
    var lastCol = sheet.getLastColumn();
    var n = ROWS;
    try { sheet.setHiddenGridlines(true); } catch (e) {}
    sheet.getRange(1, 1, sheet.getMaxRows(), sheet.getMaxColumns()).setFontFamily(cfg().FONT_FAMILY);

    // Body
    var data = sheet.getRange(2, 1, n, lastCol);
    data.setBackground(null).setFontSize(10).setFontColor(p.body).setFontWeight('normal')
      .setVerticalAlignment('middle').setHorizontalAlignment('left')
      .setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP);
    data.setBorder(false, false, false, false, false, false);
    sheet.setRowHeights(2, n, 34);

    // Header
    sheet.getRange(1, 1, 1, lastCol).setBackground(p.lightBlue).setFontColor(p.deep)
      .setFontWeight('bold').setFontSize(10).setVerticalAlignment('middle')
      .setHorizontalAlignment('left').setWrap(true);
    sheet.setRowHeight(1, 40);
    sheet.setFrozenRows(1);

    // Per-column widths, formats, alignment
    var heads = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(function (h) { return String(h).trim(); });
    function has(list, h) { return (list || []).indexOf(h) !== -1; }
    var money = moneyFmt(false, ssx);
    heads.forEach(function (h, i) {
      var c = i + 1, col = sheet.getRange(2, c, n, 1), hc = sheet.getRange(1, c);
      sheet.setColumnWidth(c, (spec.widths && spec.widths[h]) || 120);
      if (has(spec.dates, h)) col.setNumberFormat('MMM d, yyyy');
      if (has(spec.money, h)) col.setNumberFormat(money);
      if (has(spec.pct, h)) col.setNumberFormat('0"%"');
      var align = (has(spec.center, h) || has(spec.dates, h) || has(spec.pct, h)) ? 'center' : (has(spec.money, h) ? 'right' : null);
      if (align) { col.setHorizontalAlignment(align); hc.setHorizontalAlignment(align); }
      if (has(spec.wrap, h)) col.setWrap(true);
    });

    // Dropdowns (linked to Settings lists and to the hidden _Lists tab)
    applyDropdowns(ssx, sheet, spec);

    // Dates: calendar picker (double-click the cell or press Enter) and no free text.
    (spec.dates || []).forEach(function (h) {
      var c = findHeaderCol(sheet, h);
      if (!c) return;
      var dRule = SpreadsheetApp.newDataValidation().requireDate()
        .setAllowInvalid(false)
        .setHelpText('Pick a date from the calendar (double-click the cell) or type it, for example 10/15/2026.')
        .build();
      sheet.getRange(2, c, n, 1).setDataValidation(dRule);
    });

    // Conditional formatting
    var rules = [];
    (spec.dates || []).forEach(function (h) {
      var c = findHeaderCol(sheet, h);
      if (!c) return;
      var L = colLetter(c);
      rules.push(SpreadsheetApp.newConditionalFormatRule()
        .whenFormulaSatisfied('=AND(LEN($' + L + '2)>0,NOT(ISNUMBER($' + L + '2)))')
        .setBackground(PILL.red[0]).setFontColor(PILL.red[1]).setRanges([sheet.getRange(2, c, n, 1)]).build());
    });
    Object.keys(spec.pills || {}).forEach(function (h) {
      var c = findHeaderCol(sheet, h);
      if (!c) return;
      var rg = sheet.getRange(2, c, n, 1), map = spec.pills[h];
      Object.keys(map).forEach(function (v) {
        var col = PILL[map[v]];
        rules.push(SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(v)
          .setBackground(col[0]).setFontColor(col[1]).setRanges([rg]).build());
      });
      // Options the user adds or renames on Settings still show as a (gray) pill.
      rules.push(SpreadsheetApp.newConditionalFormatRule()
        .whenFormulaSatisfied('=LEN($' + colLetter(c) + '2)>0')
        .setBackground(PILL.gray[0]).setFontColor(PILL.gray[1]).setRanges([rg]).build());
    });
    if (spec.overdue) {
      var dc = findHeaderCol(sheet, spec.overdue.col), sc = findHeaderCol(sheet, spec.overdue.status);
      if (dc && sc) {
        var dL = colLetter(dc), sL = colLetter(sc);
        rules.push(SpreadsheetApp.newConditionalFormatRule()
          .whenFormulaSatisfied('=AND(ISNUMBER($' + dL + '2),$' + dL + '2<TODAY(),$' + sL + '2<>"' + spec.overdue.done + '")')
          .setFontColor('#B42318').setBold(true).setRanges([sheet.getRange(2, dc, n, 1)]).build());
      }
    }
    if (spec.stale) {
      var lc = findHeaderCol(sheet, spec.stale.col), ls = findHeaderCol(sheet, spec.stale.status);
      if (lc && ls) {
        var lL = colLetter(lc), lsL = colLetter(ls);
        rules.push(SpreadsheetApp.newConditionalFormatRule()
          .whenFormulaSatisfied('=AND(ISNUMBER($' + lL + '2),$' + lL + '2<TODAY()-' + overdueDaysCf(ssx) + ',$' + lsL + '2<>"' + spec.stale.done + '")')
          .setFontColor('#B42318').setBold(true).setRanges([sheet.getRange(2, lc, n, 1)]).build());
      }
    }
    if (spec.needDate) {
      var nsc = findHeaderCol(sheet, spec.needDate.stageCol), ndc = findHeaderCol(sheet, spec.needDate.dateCol);
      if (nsc && ndc) {
        rules.push(SpreadsheetApp.newConditionalFormatRule()
          .whenFormulaSatisfied('=AND($' + colLetter(nsc) + '2="' + spec.needDate.stageVal + '",$' + colLetter(ndc) + '2="")')
          .setBackground(PILL.amber[0]).setRanges([sheet.getRange(2, ndc, n, 1)]).build());
        try { sheet.getRange(1, ndc).setNote(spec.needDate.note); } catch (e) {}
      }
    }
    rules.push(SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=AND(LEN($A2&$B2)>0,ISEVEN(ROW()))')
      .setBackground(p.banded).setRanges([sheet.getRange(2, 1, n, lastCol)]).build());
    sheet.setConditionalFormatRules(rules);

    // Light grid around the header and the rows in use (plus a few spare rows)
    var last = lastDataRow(sheet, n);
    var gridRows = Math.min(n, Math.max(25, last + 14));
    sheet.getRange(1, 1, gridRows + 1, lastCol).setBorder(true, true, true, true, true, true, p.border, SOLID);

    if (spec.deals) applyCommission(ssx, sheet);
    applyComputed(ssx, sheet, spec);

    setTabColor(sheet, spec.tabColor || '#7A8699');
    return sheet;
  }

  // ---------- dashboard ----------
  function put(sheet, r, c, span, content, o) {
    o = o || {};
    var rg = sheet.getRange(r, c, 1, span);
    if (span > 1) rg.merge();
    var cell = sheet.getRange(r, c);
    if (typeof content === 'string' && content.charAt(0) === '=') cell.setFormula(content);
    else cell.setValue(content);
    if (o.fmt) rg.setNumberFormat(o.fmt);
    if (o.align) rg.setHorizontalAlignment(o.align);
    if (o.size) rg.setFontSize(o.size);
    if (o.bold) rg.setFontWeight('bold');
    if (o.color) rg.setFontColor(o.color);
    return rg;
  }

  function band(sheet, r, c, span, text) {
    var rg = put(sheet, r, c, span, text, { align: 'left', size: 11, bold: true, color: P().deep });
    rg.setBackground(P().lightBlue);
    sheet.setRowHeight(r, 28);
  }

  // hint may be plain text or a formula (starts with "=").
  function kpi(sheet, r, c, label, formula, hint, fmt, accent) {
    var p = P();
    var card = sheet.getRange(r, c, 3, 2);
    card.setBackground('#FFFFFF');
    var lab = sheet.getRange(r, c, 1, 2).merge();
    var val = sheet.getRange(r + 1, c, 1, 2).merge();
    var hnt = sheet.getRange(r + 2, c, 1, 2).merge();
    sheet.getRange(r, c).setValue('  ' + label);
    sheet.getRange(r + 1, c).setFormula(formula);
    if (String(hint).charAt(0) === '=') sheet.getRange(r + 2, c).setFormula(hint);
    else sheet.getRange(r + 2, c).setValue('  ' + hint);
    lab.setFontSize(10).setFontColor(p.muted).setHorizontalAlignment('left').setVerticalAlignment('bottom');
    val.setFontSize(24).setFontWeight('bold').setFontColor(p.deep).setHorizontalAlignment('left').setNumberFormat(fmt);
    hnt.setFontSize(9).setFontColor(p.muted).setHorizontalAlignment('left').setVerticalAlignment('top');
    card.setBorder(true, true, true, true, false, false, p.border, SOLID);
    lab.setBorder(true, null, null, null, null, null, accent, THICK);
    sheet.setRowHeight(r, 26); sheet.setRowHeight(r + 1, 42); sheet.setRowHeight(r + 2, 24);
  }

  // One quick link, one column wide (labels wrap onto two lines).
  function link(sheet, r, c, label, target) {
    var p = P();
    var rg = sheet.getRange(r, c);
    if (target) rg.setFormula('=HYPERLINK("#gid=' + target.getSheetId() + '","' + label.replace(/"/g, '""') + '")');
    else rg.setValue(label);
    rg.setHorizontalAlignment('center').setVerticalAlignment('middle').setFontSize(10).setFontWeight('bold')
      .setFontColor(p.deep).setBackground(p.banded).setFontLine('none').setWrap(true);
    rg.setBorder(true, true, true, true, false, false, p.border, SOLID);
  }

  function calcRow(sheet, r, labelCol, valueCol, label, value, fmt, isInput, bold, labelSpan) {
    var p = P();
    var lab = sheet.getRange(r, labelCol, 1, labelSpan || 4).merge();
    var labCell = sheet.getRange(r, labelCol);
    if (typeof label === 'string' && label.charAt(0) === '=') labCell.setFormula(label); else labCell.setValue(label);
    lab.setFontSize(10).setHorizontalAlignment('left').setBorder(false, false, true, false, false, false, '#EEF2F5', SOLID);
    var v = sheet.getRange(r, valueCol);
    if (typeof value === 'string' && value.charAt(0) === '=') v.setFormula(value); else v.setValue(value);
    v.setNumberFormat(fmt).setHorizontalAlignment('center').setFontWeight(bold ? 'bold' : 'normal');
    if (isInput) v.setBackground('#FFF3C4').setBorder(true, true, true, true, false, false, '#E7D58A', SOLID);
    else v.setBackground(p.banded);
    sheet.setRowHeight(r, 30);
  }

  function tagDashboard(sheet) {
    try {
      var metas = sheet.getDeveloperMetadata();
      for (var i = 0; i < metas.length; i++) if (metas[i].getKey() === DASH_META) { try { metas[i].remove(); } catch (e) {} }
      sheet.addDeveloperMetadata(DASH_META, DASH_VERSION);
    } catch (e) {}
  }

  function dashVersion(sheet) {
    try {
      var metas = sheet.getDeveloperMetadata();
      for (var i = 0; i < metas.length; i++) if (metas[i].getKey() === DASH_META) return String(metas[i].getValue());
    } catch (e) {}
    return null;
  }

  function isCurrentDashboard(sheet) { return !!dashVersion(sheet); }

  function readDashInputs(sheet) {
    try {
      var ver = dashVersion(sheet);
      if (!ver && sheet.getRange('B2').getNote() !== DASH_NOTE) return null;
      var sw = String(sheet.getRange('L34').getValue() || '').trim();
      var f31 = sheet.getRange('F31');
      var linked = !!f31.getFormula();
      if (!linked && ver !== DASH_VERSION) linked = Math.abs(Number(f31.getValue()) - commissionRatePct()) < 0.0001;
      return {
        left: sheet.getRange('F29:F31').getValues(),
        right: sheet.getRange('L29:L33').getValues(),
        useReal: sw === 'No' ? 'No' : 'Yes',
        rateLinked: linked
      };
    } catch (e) { return null; }
  }

  function followupsDueFormula(ssx, fD, fL, fS) {
    if (!(fD && fS)) return '=0';
    if (!fL) return '=COUNTIFS(' + fD + ',"<="&TODAY(),' + fS + ',"<>Done")';
    var od = overdueDaysExpr(ssx);
    var p1 = '((' + fD + '<>"")*(' + fD + '<=TODAY()))';
    var p2 = '((' + fL + '<>"")*(' + fL + '<TODAY()-' + od + '))';
    return '=SUMPRODUCT(--(' + fS + '<>"Done"),--((' + p1 + '+' + p2 + ')>0))';
  }

  function buildDashboard(ssx) {
    var p = P();
    var sheet = findOrCreate(ssx, MARKER.dashboard, TITLE.dashboard);
    var prev = readDashInputs(sheet);

    try { sheet.getDataRange().breakApart(); } catch (e) {}
    sheet.clear();
    try { sheet.getRange(1, 1, sheet.getMaxRows(), sheet.getMaxColumns()).clearNote(); } catch (e) {}
    sheet.setConditionalFormatRules([]);
    sheet.setFrozenRows(0);
    if (sheet.getMaxColumns() < 13) sheet.insertColumnsAfter(sheet.getMaxColumns(), 13 - sheet.getMaxColumns());
    if (sheet.getMaxRows() < 54) sheet.insertRowsAfter(sheet.getMaxRows(), 54 - sheet.getMaxRows());
    try { sheet.showColumns(1, sheet.getMaxColumns()); sheet.showRows(1, sheet.getMaxRows()); } catch (e) {}
    try { sheet.setHiddenGridlines(true); } catch (e) {}
    sheet.getRange(1, 1, sheet.getMaxRows(), sheet.getMaxColumns())
      .setBackground('#FFFFFF').setFontFamily(cfg().FONT_FAMILY).setFontColor(p.body).setFontSize(10).setVerticalAlignment('middle');
    [24, 145, 145, 14, 145, 145, 14, 145, 145, 14, 145, 145, 24].forEach(function (w, i) { sheet.setColumnWidth(i + 1, w); });

    var props = sheetFor(ssx, 'properties');
    var cont = sheetFor(ssx, 'contacts');
    var fups = sheetFor(ssx, 'followups');
    var trans = sheetFor(ssx, 'transactions');
    var hub = null, settingsSheet = null;
    try { hub = REAL_AI.Sheet.getHub(ssx); } catch (e) {}
    try { settingsSheet = REAL_AI.Sheet.getSettings(ssx); } catch (e) {}

    var addr = R(props, 'Property Address'), stage = R(props, 'Deal Stage'), price = R(props, 'Purchase Price');
    var pcomm = R(props, 'Commission'), cdate = R(props, 'Closing Date');
    var ctype = R(cont, 'Type'), fstage = R(cont, 'Funnel Stage');
    var fN = R(fups, 'Contact'), fD = R(fups, 'Next Follow-up'), fL = R(fups, 'Last Contact'), fS = R(fups, 'Status');
    var tN = R(trans, 'Deal / Property'), tM = R(trans, 'Milestone'), tD = R(trans, 'Date'), tS = R(trans, 'Status');
    var dealsOk = !!(addr && stage && price && pcomm && cdate);
    var yearStart = 'DATE(YEAR(TODAY()),1,1)';
    var open = addr + ',"<>",' + stage + ',"<>Closed",' + stage + ',"<>Lost"';
    var moneyI = moneyFmt(true, ssx);

    // Title
    sheet.setRowHeight(1, 14);
    put(sheet, 2, 2, 11, 'Dashboard', { align: 'left', size: 24, bold: true, color: p.deep });
    sheet.setRowHeight(2, 42);
    put(sheet, 3, 2, 11, 'Your real estate business at a glance.', { align: 'left', size: 11, color: p.muted });
    sheet.setRowHeight(3, 24);
    sheet.setRowHeight(4, 12);

    // KPI cards
    var cols = [2, 5, 8, 11];
    var dueHint = hasName(ssx, daysName()) ? '="  today, overdue, or no contact in "&' + daysName() + '&" days"' : 'today or overdue';
    kpi(sheet, 5, cols[0], 'Active deals', dealsOk ? '=COUNTIFS(' + open + ')' : '=0', 'not closed or lost', '"  "#,##0', '#4A90C2');
    kpi(sheet, 5, cols[1], 'Pipeline value', dealsOk ? '=SUMIFS(' + price + ',' + open + ')' : '=0', 'open deals', moneyI, '#4A90C2');
    kpi(sheet, 5, cols[2], 'Projected commission', dealsOk ? '=SUMIFS(' + pcomm + ',' + open + ')' : '=0', 'open deals', moneyI, '#4A90C2');
    kpi(sheet, 5, cols[3], 'Commission earned', dealsOk ? '=SUMIFS(' + pcomm + ',' + stage + ',"Closed",' + cdate + ',">="&' + yearStart + ')+SUMIFS(' + pcomm + ',' + stage + ',"Closed")-SUMIFS(' + pcomm + ',' + stage + ',"Closed",' + cdate + ',">0")' : '=0', 'closed this year', moneyI, '#2E7D52');
    sheet.setRowHeight(8, 12);
    kpi(sheet, 9, cols[0], 'Leads', ctype ? '=COUNTIFS(' + ctype + ',"Lead")' : '=0', 'in your contacts', '"  "#,##0', '#E0A800');
    kpi(sheet, 9, cols[1], 'Follow-ups due', followupsDueFormula(ssx, fD, fL, fS), dueHint, '"  "#,##0', '#B42318');
    kpi(sheet, 9, cols[2], 'Deadlines (14 days)', (tD && tS) ? '=COUNTIFS(' + tD + ',">="&TODAY(),' + tD + ',"<="&(TODAY()+14),' + tS + ',"<>Completed")' : '=0', 'open milestones', '"  "#,##0', '#D08770');
    kpi(sheet, 9, cols[3], 'Deals closed', dealsOk ? '=COUNTIFS(' + stage + ',"Closed",' + cdate + ',">="&' + yearStart + ')+COUNTIFS(' + stage + ',"Closed")-COUNTIFS(' + stage + ',"Closed",' + cdate + ',">0")' : '=0', 'this year', '"  "#,##0', '#2E7D52');
    sheet.setRowHeight(12, 16);

    // Quick links: eight per row, one column each
    band(sheet, 13, 2, 11, '  Quick links');
    sheet.setRowHeight(14, 8);
    var cols8 = [2, 3, 5, 6, 8, 9, 11, 12];
    var nav = [
      ['Contacts', 'contacts'], ['Follow-ups', 'followups'], ['Communication Log', 'commlog'], ['Showings & Open Houses', 'showings'],
      ['Properties & Deals', 'properties'], ['Transactions & Deadlines', 'transactions'], ['Calendar', 'calendar'], ['Insights', 'insights'],
      ['Buyer Onboarding', 'buyeronb'], ['Seller Onboarding', 'selleronb'], ['Referrals', 'referrals'], ['Vendors', 'vendors'],
      ['AI Document Hub', '_hub'], ['Settings', '_settings']
    ];
    nav.forEach(function (it, i) {
      var target = null;
      if (it[1] === '_hub') target = hub;
      else if (it[1] === '_settings') target = settingsSheet;
      else target = sheetFor(ssx, it[1]);
      link(sheet, i < 8 ? 15 : 17, cols8[i % 8], it[0], target);
    });
    sheet.setRowHeight(15, 40); sheet.setRowHeight(16, 8); sheet.setRowHeight(17, 40); sheet.setRowHeight(18, 16);

    // Upcoming lists
    band(sheet, 19, 2, 5, '  Next follow-ups');
    band(sheet, 19, 8, 5, '  Upcoming deadlines');
    function sub(r, c, span, text, align) {
      put(sheet, r, c, span, text, { align: align || 'left', size: 9, bold: true, color: p.muted })
        .setBorder(false, false, true, false, false, false, p.border, SOLID);
    }
    sub(20, 2, 2, 'Contact'); sub(20, 4, 2, 'Date', 'center'); sub(20, 6, 1, 'Status', 'center');
    sub(20, 8, 2, 'Deal / property'); sub(20, 10, 2, 'Milestone'); sub(20, 12, 1, 'Date', 'center');
    sheet.setRowHeight(20, 22);

    var fuArr = (fN && fD && fS) ? 'SORT(FILTER({' + fN + ',' + fD + ',' + fS + '},' + fD + '<>"",' + fS + '<>"Done"),2,TRUE)' : null;
    var dlArr = (tN && tM && tD && tS) ? 'SORT(FILTER({' + tN + ',' + tM + ',' + tD + '},' + tD + '<>"",' + tS + '<>"Completed"),3,TRUE)' : null;
    function pick(arr, i, c, fallback) { return arr ? '=IFERROR(INDEX(' + arr + ',' + i + ',' + c + '),' + fallback + ')' : '=""'; }
    for (var i = 1; i <= 5; i++) {
      var r = 20 + i;
      put(sheet, r, 2, 2, pick(fuArr, i, 1, i === 1 ? '"Nothing scheduled"' : '""'), { align: 'left' });
      put(sheet, r, 4, 2, pick(fuArr, i, 2, '""'), { align: 'center', fmt: 'MMM d, yyyy' });
      put(sheet, r, 6, 1, pick(fuArr, i, 3, '""'), { align: 'center' });
      put(sheet, r, 8, 2, pick(dlArr, i, 1, i === 1 ? '"Nothing scheduled"' : '""'), { align: 'left' });
      put(sheet, r, 10, 2, pick(dlArr, i, 2, '""'), { align: 'left' });
      put(sheet, r, 12, 1, pick(dlArr, i, 3, '""'), { align: 'center', fmt: 'MMM d, yyyy' });
      sheet.getRange(r, 2, 1, 5).setBorder(false, false, true, false, false, false, '#EEF2F5', SOLID);
      sheet.getRange(r, 8, 1, 5).setBorder(false, false, true, false, false, false, '#EEF2F5', SOLID);
      sheet.setRowHeight(r, 28);
    }
    sheet.setRowHeight(26, 16);

    var rules = [];
    function textRule(range, text, colorKey) {
      var col = PILL[colorKey];
      rules.push(SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(text)
        .setBackground(col[0]).setFontColor(col[1]).setRanges([sheet.getRange(range)]).build());
    }
    textRule('F21:F25', 'Done', 'green'); textRule('F21:F25', 'Scheduled', 'blue'); textRule('F21:F25', 'Overdue', 'red');
    rules.push(SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=AND(ISNUMBER($D21),$D21<TODAY())')
      .setFontColor('#B42318').setBold(true).setRanges([sheet.getRange('D21:E25')]).build());
    rules.push(SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=AND(ISNUMBER($L21),$L21<TODAY())')
      .setFontColor('#B42318').setBold(true).setRanges([sheet.getRange('L21:L25')]).build());
    rules.push(SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=AND($L$34="Yes",ISNUMBER(K29))')
      .setBackground(PILL.green[0]).setFontColor(PILL.green[1]).setBold(true).setRanges([sheet.getRange('K29:K33')]).build());
    sheet.setConditionalFormatRules(rules);

    // Commission goal calculator
    band(sheet, 27, 2, 11, '  Commission goal calculator');
    sheet.setRowHeight(28, 22);
    function num(v, d) { var x = Number(v); return (v !== '' && isFinite(x) && x > 0) ? x : d; }
    var goal = prev ? num(prev.left[0][0], 150000) : 150000;
    var avg = prev ? num(prev.left[1][0], 400000) : 400000;
    var fr = [0.5, 0.5, 0.5, 0.6, 0.7].map(function (d, k) { return prev ? num(prev.right[k][0], d) : d; });
    var useReal = prev ? prev.useReal : 'Yes';
    var money = moneyFmt(false, ssx);

    var rateOn = hasName(ssx, rateName());
    var linkRate = rateOn && (!prev || prev.rateLinked);
    var pctValue = linkRate ? ('=' + percentExpr(ssx)) : (prev ? num(prev.left[2][0], commissionRatePct()) : commissionRatePct());
    var pctLabel = rateOn ? '=IF(ISFORMULA(F31),"Commission rate (%) - from Settings","Commission rate (%)")' : 'Commission rate (%)';

    function used(r) { return 'IF(AND($L$34="Yes",ISNUMBER($K' + r + ')),$K' + r + ',$L' + r + ')'; }
    var allRates = [29, 30, 31, 32, 33].map(used).join('*');
    var lateRates = [31, 32, 33].map(used).join('*');

    calcRow(sheet, 29, 2, 6, 'Gross annual income goal', goal, money, true);
    calcRow(sheet, 30, 2, 6, 'Average sale price', avg, money, true);
    calcRow(sheet, 31, 2, 6, pctLabel, pctValue, '0.0"%"', true);
    calcRow(sheet, 32, 2, 6, 'Deals needed per year', '=IFERROR(ROUNDUP(F29/(F30*(F31/100)),0),0)', '#,##0', false, true);
    calcRow(sheet, 33, 2, 6, 'Deals needed per month', '=ROUNDUP(F32/12,0)', '#,##0', false);
    calcRow(sheet, 34, 2, 6, 'Leads needed per month', '=IFERROR(ROUNDUP(ROUNDUP(F32/(' + allRates + '),0)/12,0),0)', '#,##0', false, true);
    calcRow(sheet, 35, 2, 6, 'Leads needed per day (22 workdays)', '=IFERROR(ROUND(F34/22,1),0)', '0.0', false);
    calcRow(sheet, 36, 2, 6, 'Appointments needed per month', '=IFERROR(ROUNDUP(ROUNDUP(F32/(' + lateRates + '),0)/12,0),0)', '#,##0', false);

    sub(28, 8, 3, 'Conversion rate'); sub(28, 11, 1, 'Your data', 'center'); sub(28, 12, 1, 'Assumed', 'center');

    function reached(i) {
      return '(' + FUNNEL_STAGES.slice(i).map(function (s) { return 'COUNTIF(' + fstage + ',"' + s + '")'; }).join('+') + ')';
    }
    function funnelRate(i) {
      if (!fstage) return '="\u2013"';
      var need = (i === 0) ? MIN_CONTACTS : MIN_STAGE_SAMPLE;
      return '=IF(' + reached(i) + '>=' + need + ',' + reached(i + 1) + '/' + reached(i) + ',"\u2013")';
    }
    function closeRate() {
      if (!stage) return '="\u2013"';
      var c = 'COUNTIF(' + stage + ',"Closed")', l = 'COUNTIF(' + stage + ',"Lost")';
      return '=IF(' + c + '+' + l + '>=' + MIN_FINISHED_DEALS + ',' + c + '/(' + c + '+' + l + '),"\u2013")';
    }
    var real = [funnelRate(0), funnelRate(1), funnelRate(2), funnelRate(3), closeRate()];

    var funnel = ['Leads \u2192 Qualified', 'Qualified \u2192 Appointment', 'Appointment \u2192 Onboarded', 'Onboarded \u2192 Offer', 'Offer \u2192 Closed'];
    funnel.forEach(function (label, k) {
      var r = 29 + k;
      calcRow(sheet, r, 8, 12, label, fr[k], '0%', true, false, 3);
      sheet.getRange(r, 11).setFormula(real[k]).setNumberFormat('0%').setHorizontalAlignment('center')
        .setBackground(p.banded).setFontColor(p.muted).setBorder(false, false, true, false, false, false, '#EEF2F5', SOLID);
    });

    calcRow(sheet, 34, 8, 12, 'Use my real data when available', useReal, '@', true, false, 4);
    sheet.getRange(34, 12).setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(['Yes', 'No'], true).setAllowInvalid(false).build());
    sheet.getRange(35, 8, 2, 5).merge()
      .setValue('"Your data" comes from Funnel Stage in Contacts (needs ' + MIN_CONTACTS + '+ contacts, then ' + MIN_STAGE_SAMPLE + '+ at each later stage) and from Closed vs Lost in Properties & Deals (needs ' + MIN_FINISHED_DEALS + '+ finished deals). Green rates are the ones in use; a dash means not enough data yet, so your yellow assumption is used. Yellow cells are yours to edit.')
      .setWrap(true).setVerticalAlignment('top').setFontSize(9).setFontColor(p.muted).setHorizontalAlignment('left');
    sheet.setRowHeight(37, 16);

    // Monthly tracker (current year, closed deals)
    band(sheet, 38, 2, 11, '="  Monthly volume & commission  |  "&YEAR(TODAY())');
    sheet.getRange(39, 2, 1, 11).setBackground(p.banded);
    sub(39, 2, 1, 'Month'); sub(39, 3, 1, 'Deals', 'center'); sub(39, 4, 2, 'Volume', 'right'); sub(39, 6, 2, 'Commission', 'right'); sub(39, 8, 5, 'Trend');
    sheet.setRowHeight(39, 24);
    var months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
    months.forEach(function (m, k) {
      var r = 40 + k, mo = k + 1;
      var win = dealsOk ? (stage + ',"Closed",' + cdate + ',">="&DATE(YEAR(TODAY()),' + mo + ',1),' + cdate + ',"<"&DATE(YEAR(TODAY()),' + (mo + 1) + ',1)') : null;
      put(sheet, r, 2, 1, m, { align: 'left' });
      put(sheet, r, 3, 1, win ? '=COUNTIFS(' + win + ')' : '=0', { align: 'center', fmt: '0' });
      put(sheet, r, 4, 2, win ? '=SUMIFS(' + price + ',' + win + ')' : '=0', { align: 'right', fmt: money });
      put(sheet, r, 6, 2, win ? '=SUMIFS(' + pcomm + ',' + win + ')' : '=0', { align: 'right', fmt: money });
      put(sheet, r, 8, 5, '=SPARKLINE(F' + r + ',{"charttype","bar";"color1","#4A90C2";"max",MAX(1,MAX($F$40:$F$51))})', {});
      sheet.getRange(r, 2, 1, 11).setBorder(false, false, true, false, false, false, '#EEF2F5', SOLID);
      sheet.setRowHeight(r, 26);
    });
    put(sheet, 52, 2, 1, 'Total', { align: 'left', bold: true, color: p.deep });
    put(sheet, 52, 3, 1, '=SUM(C40:C51)', { align: 'center', bold: true, fmt: '0' });
    put(sheet, 52, 4, 2, '=SUM(D40:D51)', { align: 'right', bold: true, fmt: money });
    put(sheet, 52, 6, 2, '=SUM(F40:F51)', { align: 'right', bold: true, fmt: money });
    sheet.getRange(52, 2, 1, 11).setBorder(true, false, false, false, false, false, p.deep, SOLID);
    sheet.setRowHeight(52, 30);
    var badDates = dealsOk ? '(COUNTIFS(' + stage + ',"Closed")-COUNTIFS(' + stage + ',"Closed",' + cdate + ',">0"))' : '0';
    put(sheet, 53, 2, 11, '=IF(' + badDates + '>0,"Note: "&' + badDates + '&" closed deal(s) have a missing or invalid Closing Date, so they are not in the months above. Fix the date in Properties & Deals.","Months use each deal\'s Closing Date. Set a deal to Closed in Properties & Deals and its date is filled in for you.")', { align: 'left', size: 9, color: p.muted });
    sheet.setRowHeight(53, 22);

    var canvas = '#F1F4F8';
    var maxC = sheet.getMaxColumns(), maxR = sheet.getMaxRows();
    sheet.getRange(1, 1, maxR, 1).setBackground(canvas);
    sheet.getRange(1, 13, maxR, maxC - 12).setBackground(canvas);
    if (maxR > 53) sheet.getRange(54, 1, maxR - 53, maxC).setBackground(canvas);

    tagDashboard(sheet);
    setTabColor(sheet, '#1F4E79');
    return sheet;
  }

  // Put the tabs in a sensible order: dashboard and views first, then the data
  // tabs, then the AI Hub and Settings. The hidden _Lists tab stays out of the way.
  function orderTabs(ssx) {
    var order = ['dashboard', 'insights', 'calendar', 'contacts', 'followups', 'commlog', 'showings',
      'properties', 'transactions', 'buyeronb', 'selleronb', 'referrals', 'vendors'];
    var seq = [];
    order.forEach(function (k) { var s = sheetFor(ssx, k); if (s) seq.push(s); });
    try { var hub = REAL_AI.Sheet.getHub(ssx); if (hub) seq.push(hub); } catch (e) {}
    try { var st = REAL_AI.Sheet.getSettings(ssx); if (st) seq.push(st); } catch (e) {}
    seq.forEach(function (s, i) {
      try { ssx.setActiveSheet(s); ssx.moveActiveSheet(i + 1); } catch (e) {}
    });
    try { ssx.setActiveSheet(seq[0]); } catch (e) {}
  }

  function buildCrmSheets(ssx) {
    var ss2 = ssx || ss();
    try { REAL_AI.Sheet.defineSettingsNamedRanges(ss2); } catch (e) {}
    specs().forEach(function (spec) { createTable(ss2, spec); });   // every tab exists before any formula points at it
    buildLists(ss2);
    specs().forEach(function (spec) { buildCrmTable(ss2, spec); });
    try { if (REAL_AI.CrmExtras) REAL_AI.CrmExtras.build(ss2); } catch (e) { Logger.log('CrmExtras: ' + e); }
    buildDashboard(ss2);
    orderTabs(ss2);
    return true;
  }

  // Called by Sheet.gs after it replaces the Settings tab. The old dropdown and
  // formula links pointed at the deleted tab, so re-link them to the new one. Does
  // nothing if the CRM tabs have not been created yet.
  function refreshLinks(ssx) {
    var ss2 = ssx || ss();
    var any = false;
    specs().forEach(function (spec) { if (findSheet(ss2, spec.marker, spec.title)) any = true; });
    if (!any) return false;
    try { buildLists(ss2); } catch (e) {}
    specs().forEach(function (spec) {
      var sheet = findSheet(ss2, spec.marker, spec.title);
      if (!sheet) return;
      applyDropdowns(ss2, sheet, spec);
      if (spec.deals) applyCommission(ss2, sheet);
    });
    applyCurrencyFormats(ss2);
    var dash = sheetFor(ss2, 'dashboard');
    if (dash) buildDashboard(ss2);
    try { if (REAL_AI.CrmExtras) REAL_AI.CrmExtras.refreshLinks(ss2); } catch (e) {}
    return true;
  }

  // ---------- edit handler ----------
  function touches(range, cell) {
    return range.getRow() <= cell.getRow() && cell.getRow() <= range.getLastRow() &&
      range.getColumn() <= cell.getColumn() && cell.getColumn() <= range.getLastColumn();
  }

  function handleEdit(e) {
    if (!e || !e.range) return;
    var r = e.range, sheet = r.getSheet(), ssx = e.source || ss();

    var settings = null;
    try { settings = REAL_AI.Sheet.getSettings(ssx); } catch (err) {}
    if (settings && sheet.getSheetId() === settings.getSheetId()) {
      var cur = null;
      try { cur = ssx.getRangeByName(currencyName()); } catch (err2) {}
      if (cur && cur.getSheet().getSheetId() === sheet.getSheetId() && touches(r, cur)) applyCurrencyFormats(ssx);
      return;
    }

    if (r.getNumRows() !== 1 || r.getNumColumns() !== 1 || r.getRow() < 2) return;
    var lastCol = sheet.getLastColumn();
    if (lastCol < 1) return;
    var heads = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(function (h) { return String(h).trim().toLowerCase(); });
    var sc = heads.indexOf('deal stage') + 1, dc = heads.indexOf('closing date') + 1;
    if (!sc || !dc || r.getColumn() !== sc) return;
    if (String(r.getValue()).trim() !== 'Closed') return;
    var cell = sheet.getRange(r.getRow(), dc);
    if (String(cell.getValue()).trim() === '') cell.setValue(new Date());
  }

  // ---------- sample data (only into empty tabs) ----------
  function addCrmSampleData(ssx) {
    var ss2 = ssx || ss();
    var n = 0;
    function soon(days) { var x = new Date(); x.setDate(x.getDate() + days); return x; }

    function seed(key, rows) {
      var spec = specByKey(key);
      if (!spec) return 0;
      var sheet = findSheet(ss2, spec.marker, spec.title);
      if (!sheet) return 0;
      var existing = sheet.getRange(2, 1, ROWS, 2).getValues();
      for (var i = 0; i < existing.length; i++) {
        if (String(existing[i][0]).trim() || String(existing[i][1]).trim()) return 0;
      }
      rows.forEach(function (row, idx) {
        var r = idx + 2;
        Object.keys(row).forEach(function (h) {
          var c = findHeaderCol(sheet, h);
          if (c) sheet.getRange(r, c).setValue(row[h]);
        });
        sheet.getRange(r, 1, 1, sheet.getLastColumn()).setFontColor('#888888');
      });
      return rows.length;
    }

    n += seed('contacts', [
      { 'Type': 'Buyer', 'First Name': 'Alex', 'Last Name': 'Morgan', 'Phone': '(555) 010-1010', 'Email': 'alex.morgan@example.com', 'Source': 'Referral', 'Temperature': 'Hot', 'Status': 'Active', 'Funnel Stage': 'Offer', 'Budget': 480000, 'Notes': 'SAMPLE' },
      { 'Type': 'Seller', 'First Name': 'Sam', 'Last Name': 'Rivera', 'Phone': '(555) 010-2020', 'Email': 'sam.r@example.com', 'Source': 'Open House', 'Temperature': 'Warm', 'Status': 'Active', 'Funnel Stage': 'Closed', 'Budget': 520000, 'Notes': 'SAMPLE' },
      { 'Type': 'Lead', 'First Name': 'Priya', 'Last Name': 'Dev', 'Phone': '(555) 010-3030', 'Email': 'priya.dev@example.com', 'Source': 'Zillow', 'Temperature': 'Cold', 'Status': 'Nurture', 'Funnel Stage': 'Lead', 'Budget': 350000, 'Notes': 'SAMPLE' }
    ]);
    n += seed('followups', [
      { 'Contact': 'Alex Morgan', 'Next Follow-up': soon(5), 'Last Contact': soon(-3), 'Cadence': 'Weekly', 'Status': 'Scheduled' },
      { 'Contact': 'Priya Dev', 'Next Follow-up': soon(-2), 'Last Contact': soon(-16), 'Cadence': 'Bi-weekly', 'Status': 'Overdue' }
    ]);
    n += seed('commlog', [
      { 'Date': soon(-1), 'Contact': 'Alex Morgan', 'Channel': 'Email', 'Summary': 'Sent loan pre-approval checklist.', 'Next Step': 'Follow up Thursday' }
    ]);
    n += seed('showings', [
      { 'Type': 'Open House', 'Date': soon(3), 'Property': '123 Sample St (SAMPLE)', 'Visitors': 14, 'Feedback': 'Strong interest in the remodeled kitchen.' }
    ]);
    n += seed('properties', [
      { 'Property Address': '123 Sample St (SAMPLE)', 'Client Name': 'Alex Morgan', 'Deal Stage': 'Under Contract', 'Purchase Price': 480000, 'Follow-up Date': soon(4), 'Lender': 'Sample Mortgage Co (SAMPLE)', 'Inspector': 'Sample Home Inspections (SAMPLE)', 'AI Analysis Status': 'Done', 'Repair Range': '$8,000 - $18,000', 'Notes': 'SAMPLE' },
      { 'Property Address': '456 Lake Dr (SAMPLE)', 'Client Name': 'Sam Rivera', 'Deal Stage': 'Closed', 'Purchase Price': 520000, 'Closing Date': soon(-20), 'Notes': 'SAMPLE' }
    ]);
    n += seed('transactions', [
      { 'Deal / Property': '123 Sample St (SAMPLE)', 'Milestone': 'Inspection Period', 'Date': soon(12), 'Status': 'Open', 'Notes': 'SAMPLE' },
      { 'Deal / Property': '123 Sample St (SAMPLE)', 'Milestone': 'Closing', 'Date': soon(35), 'Status': 'Open', 'Notes': 'SAMPLE' }
    ]);
    n += seed('referrals', [
      { 'Referred By': 'Sam Rivera', 'Referred Person': 'Taylor Brooks', 'Referral Date': soon(-12), 'Client Type': 'Buyer', 'Status': 'Open', 'Result': 'Pending', 'Notes': 'SAMPLE' }
    ]);
    n += seed('vendors', [
      { 'Company': 'Sample Mortgage Co (SAMPLE)', 'Contact Name': 'Jordan Lee', 'Type': 'Lender', 'Phone': '(555) 010-4040', 'Email': 'jordan@example.com', 'Rating': '\u2605\u2605\u2605\u2605\u2605', 'Last Used': soon(-30), 'Notes': 'SAMPLE' },
      { 'Company': 'Sample Home Inspections (SAMPLE)', 'Contact Name': 'Casey Park', 'Type': 'Inspector', 'Phone': '(555) 010-5050', 'Email': 'casey@example.com', 'Rating': '\u2605\u2605\u2605\u2605', 'Last Used': soon(-45), 'Notes': 'SAMPLE' }
    ]);
    return n;
  }

  return {
    MARKER: MARKER,
    TITLE: TITLE,
    specs: specs,
    buildCrmSheets: buildCrmSheets,
    addCrmSampleData: addCrmSampleData,
    buildDashboard: buildDashboard,
    buildCrmTable: buildCrmTable,
    refreshLinks: refreshLinks,
    applyCurrencyFormats: applyCurrencyFormats,
    handleEdit: handleEdit,
    normalizeHeader: normalizeHeader,
    // Helpers shared with CrmExtras.gs
    H: {
      ss: ss, cfg: cfg, P: P, PILL: PILL, MARKER: MARKER, TITLE: TITLE, ROWS: ROWS,
      sheetFor: sheetFor, findSheet: findSheet, findOrCreate: findOrCreate,
      findHeaderCol: findHeaderCol, colLetter: colLetter, setTabColor: setTabColor,
      listsSheet: listsSheet, listsRange: listsRange
    }
  };
})();

// --- The one and only onEdit for the whole project. It runs the CRM handler, the
// checklist handler (CrmExtras.gs) and the Hub handler (Polish.gs). Do not define
// another function called onEdit anywhere else.
function onEdit(e) {
  try { REAL_AI.Crm.handleEdit(e); } catch (err) { /* never block the user's edit */ }
  try { if (REAL_AI.CrmExtras) REAL_AI.CrmExtras.handleEdit(e); } catch (err1) { /* ignore */ }
  try { if (typeof polishOnEdit_ === 'function') polishOnEdit_(e); } catch (err2) { /* ignore */ }
}

// --- Top-level entry point (menu) ---
function realAiCreateCrmTabs() {
  try {
    var active = SpreadsheetApp.getActiveSpreadsheet();
    REAL_AI.Crm.buildCrmSheets(active);
    var n = REAL_AI.Crm.addCrmSampleData(active);
    var msg = 'CRM tabs are ready: Dashboard, Insights, Calendar, Contacts, Follow-ups, Communication Log, Showings & Open Houses, Properties & Deals, Transactions & Deadlines, Buyer and Seller Onboarding, Referrals and Vendors.';
    if (n > 0) msg += ' Sample rows were added.';
    msg += ' You can run this again any time to refresh the styling. Your data is kept.';
    SpreadsheetApp.getUi().alert(msg);
  } catch (e) {
    SpreadsheetApp.getUi().alert('Could not create the CRM tabs: ' + ((e && e.message) || e));
  }
}