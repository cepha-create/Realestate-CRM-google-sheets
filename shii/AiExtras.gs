// AiExtras.gs
// Apps Script side of the extra AI features: contract deadlines, follow-up message
// (sidebar) and the Today brief tab. Uses the existing Providers / Drive / Errors
// modules and the CRM tabs from Crm.gs (REAL_AI.Crm.H). Prompts, schemas and date
// maths live in PromptsAi.gs.

var REAL_AI = REAL_AI || {};

REAL_AI.AiExtras = (function () {

  var TODAY_MARKER = 'real_ai_crm_today';
  var TODAY_TITLE = 'Today';
  var LINK_HEADER = 'Contract PDF Link';
  var CANVAS = '#F1F4F8';
  var SOLID = SpreadsheetApp.BorderStyle.SOLID;

  function cfg() { return REAL_AI.CONFIG; }
  function ui() { return SpreadsheetApp.getUi(); }
  function ss() { return SpreadsheetApp.getActiveSpreadsheet(); }
  function H() { return REAL_AI.Crm.H; }
  function PA() { return REAL_AI.PromptsAi; }

  // ---------- dates (kept as YYYY-MM-DD strings in the spreadsheet's time zone) ----------
  function tz() { return ss().getSpreadsheetTimeZone() || Session.getScriptTimeZone(); }
  function ymdOf(d) { return Utilities.formatDate(d, tz(), 'yyyy-MM-dd'); }
  function todayYmd() { return ymdOf(new Date()); }
  function dateFromYmd(ymd) { return Utilities.parseDate(ymd, tz(), 'yyyy-MM-dd'); }
  function fmtShort(ymd) { return Utilities.formatDate(dateFromYmd(ymd), tz(), 'MMM d, yyyy'); }
  function longDate(ymd) { return Utilities.formatDate(dateFromYmd(ymd), tz(), 'EEEE, MMMM d, yyyy'); }
  function dayDiff(ymdA, ymdB) { return Math.round((PA().ymdToUtc(ymdA) - PA().ymdToUtc(ymdB)) / 86400000); }
  function toYmd(v) {
    if (v instanceof Date && !isNaN(v.getTime())) return ymdOf(v);
    var s = String(v || '').trim();
    return /^\d{4}-\d{2}-\d{2}$/.test(s) ? s : '';
  }
  function capital(s) { s = String(s || ''); return s ? s.charAt(0).toUpperCase() + s.slice(1) : ''; }

  // ---------- reading tabs ----------
  // Rows that have any content, as objects keyed by lower-case header (plus _row).
  function readTable(sheet, maxRows) {
    if (!sheet) return [];
    var lastCol = sheet.getLastColumn();
    var lastRow = Math.min(sheet.getLastRow(), maxRows + 1);
    if (lastCol < 1 || lastRow < 2) return [];
    var heads = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(function (x) { return String(x).trim().toLowerCase(); });
    var vals = sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
    var out = [];
    vals.forEach(function (row, i) {
      var o = { _row: i + 2 }, any = false;
      heads.forEach(function (k, c) {
        if (k) { o[k] = row[c]; if (String(row[c]).trim() !== '') any = true; }
      });
      if (any) out.push(o);
    });
    return out;
  }

  function rowRecord(sheet, row) {
    var lastCol = sheet.getLastColumn();
    var heads = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
    var vals = sheet.getRange(row, 1, 1, lastCol).getValues()[0];
    var o = {};
    heads.forEach(function (hd, i) { var k = String(hd).trim().toLowerCase(); if (k) o[k] = vals[i]; });
    return o;
  }

  function fullName(p) {
    return (String(p['first name'] || '').trim() + ' ' + String(p['last name'] || '').trim()).trim();
  }

  function mapErr(e, settings) {
    return REAL_AI.Errors.mapError(e, settings && settings.provider, {
      detail: (e && e.detail) ? String(e.detail) : String((e && e.message) || e)
    });
  }

  // One text-only AI call that returns parsed JSON.
  function runText(settings, promptObj, key) {
    var text = REAL_AI.Providers.callText(settings.provider, promptObj, key);
    var parsed = REAL_AI.Validate.parseJson(text);
    if (!parsed.ok) throw REAL_AI.Errors.localError('BAD_RESPONSE', parsed.error);
    return parsed.data;
  }

  // ============================================================
  // 1. Contract deadlines
  // ============================================================

  function readLinkCell(sheet, row, col) {
    var rg = sheet.getRange(row, col);
    try {
      var rich = rg.getRichTextValue();
      if (rich) {
        var whole = rich.getLinkUrl && rich.getLinkUrl();
        if (whole) return String(whole).trim();
        var runs = rich.getRuns && rich.getRuns();
        if (runs) {
          for (var i = 0; i < runs.length; i++) {
            var u = runs[i].getLinkUrl && runs[i].getLinkUrl();
            if (u) return String(u).trim();
          }
        }
      }
    } catch (e) { /* plain text cell */ }
    return String(rg.getValue() || '').trim();
  }

  // The "Contract PDF Link" column on Properties & Deals. Created on first use.
  function linkColumn(sheet, create) {
    var c = H().findHeaderCol(sheet, LINK_HEADER);
    if (c || !create) return c;
    var p = H().P();
    c = sheet.getLastColumn() + 1;
    if (c > sheet.getMaxColumns()) sheet.insertColumnAfter(sheet.getMaxColumns());
    sheet.getRange(1, c).setValue(LINK_HEADER).setBackground(p.lightBlue).setFontColor(p.deep)
      .setFontWeight('bold').setFontSize(10).setFontFamily(cfg().FONT_FAMILY)
      .setVerticalAlignment('middle').setHorizontalAlignment('left').setWrap(true);
    sheet.getRange(1, c).setNote('Paste the Google Drive link to the purchase agreement PDF. Used by Real Estate AI > Extract contract deadlines.');
    sheet.setColumnWidth(c, 200);
    sheet.getRange(2, c, H().ROWS, 1).setNumberFormat('@').setFontFamily(cfg().FONT_FAMILY).setFontSize(10)
      .setFontColor(p.body).setVerticalAlignment('middle').setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP);
    return c;
  }

  function nextFreeRow(sheet, colA, colB) {
    var n = H().ROWS;
    var a = sheet.getRange(2, colA, n, 1).getValues();
    var b = sheet.getRange(2, colB, n, 1).getValues();
    var last = 1;
    for (var i = 0; i < n; i++) {
      if (String(a[i][0]).trim() || String(b[i][0]).trim()) last = i + 2;
    }
    return last + 1;
  }

  function dupKey(deal, milestone, ymd) {
    return [String(deal).trim(), String(milestone).trim(), ymd || ''].join('|').toLowerCase();
  }

  function existingKeys(trans) {
    var set = {};
    readTable(trans, H().ROWS).forEach(function (t) {
      set[dupKey(t['deal / property'], t['milestone'], toYmd(t['date']))] = true;
    });
    return set;
  }

  function noteFor(r) {
    return 'AI' + (r.page ? ' (contract p. ' + r.page + ')' : '') + ': ' +
      (r.description ? r.description + '. ' : '') + capital(r.basis) + '. Verify against the contract.';
  }

  function previewLine(r) {
    var dateText = r.ymd ? fmtShort(r.ymd) + (r.how === 'calculated' ? ' (calculated)' : '') : 'no date found';
    var extra = (r.description && r.description.toLowerCase() !== r.milestone.toLowerCase()) ? ' - ' + r.description : '';
    return '\u2022 ' + r.milestone + extra + ': ' + dateText + (r.page ? ', p. ' + r.page : '');
  }

  function extractContractDeadlines() {
    var ssx = ss(), h = H();
    var deals = h.sheetFor(ssx, 'properties');
    var active = SpreadsheetApp.getActiveSheet();
    if (!deals || !active || active.getSheetId() !== deals.getSheetId()) {
      ui().alert('Go to the Properties & Deals tab and select the deal row first.');
      return;
    }
    var row = SpreadsheetApp.getActiveRange().getRow();
    if (row < 2) { ui().alert('Select a deal row (not the header).'); return; }
    var addrCol = h.findHeaderCol(deals, 'Property Address');
    var address = addrCol ? String(deals.getRange(row, addrCol).getValue() || '').trim() : '';
    if (!address) { ui().alert('This row has no Property Address. Fill it in first so the deadlines are linked to the deal.'); return; }
    var trans = h.sheetFor(ssx, 'transactions');
    if (!trans) { ui().alert('The Transactions & Deadlines tab is missing. Run Real Estate AI > Create CRM tabs first.'); return; }
    var key = REAL_AI.Setup.keyProp();
    if (!key) { ui().alert('No API key saved. Run Real Estate AI > Setup Wizard.'); return; }

    var settings = REAL_AI.Sheet.readSettings(ssx);
    var providerCfg = cfg().PROVIDERS[settings.provider] || cfg().PROVIDERS.GEMINI;

    // 1. The contract link (stored on the deal for next time)
    var linkCol = linkColumn(deals, false);
    var link = linkCol ? readLinkCell(deals, row, linkCol) : '';
    if (!link) {
      var resp = ui().prompt('Contract PDF',
        'Paste the Google Drive link to the purchase agreement (PDF) for ' + address + ':', ui().ButtonSet.OK_CANCEL);
      if (resp.getSelectedButton() !== ui().Button.OK) return;
      link = String(resp.getResponseText() || '').trim();
      if (!link) { ui().alert('No link was entered.'); return; }
      linkCol = linkColumn(deals, true);
      deals.getRange(row, linkCol).setValue(link);
    }

    // 2. Read the contract (one AI call, under the document lock)
    var lock = LockService.getDocumentLock();
    if (!lock.tryLock(cfg().LOCK_WAIT_MS)) { ui().alert('Another run is in progress. Please wait.'); return; }
    var data = null;
    try {
      REAL_AI.Log.reset();
      ssx.toast('Reading the contract (about 1 minute)...', 'Real Estate AI', 120);
      var blobResult = REAL_AI.Drive.getBlobByUrl(link, providerCfg);
      if (!blobResult.ok) {
        var m0 = REAL_AI.Errors.mapError(blobResult.error, settings.provider, { limitMb: blobResult.limitMb });
        ui().alert('Problem: ' + m0.userMessage);
        return;
      }
      var prompt = PA().buildContractPrompt(settings);
      var text = REAL_AI.Providers.callInspection(settings.provider, blobResult.blob, blobResult.sizeBytes, prompt, key);
      var parsed = REAL_AI.Validate.parseJson(text);
      if (!parsed.ok) throw REAL_AI.Errors.localError('BAD_RESPONSE', parsed.error);
      var v = PA().validateContract(parsed.data);
      if (!v.ok) throw REAL_AI.Errors.localError('BAD_RESPONSE', v.error);
      data = v.data;
    } catch (e) {
      var m = mapErr(e, settings);
      ui().alert('Could not read the contract. ' + m.userMessage + (m.detail ? '\nDetails: ' + m.detail : ''));
      return;
    } finally {
      lock.releaseLock();
      try { ssx.toast('Finished reading.', 'Real Estate AI', 2); } catch (x) { /* ignore */ }
    }

    // 3. If deadlines count from the acceptance date and it was not found, ask for it
    var needsAcceptance = !data.acceptance && data.deadlines.some(function (d) {
      return !d.date && d.offset_from === 'acceptance' && d.offset_unit !== 'none';
    });
    if (needsAcceptance) {
      var ar = ui().prompt('Acceptance date',
        'Some deadlines count from the date the offer was accepted, but it was not found in the contract. ' +
        'Enter it as YYYY-MM-DD (for example 2026-10-05), or leave blank to skip those dates:', ui().ButtonSet.OK_CANCEL);
      if (ar.getSelectedButton() === ui().Button.OK) data.acceptance = PA().okYmd(String(ar.getResponseText() || '').trim());
    }

    var rows = PA().resolveDeadlines(data, todayYmd());
    if (!rows.length) {
      ui().alert('No deadlines were found. Check that the link is the purchase agreement and not another document.');
      return;
    }

    // 4. Skip what is already in Transactions & Deadlines, then confirm
    var existing = existingKeys(trans);
    var fresh = rows.filter(function (r) { return !existing[dupKey(address, r.milestone, r.ymd)]; });
    var skipped = rows.length - fresh.length;
    if (!fresh.length) { ui().alert('All ' + rows.length + ' deadlines are already in Transactions & Deadlines.'); return; }

    var lines = fresh.map(previewLine);
    var shown = lines.slice(0, 14).join('\n') + (lines.length > 14 ? '\n...and ' + (lines.length - 14) + ' more' : '');
    var ok = ui().alert('Contract deadlines found',
      'Found ' + fresh.length + ' deadline(s) for ' + address + ':\n\n' + shown +
      '\n\nAdd them to Transactions & Deadlines?\nDates marked "calculated" were worked out from the contract wording. Please check each one against the contract.',
      ui().ButtonSet.YES_NO);
    if (ok !== ui().Button.YES) return;

    // 5. Write the rows
    var cols = {
      deal: h.findHeaderCol(trans, 'Deal / Property'), ms: h.findHeaderCol(trans, 'Milestone'),
      date: h.findHeaderCol(trans, 'Date'), status: h.findHeaderCol(trans, 'Status'), notes: h.findHeaderCol(trans, 'Notes')
    };
    if (!cols.deal || !cols.ms || !cols.date || !cols.status) {
      ui().alert('The Transactions & Deadlines tab is missing a column. Run Real Estate AI > Create CRM tabs to repair it.');
      return;
    }
    var start = nextFreeRow(trans, cols.deal, cols.ms);
    var room = h.ROWS + 2 - start;
    var trimmed = 0;
    if (fresh.length > room) { trimmed = fresh.length - Math.max(room, 0); fresh = fresh.slice(0, Math.max(room, 0)); }
    var n = fresh.length;
    if (!n) { ui().alert('The Transactions & Deadlines tab is full.'); return; }

    trans.getRange(start, cols.deal, n, 1).setValues(fresh.map(function () { return [address]; }));
    trans.getRange(start, cols.ms, n, 1).setValues(fresh.map(function (r) { return [r.milestone]; }));
    trans.getRange(start, cols.date, n, 1).setValues(fresh.map(function (r) { return [r.ymd ? dateFromYmd(r.ymd) : '']; }));
    trans.getRange(start, cols.status, n, 1).setValues(fresh.map(function () { return ['Open']; }));
    if (cols.notes) trans.getRange(start, cols.notes, n, 1).setValues(fresh.map(function (r) { return [noteFor(r)]; }));

    // Fill the deal's Closing Date only if it is empty
    var filledClosing = false;
    var cdCol = h.findHeaderCol(deals, 'Closing Date');
    if (data.closing && cdCol && String(deals.getRange(row, cdCol).getValue()).trim() === '') {
      deals.getRange(row, cdCol).setValue(dateFromYmd(data.closing));
      filledClosing = true;
    }

    var undated = fresh.filter(function (r) { return !r.ymd; }).length;
    var msg = 'Added ' + n + ' deadline(s) to Transactions & Deadlines.';
    if (skipped) msg += ' ' + skipped + ' were already there.';
    if (trimmed) msg += ' ' + trimmed + ' did not fit; the tab is full.';
    if (undated) msg += ' ' + undated + ' have no date; see the Notes column.';
    if (filledClosing) msg += ' The deal\'s Closing Date was filled in.';
    msg += '\n\nThese come from an AI reading of the contract. Check each date against the contract before relying on it.';
    ui().alert(msg);
  }

  // ============================================================
  // 2. Follow-up message (sidebar)
  // ============================================================

  function openFollowUpPanel() {
    var fups = H().sheetFor(ss(), 'followups');
    var active = SpreadsheetApp.getActiveSheet();
    if (!fups || !active || active.getSheetId() !== fups.getSheetId()) {
      ui().alert('Go to the Follow-ups tab and select a row first.');
      return;
    }
    if (SpreadsheetApp.getActiveRange().getRow() < 2) { ui().alert('Select a follow-up row (not the header).'); return; }
    ui().showSidebar(HtmlService.createHtmlOutputFromFile('FollowUpPanel').setTitle('Follow-up message'));
  }

  // Facts about one contact, kept small and free of phone, email, budget and notes.
  function buildFollowUpContext(ssx, fups, row) {
    var h = H(), N = h.ROWS;
    var f = rowRecord(fups, row);
    var name = String(f['contact'] || '').trim();
    if (!name) return null;
    var lname = name.toLowerCase();
    var today = todayYmd();
    var last = toYmd(f['last contact']);
    var since = last ? dayDiff(today, last) : null;

    var me = null;
    readTable(h.sheetFor(ssx, 'contacts'), N).forEach(function (p) { if (fullName(p).toLowerCase() === lname) me = p; });

    var log = readTable(h.sheetFor(ssx, 'commlog'), N).filter(function (c) {
      return String(c['contact'] || '').trim().toLowerCase() === lname;
    });
    log.sort(function (a, b) { return (toYmd(b['date']) || '').localeCompare(toYmd(a['date']) || ''); });
    var recent = log.slice(0, 3).map(function (c) {
      return { date: toYmd(c['date']), channel: String(c['channel'] || ''),
        summary: String(c['summary'] || '').slice(0, 200), nextStep: String(c['next step'] || '').slice(0, 120) };
    });

    var deals = readTable(h.sheetFor(ssx, 'properties'), N).filter(function (d) {
      return String(d['client name'] || '').trim().toLowerCase() === lname;
    });
    var addrSet = {};
    var dealCtx = deals.slice(0, 3).map(function (d) {
      var a = String(d['property address'] || '').trim();
      addrSet[a.toLowerCase()] = true;
      return { address: a, stage: String(d['deal stage'] || ''), closingDate: toYmd(d['closing date']) };
    });

    var deadlines = [];
    readTable(h.sheetFor(ssx, 'transactions'), N).forEach(function (t) {
      if (String(t['status'] || '').trim().toLowerCase() === 'completed') return;
      if (!addrSet[String(t['deal / property'] || '').trim().toLowerCase()]) return;
      var d = toYmd(t['date']); if (!d) return;
      var away = dayDiff(d, today);
      if (away < -7 || away > 30) return;
      deadlines.push({ milestone: String(t['milestone'] || ''), date: d, daysAway: away });
    });
    deadlines.sort(function (a, b) { return a.daysAway - b.daysAway; });
    deadlines = deadlines.slice(0, 3);

    var first = me ? String(me['first name'] || '').trim() : '';
    if (!first) first = name.split(' ')[0];
    var ctx = {
      firstName: first,
      relationship: me ? String(me['type'] || '') : '',
      temperature: me ? String(me['temperature'] || '') : '',
      contactStatus: me ? String(me['status'] || '') : '',
      funnelStage: me ? String(me['funnel stage'] || '') : '',
      cadence: String(f['cadence'] || ''),
      daysSinceLastContact: since,
      recentConversations: recent,
      deals: dealCtx,
      upcomingDeadlines: deadlines,
      today: today
    };

    var used = [];
    if (since !== null) used.push('Last contact: ' + since + ' day' + (since === 1 ? '' : 's') + ' ago');
    if (recent.length) {
      var r0 = recent[0];
      used.push('Last log entry: ' + (r0.channel || 'note') + (r0.date ? ', ' + fmtShort(r0.date) : '') + ' - ' + r0.summary.slice(0, 80));
    }
    dealCtx.forEach(function (d) { used.push('Deal: ' + d.address + (d.stage ? ' (' + d.stage + ')' : '')); });
    deadlines.forEach(function (d) {
      used.push(d.milestone + (d.daysAway < 0 ? ' was ' + (-d.daysAway) + ' day(s) ago' : d.daysAway === 0 ? ' is today' : ' in ' + d.daysAway + ' day(s)'));
    });
    if (!used.length) used.push('No recent history found, so this is a general check-in.');

    var meta = [ctx.relationship, since !== null ? 'last contact ' + since + ' day' + (since === 1 ? '' : 's') + ' ago' : '', ctx.cadence]
      .filter(function (x) { return x; }).join(' \u00b7 ');
    return { name: name, ctx: ctx, used: used, meta: meta };
  }

  // Called from the sidebar (google.script.run). Returns a plain object.
  function draftFollowUp(channel) {
    channel = (channel === 'email') ? 'email' : 'text';
    var settings = null;
    try {
      var ssx = ss(), fups = H().sheetFor(ssx, 'followups');
      var active = SpreadsheetApp.getActiveSheet();
      if (!fups || !active || active.getSheetId() !== fups.getSheetId()) return { ok: false, message: 'Select a row on the Follow-ups tab.' };
      var row = SpreadsheetApp.getActiveRange().getRow();
      if (row < 2) return { ok: false, message: 'Select a follow-up row (not the header).' };
      var key = REAL_AI.Setup.keyProp();
      if (!key) return { ok: false, message: 'No API key saved. Run Real Estate AI > Setup Wizard.' };
      settings = REAL_AI.Sheet.readSettings(ssx);
      var built = buildFollowUpContext(ssx, fups, row);
      if (!built) return { ok: false, message: 'This row has no contact. Pick one in the Contact column.' };
      REAL_AI.Log.reset();
      var data = runText(settings, PA().buildFollowUpPrompt(settings, built.ctx, channel), key);
      var msg = (typeof data.message === 'string') ? data.message.trim() : '';
      if (!msg) return { ok: false, message: 'The AI did not return a message. Try again.' };
      return {
        ok: true, contact: built.name, meta: built.meta, used: built.used, channel: channel,
        subject: channel === 'email' ? String(data.subject || '').trim() : '', message: msg
      };
    } catch (e) {
      return { ok: false, message: mapErr(e, settings).userMessage };
    }
  }

  // ============================================================
  // 3. Today brief
  // ============================================================

  function byAway(a, b) { return (a.daysAway === null ? 999 : a.daysAway) - (b.daysAway === null ? 999 : b.daysAway); }

  function collectBriefData(ssx, settings, today) {
    var h = H(), N = h.ROWS;
    var od = Number(settings.thresholdDays) || 14;

    var byName = {};
    readTable(h.sheetFor(ssx, 'contacts'), N).forEach(function (c) {
      var n = fullName(c).toLowerCase();
      if (n) byName[n] = c;
    });
    var lastLog = {};
    readTable(h.sheetFor(ssx, 'commlog'), N).forEach(function (c) {
      var n = String(c['contact'] || '').trim().toLowerCase(), d = toYmd(c['date']);
      if (n && d && (!lastLog[n] || d > lastLog[n])) lastLog[n] = d;
    });

    // Follow-ups: due today or overdue, or no contact for longer than the Settings threshold
    var followUps = [], inFollowUps = {};
    readTable(h.sheetFor(ssx, 'followups'), N).forEach(function (f) {
      if (String(f['status'] || '').trim().toLowerCase() === 'done') return;
      var name = String(f['contact'] || '').trim();
      if (!name) return;
      var next = toYmd(f['next follow-up']), last = toYmd(f['last contact']);
      var away = next ? dayDiff(next, today) : null;
      var since = last ? dayDiff(today, last) : null;
      if (!((away !== null && away <= 1) || (since !== null && since > od))) return;
      var p = byName[name.toLowerCase()] || {};
      inFollowUps[name.toLowerCase()] = true;
      followUps.push({ contact: name, type: String(p['type'] || ''), temperature: String(p['temperature'] || ''),
        nextFollowUp: next, daysAway: away, daysSinceLastContact: since, cadence: String(f['cadence'] || '') });
    });
    followUps.sort(byAway);
    followUps = followUps.slice(0, 12);

    // Deadlines: overdue or within 7 days
    var deadlines = [];
    readTable(h.sheetFor(ssx, 'transactions'), N).forEach(function (t) {
      if (String(t['status'] || '').trim().toLowerCase() === 'completed') return;
      var d = toYmd(t['date']);
      if (!d) return;
      var away = dayDiff(d, today);
      if (away > 7) return;
      deadlines.push({ deal: String(t['deal / property'] || ''), milestone: String(t['milestone'] || ''), date: d, daysAway: away });
    });
    deadlines.sort(byAway);
    deadlines = deadlines.slice(0, 12);

    // Open deals closing soon
    var closings = [];
    readTable(h.sheetFor(ssx, 'properties'), N).forEach(function (p) {
      var st = String(p['deal stage'] || '').trim().toLowerCase();
      if (st === 'closed' || st === 'lost') return;
      var d = toYmd(p['closing date']);
      if (!d) return;
      var away = dayDiff(d, today);
      if (away < -3 || away > 14) return;
      closings.push({ property: String(p['property address'] || ''), client: String(p['client name'] || ''),
        stage: String(p['deal stage'] || ''), closingDate: d, daysAway: away });
    });
    closings.sort(byAway);
    closings = closings.slice(0, 6);

    // Showings and open houses in the next 3 days
    var showings = [];
    readTable(h.sheetFor(ssx, 'showings'), N).forEach(function (s) {
      var d = toYmd(s['date']);
      if (!d) return;
      var away = dayDiff(d, today);
      if (away < 0 || away > 3) return;
      showings.push({ type: String(s['type'] || ''), property: String(s['property'] || ''), date: d, daysAway: away });
    });
    showings.sort(byAway);
    showings = showings.slice(0, 6);

    // Hot contacts with nothing logged for over a week
    var quiet = [];
    Object.keys(byName).forEach(function (n) {
      var c = byName[n];
      if (String(c['temperature'] || '').trim().toLowerCase() !== 'hot') return;
      var st = String(c['status'] || '').trim().toLowerCase();
      if (st === 'lost' || st === 'closed' || inFollowUps[n]) return;
      var since = lastLog[n] ? dayDiff(today, lastLog[n]) : null;
      if (since === null || since > 7) quiet.push({ contact: fullName(c), type: String(c['type'] || ''), daysSinceLastLogged: since });
    });
    quiet = quiet.slice(0, 5);

    var hasItems = !!(followUps.length || deadlines.length || closings.length || showings.length || quiet.length);
    return {
      hasItems: hasItems,
      data: { today: today, followUpsDue: followUps, deadlinesOverdueOrWithin7Days: deadlines,
        closingsSoon: closings, showingsNext3Days: showings, hotContactsGoneQuiet: quiet }
    };
  }

  function buildToday(ssx, brief, today) {
    var h = H(), p = h.P(), PILL = h.PILL;
    var isNew = !h.findSheet(ssx, TODAY_MARKER, TODAY_TITLE);
    var sheet = h.findOrCreate(ssx, TODAY_MARKER, TODAY_TITLE);

    try { sheet.getDataRange().breakApart(); } catch (e) { /* nothing to split */ }
    sheet.clear();
    sheet.setConditionalFormatRules([]);
    sheet.setFrozenRows(0);
    if (sheet.getMaxColumns() < 6) sheet.insertColumnsAfter(sheet.getMaxColumns(), 6 - sheet.getMaxColumns());
    if (sheet.getMaxRows() < 26) sheet.insertRowsAfter(sheet.getMaxRows(), 26 - sheet.getMaxRows());
    try { sheet.setHiddenGridlines(true); } catch (e) { /* ignore */ }
    var maxC = sheet.getMaxColumns(), maxR = sheet.getMaxRows();
    sheet.getRange(1, 1, maxR, maxC).setBackground('#FFFFFF').setFontFamily(cfg().FONT_FAMILY)
      .setFontColor(p.body).setFontSize(10).setVerticalAlignment('middle');
    [24, 90, 230, 300, 340, 24].forEach(function (w, i) { sheet.setColumnWidth(i + 1, w); });

    sheet.setRowHeight(1, 14);
    sheet.getRange(2, 2, 1, 4).merge().setValue('Today').setFontSize(24).setFontWeight('bold').setFontColor(p.deep).setHorizontalAlignment('left');
    sheet.setRowHeight(2, 42);
    sheet.getRange(3, 2, 1, 4).merge().setValue(longDate(today)).setFontSize(11).setFontColor(p.muted).setHorizontalAlignment('left');
    sheet.setRowHeight(3, 24);
    sheet.setRowHeight(4, 12);

    sheet.getRange(5, 2, 1, 4).merge().setValue('  ' + (brief.headline || 'Here is your day.'))
      .setBackground(p.lightBlue).setFontColor(p.deep).setFontWeight('bold').setFontSize(12)
      .setWrap(true).setHorizontalAlignment('left').setVerticalAlignment('middle');
    sheet.setRowHeight(5, 48);
    sheet.setRowHeight(6, 12);

    sheet.getRange(7, 2, 1, 4).setValues([['Priority', 'Who / what', 'Why', 'Suggested action']])
      .setBackground(p.banded).setFontColor(p.muted).setFontWeight('bold').setFontSize(9).setHorizontalAlignment('left')
      .setBorder(false, false, true, false, false, false, p.border, SOLID);
    sheet.getRange(7, 2).setHorizontalAlignment('center');
    sheet.setRowHeight(7, 24);

    var acts = brief.actions || [];
    var r = 8;
    if (!acts.length) {
      sheet.getRange(r, 2, 1, 4).merge().setValue('Nothing needs action today.').setFontColor(p.muted).setHorizontalAlignment('left');
      sheet.setRowHeight(r, 36);
      r += 1;
    } else {
      var vals = acts.map(function (a) { return [capital(a.priority), a.who_or_what, a.why, a.action]; });
      var body = sheet.getRange(r, 2, acts.length, 4);
      body.setValues(vals).setWrap(true).setHorizontalAlignment('left').setVerticalAlignment('middle')
        .setBorder(false, false, true, false, false, true, '#EEF2F5', SOLID);
      sheet.getRange(r, 2, acts.length, 1).setHorizontalAlignment('center').setFontWeight('bold').setFontSize(9);
      sheet.getRange(r, 3, acts.length, 1).setFontWeight('bold');
      for (var i = 0; i < acts.length; i++) sheet.setRowHeight(r + i, 46);
      var pr = sheet.getRange(r, 2, acts.length, 1);
      var rules = [];
      [['High', 'red'], ['Medium', 'amber'], ['Low', 'blue']].forEach(function (pair) {
        var c = PILL[pair[1]];
        rules.push(SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(pair[0])
          .setBackground(c[0]).setFontColor(c[1]).setRanges([pr]).build());
      });
      sheet.setConditionalFormatRules(rules);
      r += acts.length;
    }

    sheet.setRowHeight(r, 12);
    r++;
    if (brief.heads_up) {
      sheet.getRange(r, 2, 1, 4).merge().setValue('Heads up: ' + brief.heads_up).setWrap(true)
        .setFontColor(p.body).setFontSize(10).setHorizontalAlignment('left');
      sheet.setRowHeight(r, 30);
      r++;
    }
    var stamp = Utilities.formatDate(new Date(), tz(), 'HH:mm');
    sheet.getRange(r, 2, 1, 4).merge()
      .setValue('Prepared by AI at ' + stamp + ' from your Follow-ups, Transactions & Deadlines, Properties & Deals, Showings, Communication Log and Contacts tabs. Check key dates before acting. Run Real Estate AI > Today\'s brief to refresh.')
      .setWrap(true).setFontSize(9).setFontColor(p.muted).setHorizontalAlignment('left');
    sheet.setRowHeight(r, 34);

    sheet.getRange(1, 1, maxR, 1).setBackground(CANVAS);
    sheet.getRange(1, 6, maxR, maxC - 5).setBackground(CANVAS);
    if (maxR > r) sheet.getRange(r + 1, 1, maxR - r, maxC).setBackground(CANVAS);

    h.setTabColor(sheet, '#E0A800');
    if (isNew) { try { ssx.setActiveSheet(sheet); ssx.moveActiveSheet(2); } catch (e) { /* ignore */ } }
    return sheet;
  }

  function todaysBrief() {
    var ssx = ss();
    var settings = REAL_AI.Sheet.readSettings(ssx);
    var today = todayYmd();
    var collected = collectBriefData(ssx, settings, today);
    var brief;

    if (!collected.hasItems) {
      brief = { headline: 'Nothing urgent today. No follow-ups, deadlines, closings or showings need attention.', actions: [], heads_up: '' };
    } else {
      var key = REAL_AI.Setup.keyProp();
      if (!key) { ui().alert('No API key saved. Run Real Estate AI > Setup Wizard.'); return; }
      var lock = LockService.getDocumentLock();
      if (!lock.tryLock(cfg().LOCK_WAIT_MS)) { ui().alert('Another run is in progress. Please wait.'); return; }
      try {
        REAL_AI.Log.reset();
        ssx.toast('Preparing today\'s brief...', 'Real Estate AI', 60);
        var prompt = PA().buildBriefPrompt(settings, collected.data, longDate(today));
        var raw = runText(settings, prompt, key);
        var v = PA().validateBrief(raw);
        if (!v.ok) throw REAL_AI.Errors.localError('BAD_RESPONSE', v.error);
        brief = v.data;
      } catch (e) {
        var m = mapErr(e, settings);
        ui().alert('Could not prepare today\'s brief. ' + m.userMessage + (m.detail ? '\nDetails: ' + m.detail : ''));
        return;
      } finally {
        lock.releaseLock();
      }
    }
    var sheet = buildToday(ssx, brief, today);
    try { ssx.setActiveSheet(sheet); } catch (e2) { /* ignore */ }
  }

  return {
    extractContractDeadlines: extractContractDeadlines,
    openFollowUpPanel: openFollowUpPanel,
    draftFollowUp: draftFollowUp,
    todaysBrief: todaysBrief
  };
})();

// --- Menu entry points and the sidebar call (must be top-level) ---
function realAiExtractContract() { REAL_AI.AiExtras.extractContractDeadlines(); }
function realAiFollowUpMessage() { REAL_AI.AiExtras.openFollowUpPanel(); }
function realAiTodayBrief() { REAL_AI.AiExtras.todaysBrief(); }
function aiFollowUpDraft(channel) { return REAL_AI.AiExtras.draftFollowUp(channel); }