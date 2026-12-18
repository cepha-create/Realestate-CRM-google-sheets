// Validate.gs
// PURE LOGIC - parse/validate the AI responses, format defects/maintenance/
// limitations/steps for display, and parse the Settings sheet into unique labels.
// Node-tested.
//
// Display style (one short line per item):
//   Defects:     "• Moderate · Loose shower door (Second-floor ensuite): Door is insecure and could fall. (p. 9)"
//   Maintenance: "• Clean dryer vent and HRV intake (p. 2)"
//   Limitations: "• Attic only partly accessible (p. 10)"
//   Next steps:  "• Hire a licensed gas technician to inspect the furnace."
// Older responses (issue/item fields, plain-string limitations) are still accepted.

var REAL_AI = REAL_AI || {};

REAL_AI.Validate = (function () {

  var DOT = '\u00b7';       // middle dot
  var BULLET = '\u2022';    // bullet
  var ELLIPSIS = '\u2026';  // ellipsis

  function parseJson(text) {
    if (typeof text !== 'string' || !text.trim()) {
      return { ok: false, error: 'AI returned no text.' };
    }
    var cleaned = text.trim();
    cleaned = cleaned.replace(/^```(?:json)?[\r\n]*/i, '').replace(/[\r\n]*```$/i, '').trim();
    try {
      return { ok: true, data: JSON.parse(cleaned) };
    } catch (e) {
      return { ok: false, error: 'The AI response was not valid JSON.' };
    }
  }

  function isNumber(v) { return typeof v === 'number' && isFinite(v); }
  function isString(v) { return typeof v === 'string'; }
  function isArr(v) { return Array.isArray(v); }

  var SEVERITIES = ['critical', 'major', 'moderate', 'minor'];
  function sevIndex(s) { var i = SEVERITIES.indexOf(String(s).toLowerCase()); return i === -1 ? 10 : i; }

  // ---------- Small text helpers ----------

  // Trim and shorten at a word boundary, adding an ellipsis.
  function clip(s, max) {
    s = String(s || '').replace(/\s+/g, ' ').trim();
    if (s.length <= max) return s;
    var cut = s.slice(0, max);
    var sp = cut.lastIndexOf(' ');
    if (sp > max * 0.6) cut = cut.slice(0, sp);
    return cut.replace(/[\s,;:.\-]+$/, '') + ELLIPSIS;
  }

  // Uppercase only the first character (sentence case start).
  function upFirst(s) {
    s = String(s || '').trim();
    return s ? s.charAt(0).toUpperCase() + s.slice(1) : '';
  }

  function endSentence(s) {
    s = String(s || '').trim();
    if (!s) return '';
    return /[.!?\u2026]$/.test(s) ? s : s + '.';
  }

  function cap(s) { return String(s).toUpperCase().slice(0, 1) + String(s).toLowerCase().slice(1); }

  // Reduce a page_reference like "Page 9, Second Level" or "14, Filter Type" to a
  // bare page number, range or list: "9", "14", "9-11", "9, 11".
  function normalizePageRef(s) {
    var text = String(s || '');
    var range = text.match(/(\d+)\s*(?:-|\u2013|\u2014|to)\s*(\d+)/i);
    if (range) {
      var a = Number(range[1]), b = Number(range[2]);
      if (a === b) return String(a);
      return Math.min(a, b) + '-' + Math.max(a, b);
    }
    var found = text.match(/\d+/g);
    if (!found) return '';
    var seen = {};
    var nums = [];
    for (var i = 0; i < found.length; i++) {
      var n = Number(found[i]);
      if (!isNaN(n) && !seen[n]) { seen[n] = true; nums.push(n); }
    }
    nums.sort(function (x, y) { return x - y; });
    return nums.join(', ');
  }

  // ---------- Stage 1 validation ----------

  function validateInspection(obj) {
    if (!obj || typeof obj !== 'object') return { ok: false, error: 'The AI did not return an object.' };
    if (!isString(obj.property_summary)) return { ok: false, error: 'Missing property_summary.' };
    if (!isArr(obj.major_defects)) return { ok: false, error: 'Missing major_defects.' };
    if (!isArr(obj.maintenance_items)) return { ok: false, error: 'Missing maintenance_items.' };
    if (!isNumber(obj.estimated_repair_total_low) || !isNumber(obj.estimated_repair_total_high)) return { ok: false, error: 'Missing valid repair totals.' };
    if (obj.estimated_repair_total_low < 0 || obj.estimated_repair_total_high < obj.estimated_repair_total_low) {
      return { ok: false, error: 'Repair totals are out of order or negative.' };
    }
    if (!isArr(obj.inspection_limitations)) obj.inspection_limitations = [];
    if (typeof obj.report_states_no_major_defects !== 'boolean') obj.report_states_no_major_defects = false;
    if (typeof obj.cost_is_estimate !== 'boolean') obj.cost_is_estimate = true;
    if (!isString(obj.cost_confidence_note)) obj.cost_confidence_note = '';

    obj.major_defects = obj.major_defects.slice(0, 10);
    obj.maintenance_items = obj.maintenance_items.slice(0, 10);

    for (var i = 0; i < obj.major_defects.length; i++) {
      var d = obj.major_defects[i];
      if (!d || typeof d !== 'object') return { ok: false, error: 'A defect is not an object.' };
      var hasTitle = isString(d.title) && d.title.trim();
      var hasIssue = isString(d.issue) && d.issue.trim();
      if (!hasTitle && !hasIssue) return { ok: false, error: 'A defect is missing its title.' };
      if (!isString(d.title)) d.title = '';
      if (!isString(d.detail)) d.detail = '';
      if (SEVERITIES.indexOf(String(d.severity).toLowerCase()) === -1) d.severity = 'minor';
      if (typeof d.safety_related !== 'boolean') d.safety_related = false;
      if (!isString(d.location)) d.location = '';
      d.page_reference = normalizePageRef(d.page_reference);
      if (!isNumber(d.estimated_cost_low) || !isNumber(d.estimated_cost_high)) { d.estimated_cost_low = 0; d.estimated_cost_high = 0; }
    }

    for (var m = 0; m < obj.maintenance_items.length; m++) {
      var it = obj.maintenance_items[m];
      if (!it || typeof it !== 'object') return { ok: false, error: 'A maintenance item is not an object.' };
      var hasT = isString(it.title) && it.title.trim();
      var hasI = isString(it.item) && it.item.trim();
      if (!hasT && !hasI) return { ok: false, error: 'A maintenance item is missing its title.' };
      if (!isString(it.title)) it.title = '';
      it.page_reference = normalizePageRef(it.page_reference);
    }

    // Limitations: accept strings (old format) or { text, page_reference }.
    var limits = [];
    for (var l = 0; l < obj.inspection_limitations.length && limits.length < 10; l++) {
      var x = obj.inspection_limitations[l];
      if (isString(x) && x.trim()) {
        limits.push({ text: x.trim(), page_reference: '' });
      } else if (x && typeof x === 'object' && isString(x.text) && x.text.trim()) {
        limits.push({ text: x.text.trim(), page_reference: normalizePageRef(x.page_reference) });
      }
    }
    obj.inspection_limitations = limits;

    return { ok: true, data: obj };
  }

  // ---------- Legacy stage 2 validation (email + next steps) ----------

  function validateEmail(obj) {
    if (!obj || typeof obj !== 'object') return { ok: false, error: 'The AI did not return an object.' };
    if (!isArr(obj.recommended_next_steps)) return { ok: false, error: 'Missing recommended_next_steps.' };
    if (!isString(obj.draft_email_to_client)) return { ok: false, error: 'Missing draft email.' };
    obj.recommended_next_steps = obj.recommended_next_steps.slice(0, 6);
    return { ok: true, data: obj };
  }

  // ---------- Display formatters ----------

  function pageSuffix(ref) {
    var pg = normalizePageRef(ref);
    return pg ? ' (p. ' + pg + ')' : '';
  }

  function formatDefects(defects) {
    var list = (defects || []).slice().sort(function (a, b) {
      if (a.safety_related !== b.safety_related) return a.safety_related ? -1 : 1;
      return sevIndex(a.severity) - sevIndex(b.severity);
    });
    return list.map(function (d) {
      var head = BULLET + ' ' + cap(d.severity) + ' ' + DOT + ' ';
      var title = clip(upFirst(d.title), 70);
      var loc = clip(d.location, 40);
      var line;
      if (title) {
        line = head + title;
        if (loc) line += ' (' + loc + ')';
        var detail = clip(upFirst(d.detail), 160);
        if (detail) line += ': ' + endSentence(detail);
      } else {
        // Older format: a single "issue" sentence.
        line = head + (loc ? loc + ': ' : '') + endSentence(clip(upFirst(d.issue), 200));
      }
      return line + pageSuffix(d.page_reference);
    }).join('\n');
  }

  function formatMaintenance(items) {
    return (items || []).slice(0, 10).map(function (it) {
      var text = clip(upFirst(it.title || it.item), 90);
      return BULLET + ' ' + text + pageSuffix(it.page_reference);
    }).join('\n');
  }

  function formatLimitations(items) {
    return (items || []).slice(0, 10).map(function (x) {
      var text = isString(x) ? x : (x && x.text);
      var ref = isString(x) ? '' : (x && x.page_reference);
      return BULLET + ' ' + clip(upFirst(text), 100) + pageSuffix(ref);
    }).join('\n');
  }

  function formatSteps(items) {
    return (items || []).slice(0, 6).map(function (s) {
      return BULLET + ' ' + endSentence(clip(upFirst(s), 140));
    }).join('\n');
  }

  // ---------- Settings parser (pure) ----------
  // Takes a 2D label/value array. Stops at the dropdown-options divider so a later
  // 'Currency' list label cannot override the real setting value. Header rows are skipped.
  function buildSettingsMap(rows) {
    var map = {};
    for (var r = 0; r < rows.length; r++) {
      var label = String(rows[r][0] || '').trim().toLowerCase();
      if (!label) continue;
      if (label.indexOf('list options') !== -1 || label.indexOf('dropdown options') !== -1) break;
      if (label === 'field' || label === 'value') continue;
      map[label] = (rows[r].length > 1) ? rows[r][1] : '';
    }
    return map;
  }

  return {
    parseJson: parseJson,
    validateInspection: validateInspection,
    validateEmail: validateEmail,
    normalizePageRef: normalizePageRef,
    formatDefects: formatDefects,
    formatMaintenance: formatMaintenance,
    formatLimitations: formatLimitations,
    formatSteps: formatSteps,
    buildSettingsMap: buildSettingsMap
  };
})();