// tests/code-behavior.test.js
// Drives REAL_AI.Code.processRow with a fake hub + stubbed services to verify the
// error-display rules without a live sheet. Default run = stage 1 (PDF analysis)
// + optional next-steps; the client email is NOT part of the default run (it is
// generated on demand). Next-steps failures are non-fatal.
module.exports = function (_RA, assert) {
  const { loadAll } = require('./loadAll.js');
  const { REAL_AI } = loadAll();

  const store = {};
  const chipValues = [];
  const range = {
    setValue: function (v) { chipValues.push(v); },
    setWrap: function () {}, setVerticalAlignment: function () {},
    setBackground: function () {}, setFontColor: function () {},
    setHorizontalAlignment: function () {}, setFontWeight: function () {},
    setWrapStrategy: function () {}, setNumberFormat: function () {}
  };
  const hub = { getRange: function () { return range; }, getDataRange: function () { return range; }, setRowHeight: function () {} };

  REAL_AI.Sheet.findHeaderColumn = function () { return 1; };
  REAL_AI.Sheet.writeValueByHeader = function (h, r, header, value) { store[header] = value; };
  REAL_AI.Sheet.readRowByHeaders = function () { return {}; };
  REAL_AI.Sheet.readPdfLink = function () { return 'https://drive.google.com/file/d/X/view'; };
  REAL_AI.Drive.getBlobByUrl = function () { return { ok: true, blob: {}, sizeBytes: 10 }; };
  // Multi-file: a single PDF by default, so the single-file provider path runs.
  REAL_AI.Files.readLinks = function () { return ['https://drive.google.com/file/d/X/view']; };
  REAL_AI.Files.openFiles = function () { return { ok: true, files: [{ name: 'report.pdf', kind: 'pdf', mime: 'application/pdf', blob: {}, text: '', sizeBytes: 10 }] }; };
  REAL_AI.Providers.callInspectionFiles = function () { return stage1Text; };
  REAL_AI.Setup.keyProp = function () { return 'KEY'; };

  const settings = { provider: 'GEMINI', userName: 'T', currency: 'USD', region: 'R', customInstructions: '' };
  const stage1Text = JSON.stringify({
    property_summary: 's', report_states_no_major_defects: false,
    major_defects: [{ issue: 'Roof', location: 'Front', severity: 'major', page_reference: '5', safety_related: false, estimated_cost_low: 100, estimated_cost_high: 200 }],
    maintenance_items: [], estimated_repair_total_low: 100, estimated_repair_total_high: 200,
    cost_is_estimate: true, cost_confidence_note: 'n', inspection_limitations: []
  });
  const nextStepsText = JSON.stringify({ recommended_next_steps: ['Get two quotes'] });
  function reset() {
    Object.keys(store).forEach(function (k) { delete store[k]; });
    chipValues.length = 0;
  }

  // 1) Stage 1 failure: Status is 'Error: see Error Details'; output columns untouched.
  REAL_AI.Providers.callInspection = function () { throw new Error('api exploded'); };
  reset(); store['Major Defects (with severity)'] = 'OLD';
  REAL_AI.Code.processRow(hub, 2, settings, null);
  assert.strictEqual(store['Status'], 'Error: see Error Details');
  assert.strictEqual(store['Major Defects (with severity)'], 'OLD');
  assert.ok(String(store['Error Details'] || '').indexOf('api') !== -1, 'error details should contain the technical reason');
  assert.ok(String(store['Last Run'] || '').indexOf(' s)') !== -1, 'Last Run shows elapsed seconds');

  // 2) Next-steps failure is non-fatal: stage-1 results kept, status 'Done'.
  REAL_AI.Providers.callInspection = function () { return stage1Text; };
  REAL_AI.Providers.callText = function () { throw new Error('next steps exploded'); };
  reset(); store['Major Defects (with severity)'] = 'OLD';
  const r2 = REAL_AI.Code.processRow(hub, 2, settings, null);
  assert.strictEqual(r2.ok, true);
  assert.strictEqual(store['Status'], 'Done');
  assert.ok(String(store['Major Defects (with severity)'] || '').length > 0, 'stage-1 results kept');
  assert.strictEqual(store['Draft Email to Client'], undefined, 'email is not part of the default run');
  assert.ok(chipValues.indexOf('Major') !== -1, 'severity chip written on stage 1');

  // 3) Successful run clears the previous error, writes next steps + chip, not email.
  REAL_AI.Providers.callText = function () { return nextStepsText; };
  reset(); store['Error Details'] = 'PREVIOUS ERROR';
  const r3 = REAL_AI.Code.processRow(hub, 2, settings, null);
  assert.strictEqual(r3.ok, true);
  assert.strictEqual(store['Status'], 'Done');
  assert.strictEqual(store['Error Details'], '');
  assert.ok(String(store['Recommended Next Steps'] || '').indexOf('Get two quotes') !== -1, 'next steps written');
  assert.strictEqual(store['Draft Email to Client'], undefined, 'email not written on the default run');

  // 4) A failing re-run replaces the prior error details (not left stale).
  REAL_AI.Providers.callInspection = function () { throw new Error('bad again'); };
  reset(); store['Error Details'] = 'PREVIOUS';
  REAL_AI.Code.processRow(hub, 2, settings, null);
  assert.strictEqual(store['Status'], 'Error: see Error Details');
  assert.ok(String(store['Error Details'] || '').indexOf('bad again') !== -1, 'new error written');

  // 5) Multiple files: processRow routes to callInspectionFiles and completes.
  REAL_AI.Providers.callInspection = function () { throw new Error('single path must not run'); };
  REAL_AI.Providers.callInspectionFiles = function () { return stage1Text; };
  REAL_AI.Providers.callText = function () { return nextStepsText; };
  REAL_AI.Files.openFiles = function () {
    return { ok: true, files: [
      { name: 'a.pdf', kind: 'pdf', mime: 'application/pdf', blob: {}, text: '', sizeBytes: 1 },
      { name: 'b.txt', kind: 'text', mime: 'text/plain', blob: null, text: 'notes', sizeBytes: 5 }
    ] };
  };
  reset();
  const r5 = REAL_AI.Code.processRow(hub, 2, settings, null);
  assert.strictEqual(r5.ok, true, 'multi-file run succeeds');
  assert.strictEqual(store['Status'], 'Done');
  assert.ok(String(store['Recommended Next Steps'] || '').indexOf('Get two quotes') !== -1, 'next steps written after multi-file run');
};