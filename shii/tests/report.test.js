// tests/report.test.js
// Verifies the report-panel parsing against the current defect/severity format
// used in the Hub ("• Minor • location: text. (p. 5)") plus the older "[Minor]"
// form, and that buildData assembles a report object from stored cells.
module.exports = function (_RA, assert) {
  const { loadAll } = require('./loadAll.js');
  const { REAL_AI } = loadAll();
  const P = REAL_AI.Report;

  // New cosmetic format.
  const a = P.parseDefectLine('• Major • Roof: cracked shingles. (p. 12)');
  assert.strictEqual(a.severity, 'major');
  assert.strictEqual(a.page, '12');
  assert.ok(a.text.indexOf('Roof') !== -1 && a.text.indexOf('cracked shingles') !== -1, 'text retained');
  assert.strictEqual(a.text.indexOf('(p.') , -1, 'page suffix stripped');

  // Older bracketed format.
  const b = P.parseDefectLine('• [Critical] smoke alarm missing in hallway (p. 3)');
  assert.strictEqual(b.severity, 'critical');
  assert.strictEqual(b.page, '3');

  // No severity token -> severity null but text kept.
  const c = P.parseDefectLine('• just a note');
  assert.strictEqual(c.severity, null);
  assert.strictEqual(c.text, 'just a note');

  // Empty line -> null.
  assert.strictEqual(P.parseDefectLine('   '), null);

  // buildData assembles a report from stored Hub cells.
  const hub = {}; // buildData only uses REAL_AI.Sheet.readRowByHeaders
  REAL_AI.Sheet.readRowByHeaders = function () {
    return {
      'property address': '123 Sample St',
      'client name': 'Alex & Morgan',
      'status': 'Done',
      'defects found': 2,
      'highest severity': 'Major',
      'estimated repair range (low / high)': '$8,000 - $18,000',
      'cost notes': 'Estimated.',
      'last run': '2026-10-10 12:00 (5.2 s)',
      'major defects (with severity)': '• Major • Roof: cracked shingles. (p. 12)\n• Minor • Paint: peeling trim. (p. 11)',
      'maintenance items': '• Clean dryer vent. (p. 31)\n• Gutter cleaning. (p. 33)',
      'inspection limitations': '• Attic only partially accessed',
      'error details': ''
    };
  };
  const d = P.buildData(hub, 2);
  assert.strictEqual(d.address, '123 Sample St');
  assert.strictEqual(d.defectsCount, '2');
  assert.strictEqual(d.range, '$8,000 - $18,000');
  assert.strictEqual(d.defects.length, 2);
  assert.strictEqual(d.defects[0].severity, 'major');
  assert.strictEqual(d.defects[0].page, '12');
  assert.strictEqual(d.maintenance.length, 2);
  assert.strictEqual(d.maintenance[0].page, '31');
  assert.strictEqual(d.limitations.length, 1);
  assert.strictEqual(d.hasResults, true);
};