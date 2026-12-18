// tests/validate.test.js
module.exports = function (REAL_AI, assert) {
  const V = REAL_AI.Validate;

  // Stage 1 valid payload
  const good = {
    property_summary: 'ok',
    report_states_no_major_defects: false,
    major_defects: [{
      issue: 'CO alarm missing', location: 'Basement', severity: 'critical', page_reference: 'p17',
      safety_related: true, estimated_cost_low: 100, estimated_cost_high: 300
    }],
    maintenance_items: [{ item: 'Clean dryer vent', location: 'Laundry', page_reference: 'p31', notes: 'recommended' }],
    estimated_repair_total_low: 10,
    estimated_repair_total_high: 20,
    cost_is_estimate: true,
    cost_confidence_note: 'market-based estimate',
    inspection_limitations: ['Attic partially accessed']
  };
  let r = V.validateInspection(JSON.parse(JSON.stringify(good)));
  assert.strictEqual(r.ok, true);

  // Missing required field fails
  const bad = V.validateInspection({ major_defects: [], maintenance_items: [], estimated_repair_total_low: 1, estimated_repair_total_high: 2 });
  assert.strictEqual(bad.ok, false);

  // Stage 2 valid + failure
  const e2 = V.validateEmail({ recommended_next_steps: ['a', 'b'], draft_email_to_client: 'Hi' });
  assert.strictEqual(e2.ok, true);
  assert.strictEqual(V.validateEmail({ draft_email_to_client: 'Hi' }).ok, false);

  // formatDefects: safety items must sort first, and use [Severity] + location + issue + page
  const sorted = V.formatDefects([
    { issue: 'Cosmetic', location: 'Kitchen', severity: 'minor', page_reference: 'p3', safety_related: false },
    { issue: 'Smoke detector not to code', location: 'Hall', severity: 'minor', page_reference: '5', safety_related: true }
  ]);
  const first = sorted.split('\n')[0];
  assert.ok(first.indexOf('Smoke detector') !== -1, 'safety item must be first: ' + sorted);
  assert.ok(first.indexOf('Minor') !== -1, 'severity label present in first line: ' + sorted);
  assert.ok(first.indexOf('(p. 5)') !== -1);

  // No-major-defects report: nothing above minor unless urgent (validator keeps severity)
  const noMajor = V.validateInspection(Object.assign(JSON.parse(JSON.stringify(good)), {
    report_states_no_major_defects: true,
    major_defects: [{ issue: 'caulk', location: '', severity: 'minor', page_reference: '', safety_related: false, estimated_cost_low: 0, estimated_cost_high: 0 }]
  }));
  assert.strictEqual(noMajor.ok, true);
  assert.strictEqual(noMajor.data.major_defects[0].severity, 'minor');

  // Serious-defects report keeps high severity
  const serious = V.validateInspection(Object.assign(JSON.parse(JSON.stringify(good)), {
    major_defects: [{ issue: 'elec', location: '', severity: 'critical', page_reference: '', safety_related: true, estimated_cost_low: 100, estimated_cost_high: 500 }]
  }));
  assert.strictEqual(serious.data.major_defects[0].severity, 'critical');

  // buildSettingsMap: a later duplicated 'Currency' list label must NOT override the setting.
  const rows = [
    ['Field', 'Value'],
    ['Provider', 'GEMINI'],
    ['Currency', 'USD'],
    ['LIST OPTIONS (edit these to change dropdowns)', ''],
    ['Currency Options', 'USD, CAD, AUD, GBP, EUR']
  ];
  const map = V.buildSettingsMap(rows);
  assert.strictEqual(map['currency'], 'USD');
  assert.strictEqual(map['provider'], 'GEMINI');

  // New layout divider is 'Dropdown options'; nothing after it overrides settings.
  const rows2 = [['AI Provider', 'Gemini'], ['Currency', 'USD'], ['Dropdown options', ''], ['Currency Options', 'USD, CAD']];
  const map2 = V.buildSettingsMap(rows2);
  assert.strictEqual(map2['ai provider'], 'Gemini');
  assert.strictEqual(map2['currency'], 'USD');
  assert.strictEqual(map2['currency options'], undefined);

  // Page references normalize to page number/range only (no section names).
  assert.strictEqual(V.normalizePageRef('Page 9, Second Level'), '9');
  assert.strictEqual(V.normalizePageRef('Page 14, Filter Type'), '14');
  assert.strictEqual(V.normalizePageRef('9-11'), '9-11');
  assert.strictEqual(V.normalizePageRef('p. 7'), '7');
  assert.strictEqual(V.normalizePageRef(''), '');

  // Validator normalizes page references inside defects + maintenance.
  const withRefs = V.validateInspection(JSON.parse(JSON.stringify(good)));
  withRefs.data.major_defects[0].page_reference = 'Page 17, Second Level';
  const norm = V.validateInspection(withRefs.data);
  assert.strictEqual(norm.data.major_defects[0].page_reference, '17');
};