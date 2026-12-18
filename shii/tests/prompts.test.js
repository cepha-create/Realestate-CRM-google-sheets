// tests/prompts.test.js
module.exports = function (REAL_AI, assert) {
  const settings = { userName: 'Jane Agent', currency: 'USD', region: 'Austin, TX, USA' };

  // Stage 1 (PDF analysis)
  const s1 = REAL_AI.Prompts.buildStage1Prompt(settings, 'Be concise and friendly.');
  assert.ok(s1.system.indexOf('safety') !== -1, 'system mentions safety ranking');
  assert.ok(s1.system.indexOf('USD') !== -1);
  assert.ok(s1.system.indexOf('Austin, TX, USA') !== -1);
  assert.ok(s1.user.indexOf('Jane Agent') !== -1);
  assert.ok(s1.user.indexOf('Be concise and friendly.') !== -1);
  assert.strictEqual(s1.schema.type, 'object');
  assert.strictEqual(s1.schema.additionalProperties, false);
  const defect = s1.schema.properties.major_defects.items;
  assert.strictEqual(defect.additionalProperties, false);
  assert.ok(defect.required.includes('severity'));
  assert.ok(defect.required.includes('safety_related'));
  assert.ok(s1.schema.required.includes('inspection_limitations'));
  assert.ok(s1.schema.required.includes('maintenance_items'));

  // Stage 2 (text-only email + steps) - new required fields, strict.
  const s2 = REAL_AI.Prompts.buildStage2Prompt(settings, '{stage1}', 'Be friendly');
  assert.strictEqual(s2.schema.additionalProperties, false);
  assert.ok(s2.schema.required.includes('recommended_next_steps'));
  assert.ok(s2.schema.required.includes('draft_email_to_client'));
  assert.ok(s2.user.indexOf('{stage1}') !== -1);

  // Custom instructions are length-limited and cannot change the schema shape.
  const long = REAL_AI.Prompts.buildStage1Prompt(settings, 'x'.repeat(5000));
  const idx = long.user.indexOf('CUSTOM INSTRUCTIONS');
  const block = long.user.slice(idx).split('END CUSTOM INSTRUCTIONS')[0];
  assert.ok(block.length <= REAL_AI.CONFIG.MAX_CUSTOM_INSTRUCTIONS + 60);
};