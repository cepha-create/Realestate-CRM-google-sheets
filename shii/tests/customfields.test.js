// tests/customfields.test.js
// Guards the Option-B custom-fields feature: reading the Settings list, the
// strict prompt/schema, and the validated write-back (columns created as needed).
module.exports = function (_RA, assert) {
  const { loadAll } = require('./loadAll.js');
  const { REAL_AI } = loadAll();
  const CF = REAL_AI.CustomFields;

  // ---- getCustomFieldDefs reads a "Custom Fields" row from Settings ----
  const fakeSettings = {
    getLastRow: function () { return 2; },
    getRange: function (r, c) {
      return {
        getValue: function () {
          if (r === 1) return c === 2 ? 'Custom Fields' : 'Roof age, HVAC condition';
          return c === 2 ? 'AI Provider' : 'Gemini';
        }
      };
    }
  };
  const origGetSettings = REAL_AI.Sheet.getSettings;
  REAL_AI.Sheet.getSettings = function () { return fakeSettings; };

  const defs = CF.getCustomFieldDefs(null);
  assert.strictEqual(defs.length, 2, 'two custom fields parsed');
  assert.strictEqual(defs[0], 'Roof age', 'first field parsed');
  assert.strictEqual(defs[1], 'HVAC condition', 'second field parsed');

  // Lenient label ("Custom Fields:") + multiple separators (; and newlines).
  const fakeSettings2 = {
    getLastRow: function () { return 1; },
    getRange: function (r, c) { return { getValue: function () { return c === 2 ? 'Custom Fields:' : 'Roof age; HVAC condition\nDoors & Windows'; } }; }
  };
  REAL_AI.Sheet.getSettings = function () { return fakeSettings2; };
  const defs2 = CF.getCustomFieldDefs(null);
  assert.strictEqual(defs2.length, 3, 'parses ; and newline separators');
  assert.strictEqual(defs2[2], 'Doors & Windows', 'field with & kept intact');
  REAL_AI.Sheet.getSettings = origGetSettings;

  // ---- strict schema + prompt include the custom fields ----
  const p = CF.buildCustomFieldsPrompt({ provider: 'GEMINI' }, ['Roof age', 'HVAC condition'], 'analysis...');
  assert.strictEqual(p.schema.additionalProperties, false);
  assert.strictEqual(p.schema.properties.custom_fields.additionalProperties, false);
  assert.strictEqual(p.schema.properties.custom_fields.properties['Roof age'].type, 'string');
  assert.strictEqual(p.schema.properties.custom_fields.required.indexOf('HVAC condition') !== -1, true);
  assert.ok(p.user.indexOf('Roof age, HVAC condition') !== -1, 'prompt lists custom fields');
  assert.ok(p.user.indexOf('not stated in the report') !== -1, 'honesty rule present');

  // ---- fillRowCustomFields writes into (created) columns ----
  let lastCol = 2;
  const headers = {};
  const vals = {};
  const hub = {
    getLastColumn: function () { return lastCol; },
    getRange: function (r, c) {
      return {
        setValue: function (v) { if (r === 1) { headers[c] = v; if (c > lastCol) lastCol = c; } else { vals[c] = v; } },
        setWrap: function () {}
      };
    }
  };
  REAL_AI.Sheet.getSettings = function () { return fakeSettings; };
  REAL_AI.Sheet.findHeaderColumn = function () { return 0; };
  REAL_AI.Sheet.readRowByHeaders = function () {
    return {
      'property address': '123', 'client name': 'A', 'defects found': 1,
      'major defects (with severity)': '• Minor • test', 'maintenance items': '',
      'estimated repair range (low / high)': '$1 - $2', 'cost notes': '', 'inspection limitations': ''
    };
  };
  REAL_AI.Providers.callText = function () {
    return JSON.stringify({ custom_fields: { 'Roof age': '20 years', 'HVAC condition': 'AC unit 10 yrs' } });
  };

  const res = CF.fillRowCustomFields(hub, 2, { provider: 'GEMINI' }, 'KEY');
  assert.strictEqual(res.ok, true, 'fill succeeds');
  assert.strictEqual(res.filled, 2, 'two fields filled');
  assert.strictEqual(headers[3], 'Roof age', 'created column header for first field');
  assert.strictEqual(headers[4], 'HVAC condition', 'created column header for second field');
  assert.strictEqual(vals[3], '20 years', 'first value written');
  assert.strictEqual(vals[4], 'AC unit 10 yrs', 'second value written');

  // Missing custom-fields config returns a clear message.
  REAL_AI.Sheet.getSettings = function () { return null; };
  const empty = CF.fillRowCustomFields(hub, 2, { provider: 'GEMINI' }, 'KEY');
  assert.strictEqual(empty.ok, false, 'no config -> not ok');
  assert.ok(empty.message.indexOf('No custom fields') !== -1, 'clear message when unconfigured');
  REAL_AI.Sheet.getSettings = origGetSettings;
};