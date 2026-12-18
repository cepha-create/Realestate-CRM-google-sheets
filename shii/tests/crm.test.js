// tests/crm.test.js
// Guards the current Phase 2/3 CRM tab structure (user-authored spec): every
// table tab has headers, contacts/properties keep the key dropdowns, and the
// Dashboard/KPI builders still exist.
module.exports = function (_RA, assert) {
  const { loadAll } = require('./loadAll.js');
  const { REAL_AI } = loadAll();
  const fs = require('fs');
  const pathMod = require('path');
  const specs = REAL_AI.Crm.specs();

  assert.ok(Array.isArray(specs), 'specs is an array');
  assert.strictEqual(specs.length, 8, '8 CRM table tabs defined');

  const keys = specs.map(function (s) { return s.key; });
  ['contacts', 'followups', 'commlog', 'showings', 'properties', 'transactions', 'referrals', 'vendors'].forEach(function (k) {
    assert.ok(keys.indexOf(k) !== -1, 'tab present: ' + k);
  });

  // Every table tab must have headers.
  specs.forEach(function (s) {
    assert.ok(Array.isArray(s.headers) && s.headers.length > 0, s.key + ' has headers');
  });

  const byKey = {};
  specs.forEach(function (s) { byKey[s.key] = s; });

  // Contacts columns + dropdowns.
  const contacts = byKey.contacts;
  assert.strictEqual(contacts.headers[0], 'Type');
  assert.ok(contacts.headers.indexOf('Email') !== -1);
  assert.ok(contacts.dropdowns.some(function (d) { return d.col === 'Type'; }), 'Contacts has Type dropdown');
  assert.ok(contacts.dropdowns.some(function (d) { return d.col === 'Status'; }), 'Contacts has Status dropdown');

  // Properties & Deals has the deal flag + Deal Stage dropdown.
  const deals = byKey.properties;
  assert.strictEqual(deals.deals, true, 'Properties & Deals marks deals');
  assert.ok(deals.dropdowns.some(function (d) { return d.col === 'Deal Stage'; }), 'Deals has Deal Stage dropdown');

  // Dashboard builders still exist in the source.
  const src = fs.readFileSync(pathMod.join(__dirname, '..', 'Crm.gs'), 'utf8');
  assert.ok(src.indexOf('function buildDashboard') !== -1, 'buildDashboard exists');
  assert.ok(src.indexOf('Active deals') !== -1 || src.indexOf('Quick links') !== -1, 'KPI builder present');
};