// tests/namedranges.test.js
// Guards the Settings named-range re-pointing after a rebuild: it must register
// the value ranges even if removeNamedRange(name) would throw ("does not exist"),
// and remove any old range by object reference instead.
module.exports = function (_RA, assert) {
  const { loadAll } = require('./loadAll.js');
  const { REAL_AI } = loadAll();

  const setCalls = [];
  let removedByNameCalls = 0;
  let removedByRefCalls = 0;

  const sheet = {
    getLastRow: function () { return 8; },
    getRange: function (r, c, rows, cols) {
      if (rows) {
        // list-scan block: no 'dropdown options' header -> no list ranges
        const out = [];
        for (let i = 0; i < rows; i++) { const row = []; for (let j = 0; j < cols; j++) row.push(''); out.push(row); }
        return { getValues: function () { return out; } };
      }
      return {
        getValue: function () {
          if (c === 2) {
            if (r === 1) return 'Default Commission Rate (%)';
            if (r === 3) return 'Currency';
            if (r === 5) return 'Follow-up overdue threshold (days)';
          }
          return '';
        }
      };
    }
  };

  const fakeSS = {
    getNamedRanges: function () {
      return [
        { getName: function () { return 'SettingsCommissionRate'; }, remove: function () { removedByRefCalls++; } }
      ];
    },
    removeNamedRange: function (name) { removedByNameCalls++; throw new Error('The named range "' + name + '" does not exist.'); },
    setNamedRange: function (name) { setCalls.push(name); }
  };

  REAL_AI.Sheet.defineSettingsNamedRanges(fakeSS, sheet);

  assert.strictEqual(removedByRefCalls, 1, 'old commission range removed by reference');
  assert.strictEqual(removedByNameCalls, 0, 'removeNamedRange(name) is never called (would throw)');
  ['SettingsCommissionRate', 'SettingsCurrency', 'SettingsOverdueDays'].forEach(function (n) {
    assert.ok(setCalls.indexOf(n) !== -1, 'registered: ' + n);
  });
};