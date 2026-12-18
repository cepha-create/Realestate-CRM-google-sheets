// tests/integration.test.js
// Loads every .gs into one vm context in Apps Script order, then verifies:
//  - no duplicate global names
//  - no load-time CONFIG capture anti-pattern
//  - REAL_AI.SelfCheck.selfCheck() passes (every CONFIG path + function exists)
module.exports = function (REAL_AI, assert) {
  const { loadAll, duplicateGlobals, loadTimeConfigCaptures, gsFiles } = require('./loadAll.js');
  const pathMod = require('path');

  const dupes = duplicateGlobals();
  assert.deepStrictEqual(dupes, [], 'duplicate globals: ' + (dupes.length ? dupes.join('; ') : 'none'));

  // Google remaps global functions named 'AI' or 'GEMINI'; none may be exposed.
  const reserved = [];
  gsFiles().forEach(function (f) {
    const src = require('fs').readFileSync(pathMod.join(__dirname, '..', f), 'utf8');
    for (const m of src.matchAll(/^(?:function\s+|var\s+)([A-Za-z0-9_$]+)/gm)) {
      if (m[1] === 'AI' || m[1] === 'GEMINI') reserved.push(f + ':' + m[1]);
    }
  });
  assert.deepStrictEqual(reserved, [], 'reserved global names AI/GEMINI: ' + reserved.join(', '));

  const captures = loadTimeConfigCaptures();
  assert.deepStrictEqual(captures, [], 'load-time CONFIG capture in: ' + (captures.length ? captures.join(', ') : 'none'));

  let loaded;
  try {
    loaded = loadAll().REAL_AI;
  } catch (e) {
    assert.fail('loading all .gs in Apps Script order threw: ' + e.message);
    return;
  }

  const res = loaded.SelfCheck.selfCheck();
  assert.strictEqual(res.ok, true, 'selfCheck failed: ' + res.messages.join('; '));
  assert.ok(gsFiles().length >= 11, 'expected at least 11 .gs files, got ' + gsFiles().length);

  // ---- chip-sensitive PDF link reading (smart chips / hyperlink runs / plain) ----
  function fakeSheet(cellVal, richValue) {
    return {
      getLastColumn: function () { return 3; },
      getRange: function (r, c, rows, cols) {
        if (r === 1 && c === 1) return { getValues: function () { return [['Property Address', 'Client Name', 'PDF Link (Google Drive)']]; } };
        return { getRichTextValue: function () { return richValue; }, getValue: function () { return cellVal; } };
      }
    };
  }
  const chipRich = { getLinkUrl: function () { return 'https://drive.google.com/file/d/ABC123/view'; }, getRuns: function () { return []; } };
  assert.strictEqual(loaded.Sheet.readPdfLink(fakeSheet('', chipRich), 2), 'https://drive.google.com/file/d/ABC123/view');
  const runRich = { getLinkUrl: function () { return null; }, getRuns: function () { return [{ getLinkUrl: function () { return 'https://drive.google.com/file/d/DEF456/view'; } }]; } };
  assert.strictEqual(loaded.Sheet.readPdfLink(fakeSheet('Display label', runRich), 2), 'https://drive.google.com/file/d/DEF456/view');
  assert.strictEqual(loaded.Sheet.readPdfLink(fakeSheet('https://drive.google.com/file/d/GHI789/view', null), 2), 'https://drive.google.com/file/d/GHI789/view');
};