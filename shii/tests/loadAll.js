// tests/loadAll.js
// Loads every .gs file into ONE vm context in the same (alphabetical) order Apps
// Script uses, with stub service objects, and detects duplicate globals and the
// load-time CONFIG-capture anti-pattern.
const fs = require('fs');
const path = require('path');
const vm = require('vm');

const ROOT = path.join(__dirname, '..');

function gsFiles() {
  return fs.readdirSync(ROOT)
    .filter(function (f) { return f.endsWith('.gs'); })
    .sort(function (a, b) { return a.localeCompare(b); });
}

function loadAll() {
  const files = gsFiles();
  const code = files.map(function (f) { return fs.readFileSync(path.join(ROOT, f), 'utf8'); }).join('\n');
  const props = {
    getProperty: function () { return null; },
    setProperty: function () {},
    deleteProperty: function () {}
  };
  const uiStub = {
    alert: function () { return true; },
    Button: { OK: 1, YES: 1, NO: 0, OK_CANCEL: 0 },
    ButtonSet: { OK: 1, OK_CANCEL: 0, YES_NO: 0 },
    prompt: function () { return { getSelectedButton: function () { return 1; }, getResponseText: function () { return ''; } }; }
  };
  const sandbox = {
    console,
    SpreadsheetApp: {
      flush: function () {},
      getUi: function () { return uiStub; },
      getActiveSpreadsheet: function () { return { getUi: function () { return uiStub; } }; },
      getActiveSheet: function () { return { getSheetId: function () { return 1; } }; },
      newDataValidation: function () {
        return {
          requireValueInList: function () { return this; },
          requireNumberBetween: function () { return this; },
          setAllowInvalid: function () { return this; },
          setHelpText: function () { return this; },
          build: function () { return {}; }
        };
      },
      newConditionalFormatRule: function () {
        return {
          whenTextContains: function () { return this; },
          setBackground: function () { return this; },
          setFontColor: function () { return this; },
          build: function () { return {}; }
        };
      },
      BorderStyle: { SOLID: 'SOLID' },
      GroupControlTogglePosition: { BEFORE: 'BEFORE', AFTER: 'AFTER' },
      WrapStrategy: { CLIP: 'CLIP', OVERFLOW: 'OVERFLOW', WRAP: 'WRAP' }
    },
    DriveApp: {},
    UrlFetchApp: {},
    LockService: { getDocumentLock: function () { return { tryLock: function () { return true; }, releaseLock: function () {} }; } },
    Utilities: { sleep: function () {}, formatDate: function () { return ''; }, base64Encode: function () { return ''; } },
    Session: { getScriptTimeZone: function () { return 'America/New_York'; } },
    PropertiesService: { getUserProperties: function () { return props; } }
  };
  sandbox.REAL_AI = {};
  vm.createContext(sandbox);
  vm.runInContext(code, sandbox, { filename: 'all.gs' });
  return { REAL_AI: sandbox.REAL_AI, files: files, sandbox: sandbox };
}

// Any identical global name (function or var) declared at column 0 in two files
// is a bug. The intentional 'var REAL_AI = REAL_AI || {};' is excluded.
function duplicateGlobals() {
  const seen = {};
  const dupes = [];
  gsFiles().forEach(function (f) {
    const src = fs.readFileSync(path.join(ROOT, f), 'utf8');
    const re = /^(?:function\s+([A-Za-z0-9_$]+)|var\s+([A-Za-z0-9_$]+))/gm;
    let m;
    while ((m = re.exec(src)) !== null) {
      const name = m[1] || m[2];
      if (name === 'REAL_AI') continue;
      if (seen[name]) dupes.push(name + ' defined in ' + f + ' and ' + seen[name]);
      else seen[name] = f;
    }
  });
  return dupes;
}

// Forbid the exact anti-pattern that caused the load-order bug: capturing
// REAL_AI.CONFIG into a local at IIFE-evaluation time.
function loadTimeConfigCaptures(files) {
  const hit = [];
  (files || gsFiles()).forEach(function (f) {
    const src = fs.readFileSync(path.join(ROOT, f), 'utf8');
    if (/var\s+CONFIG\s*=\s*REAL_AI\.CONFIG;/m.test(src)) {
      hit.push(f);
    }
  });
  return hit;
}

module.exports = { loadAll: loadAll, duplicateGlobals: duplicateGlobals, loadTimeConfigCaptures: loadTimeConfigCaptures, gsFiles: gsFiles };