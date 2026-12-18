// tests/load.js
// Loads the pure-logic .gs files into a Node vm context (no Apps Script services).
const fs = require('fs');
const path = require('path');
const vm = require('vm');

const ROOT = path.join(__dirname, '..');

function read(file) {
  return fs.readFileSync(path.join(ROOT, file), 'utf8');
}

function loadGs() {
  const code = [
    'Config.gs',
    'DriveUrl.gs',
    'Prompts.gs',
    'Validate.gs',
    'Errors.gs'
  ].map(read).join('\n');
  const sandbox = {
    console,
    Utilities: { sleep: function () {} },
    Session: { getScriptTimeZone: function () { return 'America/New_York'; } }
  };
  vm.createContext(sandbox);
  vm.runInContext(code, sandbox, { filename: 'all.gs' });
  return sandbox.REAL_AI;
}

module.exports = { loadGs };