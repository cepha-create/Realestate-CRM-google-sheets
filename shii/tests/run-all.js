// tests/run-all.js
const { loadGs } = require('./load.js');
const assert = require('assert');

const REAL_AI = loadGs();
let pass = 0;
let fail = 0;

function run(name, fn) {
  try {
    fn(REAL_AI, assert);
    pass++;
    console.log('PASS ' + name);
  } catch (e) {
    fail++;
    console.error('FAIL ' + name + ': ' + e.message);
  }
}

run('DriveUrl', require('./parseDriveUrl.test.js'));
run('Prompts', require('./prompts.test.js'));
run('Validate', require('./validate.test.js'));
run('Errors', require('./errors.test.js'));
run('SettingsRebuild', require('./settings-rebuild.test.js'));
run('Report', require('./report.test.js'));
run('Crm', require('./crm.test.js'));
run('CustomFields', require('./customfields.test.js'));
run('Files', require('./files.test.js'));
run('NamedRanges', require('./namedranges.test.js'));
run('Integration', require('./integration.test.js'));
run('CodeBehavior', require('./code-behavior.test.js'));

console.log('');
console.log('Passed: ' + pass + ', Failed: ' + fail);
process.exit(fail ? 1 : 0);