// tests/errors.test.js
module.exports = function (REAL_AI, assert) {
  const E = REAL_AI.Errors;
  // Missing key
  let m = E.mapError(E.localError('NO_KEY'), 'GEMINI');
  assert.ok(m.userMessage.indexOf('Setup Wizard') !== -1);
  // 401
  m = E.mapError({ httpStatus: 401 }, 'GEMINI');
  assert.ok(m.userMessage.indexOf('rejected') !== -1);
  // 429 differs by provider
  const gem = E.mapError({ httpStatus: 429 }, 'GEMINI').userMessage;
  const oai = E.mapError({ httpStatus: 429 }, 'OPENAI').userMessage;
  assert.ok(gem.indexOf('Google AI Studio') !== -1);
  assert.ok(oai.indexOf('OpenAI billing') !== -1);
  // Key never leaks into messages
  const leak = E.mapError({ httpStatus: 500, message: 'sk-sk-1234567890abcdef secret ' + 'A'.repeat(30) }, 'GEMINI', { detail: 'sk-' + 'A'.repeat(30) });
  assert.ok(!/sk-[A-Za-z0-9]{20,}/.test(JSON.stringify(leak)));
};