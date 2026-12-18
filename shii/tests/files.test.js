// tests/files.test.js
// Guards the multi-file feature: link parsing (one per line, de-duped), file
// opening/conversion by MIME, first-failure messaging, and the aggregate size cap.
module.exports = function (_RA, assert) {
  const { loadAll } = require('./loadAll.js');
  const { REAL_AI, sandbox } = loadAll();
  const F = REAL_AI.Files;

  // ---- parseLinksText: one link per line, trimmed, empties dropped ----
  assert.strictEqual(F.parseLinksText('https://a\n https://b \n\n https://c').length, 3, 'three lines parsed');
  assert.strictEqual(F.parseLinksText('   ').length, 0, 'blank cell -> no links');

  // ---- readLinks: rich-text run URLs + plain lines, de-duplicated ----
  REAL_AI.Sheet.findHeaderColumn = function () { return 1; };
  const range = {
    getRichTextValue: function () {
      return {
        getLinkUrl: function () { return null; },
        getRuns: function () { return [{ getLinkUrl: function () { return 'https://drive.google.com/file/d/A/view'; } }]; }
      };
    },
    getValue: function () { return 'https://drive.google.com/file/d/A/view\nhttps://drive.google.com/file/d/B/view'; }
  };
  const links = F.readLinks({ getRange: function () { return range; } }, 2);
  assert.strictEqual(links.length, 2, 'duplicate A removed, A+B kept');

  // ---- openFile classification (fake DriveApp in the sandbox) ----
  function fakeFile(mime, opts) {
    opts = opts || {};
    return {
      getMimeType: function () { return mime; },
      getSize: function () { return opts.size || 1000; },
      getName: function () { return opts.name || 'file'; },
      getBlob: function () { return { getDataAsString: function () { return opts.text || ''; }, getBytes: function () { return [1]; } }; },
      getAs: function (ct) {
        if (opts.convert && opts.convert[ct]) return { getDataAsString: function () { return opts.text || ''; }, getBytes: function () { return [1]; } };
        throw new Error('no convert to ' + ct);
      }
    };
  }
  let fileById;
  sandbox.DriveApp = { getFileById: function () { return fileById; } };
  const P = { maxUploadBytes: 30 * 1024 * 1024 };
  const URL = 'https://drive.google.com/file/d/X/view';

  fileById = fakeFile('application/pdf', { name: 'r.pdf' });
  const pdf = F.openFile(URL, P);
  assert.strictEqual(pdf.ok, true, 'pdf opens');
  assert.strictEqual(pdf.file.kind, 'pdf', 'pdf classified as pdf');

  fileById = fakeFile('text/plain', { text: 'hello world' });
  const txt = F.openFile(URL, P);
  assert.strictEqual(txt.file.kind, 'text', 'txt classified as text');
  assert.strictEqual(txt.file.text, 'hello world', 'txt text read');

  fileById = fakeFile('application/vnd.google-apps.document', { convert: { 'text/plain': true }, text: 'doc text' });
  const gdoc = F.openFile(URL, P);
  assert.strictEqual(gdoc.file.kind, 'text', 'google doc exported to text');

  fileById = fakeFile('application/vnd.openxmlformats-officedocument.wordprocessingml.document', { convert: { 'application/pdf': true } });
  const docx = F.openFile(URL, P);
  assert.strictEqual(docx.file.kind, 'pdf', 'docx converted to pdf');

  fileById = fakeFile('application/x-unknown');
  const bad = F.openFile(URL, P);
  assert.strictEqual(bad.ok, false, 'unsupported type rejected');

  // ---- openFiles: stops at first failure with a clear message ----
  let seq = 0;
  sandbox.DriveApp = { getFileById: function () { return (seq++ === 0) ? fakeFile('text/plain', { text: 'a' }) : fakeFile('application/x-bad'); } };
  const many = F.openFiles(['https://drive.google.com/file/d/A/view', 'https://drive.google.com/file/d/B/view'], P);
  assert.strictEqual(many.ok, false, 'multi open stops on failure');
  assert.ok(many.message.indexOf('link 2') !== -1, 'message names the bad link');

  // ---- aggregate size cap ----
  sandbox.DriveApp = { getFileById: function () { return fakeFile('application/pdf', { size: 20 * 1024 * 1024 }); } };
  const over = F.openFiles(['https://drive.google.com/file/d/A/view', 'https://drive.google.com/file/d/B/view'], P);
  assert.strictEqual(over.ok, false, 'aggregate cap enforced');
  assert.strictEqual(over.detail, 'FILES_TOO_LARGE_TOTAL', 'cap error code');
};