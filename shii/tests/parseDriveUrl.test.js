// tests/parseDriveUrl.test.js
module.exports = function (REAL_AI, assert) {
  const e = REAL_AI.DriveUrl.extractFileId;
  assert.strictEqual(e('https://drive.google.com/file/d/ABC123xyz_-/view?usp=sharing'), 'ABC123xyz_-');
  assert.strictEqual(e('https://drive.google.com/open?id=FILE456'), 'FILE456');
  assert.strictEqual(e('https://drive.google.com/uc?id=FILE789&export=download'), 'FILE789');
  assert.strictEqual(e('https://docs.google.com/document/d/DOCID1/edit'), 'DOCID1');
  assert.strictEqual(e('https://drive.google.com/u/0/d/USERID123'), 'USERID123');
  assert.strictEqual(e('ABCdefghi123456789'), 'ABCdefghi123456789');
  assert.strictEqual(e('not a link'), null);
  assert.strictEqual(e(''), null);
  assert.strictEqual(e(null), null);
  assert.strictEqual(e('https://drive.google.com/open?id=FILE456&resourcekey=0-abc'), 'FILE456');
};