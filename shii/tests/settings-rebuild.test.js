// tests/settings-rebuild.test.js
// Verifies Repair Setup can rebuild the Settings tab ON TOP OF the OLD layout:
// existing user values are captured first, the whole sheet (incl. column A) is
// cleared, the new 3-column layout is drawn from scratch, and values are restored.
module.exports = function (_RA, assert) {
  const { loadAll } = require('./loadAll.js');
  const { REAL_AI } = loadAll();

  // ---- Memory-backed fake sheet that mimics a Google Sheet enough for
  // buildSettingsSheet to run and to let us assert the resulting cells. ----
  function FakeSheet(rows, cols) {
    this.matrix = [];
    for (let r = 0; r < rows; r++) { this.matrix.push([]); for (let c = 0; c < cols; c++) this.matrix[r].push(''); }
    this.validations = {}; // "r,c" -> rule
  }
  FakeSheet.prototype.getSheetId = function () { return 1; };
  FakeSheet.prototype.getDeveloperMetadata = function () { return []; };
  FakeSheet.prototype.addDeveloperMetadata = function () {};
  FakeSheet.prototype.setName = function (n) { this.name = n; };
  FakeSheet.prototype.setTabColor = function () {};
  FakeSheet.prototype.setHiddenGridlines = function () {};
  FakeSheet.prototype.setColumnWidth = function () {};
  FakeSheet.prototype.setRowHeight = function () {};
  FakeSheet.prototype.autoResizeRows = function () {};
  FakeSheet.prototype.setActiveSelection = function () {};
  FakeSheet.prototype.setColumnGroupControlPosition = function () {};
  FakeSheet.prototype.getMaxRows = function () { return this.matrix.length; };
  FakeSheet.prototype.getMaxColumns = function () { return this.matrix[0].length; };
  FakeSheet.prototype.getLastRow = function () {
    for (let r = this.matrix.length - 1; r >= 0; r--) {
      if (this.matrix[r].some((v) => String(v || '').trim() !== '')) return r + 1;
    }
    return 0;
  };
  FakeSheet.prototype.getLastColumn = function () {
    let max = 0;
    for (let r = 0; r < this.matrix.length; r++) {
      for (let c = 0; c < this.matrix[r].length; c++) {
        if (String(this.matrix[r][c] || '').trim() !== '' && c + 1 > max) max = c + 1;
      }
    }
    return max;
  };
  FakeSheet.prototype._parseA1 = function (a1) {
    const m = /^([A-Z]+)(\d+)$/i.exec(String(a1).trim());
    if (!m) throw new Error('bad a1: ' + a1);
    let col = 0;
    for (let i = 0; i < m[1].length; i++) col = col * 26 + (m[1].charCodeAt(i) - 64);
    return { row: Number(m[2]), col: col };
  };
  FakeSheet.prototype.getRange = function (a, b, numRows, numCols) {
    let r1, c1, r2, c2;
    if (typeof a === 'number') {
      r1 = a; c1 = b;
      r2 = a + (numRows || 1) - 1;
      c2 = b + (numCols || 1) - 1;
    } else {
      const p = this._parseA1(a);
      r1 = p.row; c1 = p.col; r2 = p.row; c2 = p.col;
    }
    return new FakeRange(this, r1, c1, r2, c2);
  };

  function FakeRange(sheet, r1, c1, r2, c2) {
    this.sheet = sheet; this.r1 = r1; this.c1 = c1; this.r2 = r2; this.c2 = c2;
  }
  FakeRange.prototype._set = function (r, c, v) {
    if (r - 1 >= 0 && r - 1 < this.sheet.matrix.length && c - 1 >= 0 && c - 1 < this.sheet.matrix[0].length) this.sheet.matrix[r - 1][c - 1] = v;
  };
  FakeRange.prototype._get = function (r, c) {
    if (r - 1 < 0 || c - 1 < 0 || r - 1 >= this.sheet.matrix.length || c - 1 >= this.sheet.matrix[0].length) return '';
    return this.sheet.matrix[r - 1][c - 1];
  };
  FakeRange.prototype.setValue = function (v) {
    for (let r = this.r1; r <= this.r2; r++) for (let c = this.c1; c <= this.c2; c++) this._set(r, c, v);
    return this;
  };
  FakeRange.prototype.setValues = function (v) {
    for (let r = this.r1; r <= this.r2; r++) {
      for (let c = this.c1; c <= this.c2; c++) {
        const val = (v[r - this.r1] || [])[c - this.c1];
        this._set(r, c, (val === undefined || val === null) ? '' : val);
      }
    }
    return this;
  };
  FakeRange.prototype.getValue = function () { return this._get(this.r1, this.c1); };
  FakeRange.prototype.getValues = function () {
    const out = [];
    for (let r = this.r1; r <= this.r2; r++) {
      const row = [];
      for (let c = this.c1; c <= this.c2; c++) row.push(this._get(r, c));
      out.push(row);
    }
    return out;
  };
  FakeRange.prototype.merge = function () { return this; };
  FakeRange.prototype.breakApart = function () { return this; };
  FakeRange.prototype.clear = function () { for (let r = this.r1; r <= this.r2; r++) for (let c = this.c1; c <= this.c2; c++) this._set(r, c, ''); return this; };
  FakeRange.prototype.setDataValidation = function (rule) { if (this.r1 === this.r2 && this.c1 === this.c2) this.sheet.validations[this.r1 + ',' + this.c1] = rule; return this; };
  FakeRange.prototype.setBackground = function () { return this; };
  FakeRange.prototype.setFontColor = function () { return this; };
  FakeRange.prototype.setFontWeight = function () { return this; };
  FakeRange.prototype.setFontStyle = function () { return this; };
  FakeRange.prototype.setFontSize = function () { return this; };
  FakeRange.prototype.setWrap = function () { return this; };
  FakeRange.prototype.setWrapStrategy = function () { return this; };
  FakeRange.prototype.setVerticalAlignment = function () { return this; };
  FakeRange.prototype.setHorizontalAlignment = function () { return this; };
  FakeRange.prototype.setBorder = function () { return this; };
  FakeRange.prototype.setNumberFormat = function () { return this; };
  FakeRange.prototype.setConditionalFormatRules = function () { return this; };
  FakeRange.prototype.setNote = function () { return this; };
  FakeRange.prototype.protect = function () { return { setWarningOnly: function () {}, setDescription: function () {} }; };
function cell(sheet, row, col) { return sheet.matrix[row - 1][col - 1]; }
  const OLD_PRIVACY = 'This is OLD privacy text that must be removed after rebuild.';
  function findRowByLabel(sheet, label) {
    const t = String(label).trim().toLowerCase();
    for (let r = 1; r <= sheet.matrix.length; r++) {
      if (String(sheet.matrix[r - 1][1] || '').trim().toLowerCase() === t) return r;
    }
    return 0;
  }

  // ---- Build an OLD-layout Settings sheet (Field/Value in A/B) with stale
  // privacy text, then rebuild it (new layout built on a temp sheet, then swap).
  const oldSheet = new FakeSheet(40, 8);
  oldSheet.matrix[0][0] = 'Field'; oldSheet.matrix[0][1] = 'Value';
  oldSheet.matrix[1][0] = 'User Name'; oldSheet.matrix[1][1] = 'Alex Morgan';
  oldSheet.matrix[2][0] = 'Brokerage or Business Name'; oldSheet.matrix[2][1] = 'Acme Realty';
  oldSheet.matrix[3][0] = 'Region / Location'; oldSheet.matrix[3][1] = 'Ottawa, ON';
  oldSheet.matrix[4][0] = 'Currency'; oldSheet.matrix[4][1] = 'CAD';
  oldSheet.matrix[5][0] = 'API Key status'; oldSheet.matrix[5][1] = 'Saved';
  oldSheet.matrix[9][0] = OLD_PRIVACY;
  oldSheet.name = 'Settings';

  let failNextInsert = false;
  let inserted = [];
  const fakeSS = {
    getDeveloperMetadata: function () { return []; },
    getSheetByName: function (name) { return name === 'Settings' ? oldSheet : null; },
    insertSheet: function (name) {
      if (failNextInsert) failNextInsert = false; // return a broken sheet -> draw throws
      const s = new FakeSheet(40, 8); s.name = name; inserted.push(s); return s;
    },
    deleteSheet: function (s) { const i = inserted.indexOf(s); if (i !== -1) inserted.splice(i, 1); }
  };

  // Property backup says the key is NOT saved (authoritative for 'API Key status').
  REAL_AI.Setup.keyProp = function () { return null; };

  const newSheet = REAL_AI.Sheet.buildSettingsSheet(fakeSS);
  assert.notStrictEqual(newSheet, oldSheet, 'a fresh (temp) Settings sheet is returned');
  assert.strictEqual(newSheet.name, 'Settings', 'temp sheet adopted the Settings name');

  // 1) Column A must be an empty spacer on the new sheet.
  for (let r = 1; r <= 30; r++) assert.strictEqual(cell(newSheet, r, 1), '', 'column A (spacer) empty at row ' + r);

  // 2) Old privacy text removed (never copied to the fresh sheet).
  for (let r = 1; r <= newSheet.matrix.length; r++)
    for (let c = 1; c <= 8; c++)
      assert.notStrictEqual(String(cell(newSheet, r, c) || ''), OLD_PRIVACY, 'old privacy text removed');

  // 3) New labels present in column B.
  ['User Name', 'Brokerage or Business Name', 'Region / Location', 'Currency', 'API Key status',
    'Follow-up overdue threshold (days)', 'AI Provider', 'Default Commission Rate (%)', 'Custom Fields'].forEach(function (label) {
    assert.ok(findRowByLabel(newSheet, label) > 0, 'label present: ' + label);
  });

  // 4) User values restored from the captured old layout.
  const rUser = findRowByLabel(newSheet, 'User Name');
  assert.strictEqual(cell(newSheet, rUser, 3), 'Alex Morgan', 'User Name restored');
  const rB = findRowByLabel(newSheet, 'Brokerage or Business Name');
  assert.strictEqual(cell(newSheet, rB, 3), 'Acme Realty', 'Business name restored');
  const rCur = findRowByLabel(newSheet, 'Currency');
  assert.strictEqual(cell(newSheet, rCur, 3), 'CAD', 'Currency restored');
  const rReg = findRowByLabel(newSheet, 'Region / Location');
  assert.strictEqual(cell(newSheet, rReg, 3), 'Ottawa, ON', 'Region restored');

  // 5) API Key status reflects the property backup (authoritative), not the stale cell.
  const rKey = findRowByLabel(newSheet, 'API Key status');
  assert.strictEqual(cell(newSheet, rKey, 3), 'Not saved', 'API key status uses property backup');

  // 6) Defaults still applied where nothing was captured.
  const rDef = findRowByLabel(newSheet, 'Default Commission Rate (%)');
  assert.strictEqual(cell(newSheet, rDef, 3), '2.5', 'default commission applied');

  // 7) Dropdown validation on the Currency value cell.
  assert.ok(newSheet.validations[rCur + ',3'], 'Currency cell has a data validation');

  // 8) Rebuilding AGAIN (idempotent) keeps the values, doesn't duplicate rows.
  const newSheet2 = REAL_AI.Sheet.buildSettingsSheet(fakeSS);
  const rUser2 = findRowByLabel(newSheet2, 'User Name');
  assert.strictEqual(cell(newSheet2, rUser2, 3), 'Alex Morgan', 'value survives second rebuild');
  let count = 0;
  for (let r = 1; r <= newSheet2.matrix.length; r++) { if (String(newSheet2.matrix[r - 1][1] || '').trim().toLowerCase() === 'user name') count++; }
  assert.strictEqual(count, 1, 'no duplicate User Name rows');

  // 9) FAILURE SAFETY: if building the temp sheet throws, the old sheet is left
  //    untouched and a clear, user-facing error is raised.
  const realInsert = fakeSS.insertSheet;
  fakeSS.insertSheet = function (name) {
    const broken = new FakeSheet(40, 8);
    broken.getRange = function () { throw new Error('boom mid-draw'); };
    return broken;
  };
  let threw = false;
  try { REAL_AI.Sheet.buildSettingsSheet(fakeSS); } catch (e) {
    const msg = String(e && (e.userMessage || e.message));
    threw = msg.indexOf('left unchanged') !== -1;
  }
  fakeSS.insertSheet = realInsert;
  assert.strictEqual(threw, true, 'build throws a clear user-facing message on failure');
  assert.strictEqual(oldSheet.matrix[1][0], 'User Name', 'old sheet label untouched on failure');
  assert.strictEqual(oldSheet.matrix[1][1], 'Alex Morgan', 'old sheet value untouched on failure');
  assert.strictEqual(oldSheet.matrix[4][1], 'CAD', 'old sheet currency untouched on failure');
};