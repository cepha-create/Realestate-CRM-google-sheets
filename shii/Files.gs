// Files.gs
// Multi-file support for the AI Document Hub: a cell can hold one Drive link per
// line, and each link can be a PDF, a text file (txt/csv/json/html), a Google
// Doc, or an Office document (docx/doc - converted best-effort). Files.gs parses
// the links, opens/validates each file, and converts them into a normalized list
// that Providers can send to the AI. Fully additive: the single-file path in the
// rest of the code is unchanged (one link still takes the exact same route).

var REAL_AI = REAL_AI || {};

REAL_AI.Files = (function () {

  function cfg() { return REAL_AI.CONFIG; }

  function norm(v) { return String(v || '').trim().toLowerCase(); }

  var TEXT_MIMES = {
    'text/plain': 1, 'text/csv': 1, 'text/html': 1, 'text/rtf': 1,
    'application/json': 1, 'application/rtf': 1
  };
  var GOOGLE_DOC_MIME = 'application/vnd.google-apps.document';
  var OFFICE_MIMES = {
    'application/vnd.openxmlformats-officedocument.wordprocessingml.document': 'docx',
    'application/msword': 'doc'
  };

  // Pure helper: split a cell's text into links (one per line, trimmed, non-empty).
  function parseLinksText(text) {
    var out = [];
    String(text || '').split(/\r?\n/).forEach(function (line) {
      var l = String(line || '').trim();
      if (l) out.push(l);
    });
    return out;
  }

  // Read every link from the PDF Link cell: rich-text/hyperlink runs plus the
  // plain text (one link per line). Returns a de-duplicated array of URLs.
  function readLinks(sheet, row) {
    var col = REAL_AI.Sheet.findHeaderColumn(sheet, 'PDF Link (Google Drive)');
    if (!col) return [];
    var range = sheet.getRange(row, col);
    var links = [];
    try {
      var rich = range.getRichTextValue();
      if (rich) {
        var whole = rich.getLinkUrl && rich.getLinkUrl();
        if (whole) links.push(String(whole).trim());
        var runs = rich.getRuns && rich.getRuns();
        if (runs) {
          for (var i = 0; i < runs.length; i++) {
            var u = runs[i].getLinkUrl && runs[i].getLinkUrl();
            if (u) links.push(String(u).trim());
          }
        }
      }
    } catch (e) { /* plain text cells */ }
    parseLinksText(range.getValue()).forEach(function (l) { links.push(l); });
    var seen = {};
    return links.filter(function (l) {
      var k = norm(l);
      if (!k || seen[k]) return false;
      seen[k] = true;
      return true;
    });
  }

  // Open one link and normalize it to { name, kind, mime, blob, text, sizeBytes }.
  // kind is 'pdf' or 'text'. Returns { ok:true, file } or { ok:false, error }.
  function openFile(rawUrl, providerCfg) {
    var id = REAL_AI.DriveUrl.extractFileId(rawUrl);
    if (!id) return { ok: false, error: REAL_AI.Errors.localError('BAD_URL') };
    var file;
    try { file = DriveApp.getFileById(id); } catch (e) { return { ok: false, error: REAL_AI.Errors.localError('FILE_ACCESS', e && e.message) }; }

    var mime = file.getMimeType();
    var size = 0;
    try { size = file.getSize() || 0; } catch (e) { size = 0; }
    var capBytes = providerCfg ? providerCfg.maxUploadBytes : (30 * 1024 * 1024);
    if (size > capBytes) {
      return { ok: false, error: REAL_AI.Errors.localError('FILE_TOO_LARGE'), limitMb: Math.floor(capBytes / (1024 * 1024)) };
    }

    var name = String(file.getName() || 'file');

    // PDF - unchanged path.
    if (mime === 'application/pdf') {
      var blob = file.getBlob();
      return { ok: true, file: { name: name, kind: 'pdf', mime: mime, blob: blob, text: '', sizeBytes: size } };
    }

    // Plain-text types: read the text directly.
    if (TEXT_MIMES[mime]) {
      var t = file.getBlob().getDataAsString();
      if (t.length > capBytes) return { ok: false, error: REAL_AI.Errors.localError('FILE_TOO_LARGE'), limitMb: Math.floor(capBytes / (1024 * 1024)) };
      return { ok: true, file: { name: name, kind: 'text', mime: mime, blob: null, text: t, sizeBytes: t.length } };
    }

    // Google Docs: export to text.
    if (mime === GOOGLE_DOC_MIME) {
      try {
        var gt = file.getAs('text/plain').getDataAsString();
        return { ok: true, file: { name: name, kind: 'text', mime: 'text/plain', blob: null, text: gt, sizeBytes: gt.length } };
      } catch (e) {
        return { ok: false, error: REAL_AI.Errors.localError('CONVERT_NEEDED') };
      }
    }

    // Office docs: best-effort PDF (then text) conversion.
    if (OFFICE_MIMES[mime]) {
      try {
        var pb = file.getAs('application/pdf');
        return { ok: true, file: { name: name, kind: 'pdf', mime: 'application/pdf', blob: pb, text: '', sizeBytes: pb.getBytes().length } };
      } catch (e) {
        try {
          var ot = file.getAs('text/plain').getDataAsString();
          return { ok: true, file: { name: name, kind: 'text', mime: 'text/plain', blob: null, text: ot, sizeBytes: ot.length } };
        } catch (e2) {
          return { ok: false, error: REAL_AI.Errors.localError('CONVERT_NEEDED') };
        }
      }
    }

    return { ok: false, error: REAL_AI.Errors.localError('UNSUPPORTED', mime) };
  }
  // Open every link, converting as needed. Stops at the first failure with a
  // clear message (consistent with the rest of the engine: write nothing on
  // failure). Enforces an aggregate size cap for one combined analysis.
  function openFiles(links, providerCfg) {
    var files = [];
    var totalBytes = 0;
    var capBytes = providerCfg ? providerCfg.maxUploadBytes : (30 * 1024 * 1024);
    for (var i = 0; i < links.length; i++) {
      var res = openFile(links[i], providerCfg);
      if (!res.ok) {
        var m = REAL_AI.Errors.mapError(res.error, 'GEMINI', { limitMb: res.limitMb });
        return {
          ok: false,
          message: 'Could not use link ' + (i + 1) + ' (' + String(links[i]).slice(0, 60) + '…): ' + m.userMessage,
          detail: m.detail,
          linkIndex: i
        };
      }
      totalBytes += res.file.sizeBytes;
      if (totalBytes > capBytes) {
        return {
          ok: false,
          message: 'The files you linked total more than the ' + Math.floor(capBytes / (1024 * 1024)) + ' MB allowed for one analysis. Analyze them separately.',
          detail: 'FILES_TOO_LARGE_TOTAL',
          linkIndex: i
        };
      }
      files.push(res.file);
    }
    return { ok: true, files: files };
  }

  return {
    parseLinksText: parseLinksText,
    readLinks: readLinks,
    openFile: openFile,
    openFiles: openFiles
  };
})();

