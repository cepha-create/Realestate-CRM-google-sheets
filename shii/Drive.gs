// Drive.gs
// Apps Script service access to Google Drive. Uses the pure DriveUrl parser and
// returns either a validated blob or a friendly error object.

var REAL_AI = REAL_AI || {};

REAL_AI.Drive = (function () {

  // Return a validated PDF blob from a Drive share link.
  // Returns { ok:true, blob, file, sizeBytes } or { ok:false, error }.
  function getBlobByUrl(rawUrl, providerConfig) {
    var id = REAL_AI.DriveUrl.extractFileId(rawUrl);
    if (!id) {
      return { ok: false, error: REAL_AI.Errors.localError('BAD_URL') };
    }

    var file;
    try {
      file = DriveApp.getFileById(id);
    } catch (e) {
      return { ok: false, error: REAL_AI.Errors.localError('FILE_ACCESS', e && e.message) };
    }

    var mime = file.getMimeType();
    if (mime !== 'application/pdf') {
      return { ok: false, error: REAL_AI.Errors.localError('NOT_PDF', mime) };
    }

    var sizeBytes = file.getSize();
    var capBytes = providerConfig ? providerConfig.maxUploadBytes : (30 * 1024 * 1024);
    if (sizeBytes > capBytes) {
      return {
        ok: false,
        error: REAL_AI.Errors.localError('FILE_TOO_LARGE'),
        limitMb: Math.floor(capBytes / (1024 * 1024))
      };
    }

    var blob = file.getBlob();
    return { ok: true, blob: blob, file: file, sizeBytes: sizeBytes };
  }

  // Test-only helper: resolve a URL to an ID without touching the network.
  function resolveId(rawUrl) {
    return REAL_AI.DriveUrl.extractFileId(rawUrl);
  }

  return {
    getBlobByUrl: getBlobByUrl,
    resolveId: resolveId
  };
})();