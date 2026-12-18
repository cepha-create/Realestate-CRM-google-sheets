// DriveUrl.gs
// PURE LOGIC - no Apps Script services. Parse a Google Drive share/link into a
// file ID. Tested locally with Node.

var REAL_AI = REAL_AI || {};

REAL_AI.DriveUrl = (function () {

  function isNonEmptyString(v) {
    return typeof v === 'string' && v.trim().length > 0;
  }

  // Extract a file ID from any common Drive URL format, or return null.
  function extractFileId(input) {
    if (!isNonEmptyString(input)) return null;
    var url = input.trim();

    // Bare ID (e.g. a single alphanumeric + dash token).
    if (/^[0-9A-Za-z_-]{15,}$/.test(url)) {
      return cleanId(url);
    }

    // /file/d/ID/view , /document/d/ID , /file/d/ID/edit, with or without trailing params.
    var match = url.match(/\/(?:file|document|presentation|spreadsheets)\/d\/([0-9A-Za-z_-]+)/);
    if (match) return cleanId(match[1]);

    // open?id=ID  or  open?folder&id=ID  or  uc?id=ID
    match = url.match(/[?&]id=([0-9A-Za-z_-]+)/);
    if (match) return cleanId(match[1]);

    // u/0/d/ID (newer Drive sharing links)
    match = url.match(/\/u\/[0-9]+\/d\/([0-9A-Za-z_-]+)/);
    if (match) return cleanId(match[1]);

    // Drive link that points at a shared file via ?id=
    match = url.match(/[?&]fileId=([0-9A-Za-z_-]+)/);
    if (match) return cleanId(match[1]);

    return null;
  }

  function cleanId(id) {
    return id.trim().replace(/[&=]+$/g, '');
  }

  // Best-effort: is this a Google Drive link at all?
  function looksLikeDriveLink(input) {
    if (!isNonEmptyString(input)) return false;
    return /drive\.google\.com/i.test(input);
  }

  return {
    extractFileId: extractFileId,
    looksLikeDriveLink: looksLikeDriveLink
  };
})();