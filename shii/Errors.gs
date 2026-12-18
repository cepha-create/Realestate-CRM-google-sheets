// Errors.gs
// PURE LOGIC - no Apps Script services. Map raw errors and HTTP status codes to
// plain-English messages. API keys are never logged or included in these strings.

var REAL_AI = REAL_AI || {};

REAL_AI.Errors = (function () {

  function isGemini(provider) {
    return String(provider).toUpperCase() === 'GEMINI';
  }

  // Remove anything that looks like an API key (long base64-ish token).
  function redactKeys(text) {
    if (typeof text !== 'string') return text;
    return text.replace(/[A-Za-z0-9_-]{20,}/g, '[redacted]');
  }

  function rateLimitMessage(provider) {
    return isGemini(provider)
      ? 'You hit a rate limit. Wait a minute and try again, or enable billing in Google AI Studio.'
      : 'You hit a rate limit. Wait a minute and try again, or add credits on your OpenAI billing page.';
  }

  function invalidKeyMessage(provider) {
    return 'The ' + (isGemini(provider) ? 'Gemini' : 'OpenAI') + ' key was rejected. Re-check it in Real Estate AI > Setup Wizard.';
  }

  // Maps an exception to { userMessage, detail, retryable }.
  // error may be an Error object, a string, or a custom object { code, message, httpStatus, provider }.
  function mapError(error, provider, context) {
    provider = provider || 'GEMINI';
    context = context || {};

    var code = null;
    var message = '';
    var httpStatus = null;

    if (error && typeof error === 'object') {
      code = error.code || error.statusCode || error.httpStatus || null;
      httpStatus = error.httpStatus || error.statusCode || null;
      message = error.message || (typeof error === 'string' ? error : '') || '';
    } else if (typeof error === 'string') {
      message = error;
    }

    var detail = redactKeys(String(message || ''));

    // Local validation-style errors raised by our own code.
    var ownCode = error && (error.localCode || (error instanceof Error ? error.name : null));

    var msg;
    var retryable = false;

    if (error && error.localCode) {
      switch (error.localCode) {
        case 'NO_KEY':
          msg = 'No API key saved. Run Real Estate AI > Setup Wizard and add your key.';
          detail = 'No key is stored.';
          break;
        case 'FILE_ACCESS':
          msg = "Can't open this file. Make sure it's in your Google Drive and you're signed in with the same Google account as this sheet.";
          break;
        case 'NOT_PDF':
          msg = "This link isn't a PDF. Only .pdf files can be analyzed.";
          break;
        case 'FILE_TOO_LARGE':
          msg = 'This PDF is too large for the selected provider (limit: ' + (context.limitMb || 30) + ' MB). Try splitting it.';
          break;
        case 'BAD_URL':
          msg = "That doesn't look like a valid Google Drive link. Paste the full share link.";
          break;
        case 'UNSUPPORTED':
          msg = 'This file type is not supported for analysis. Export the file as a PDF and paste that link.';
          detail = redactKeys(context.detail || 'Unsupported MIME type.');
          break;
        case 'CONVERT_NEEDED':
          msg = 'Could not convert this file for analysis automatically. Export it as a PDF and paste that link.';
          break;
        case 'FILES_TOO_LARGE_TOTAL':
          msg = 'The linked files total more than the ' + (context.limitMb || 30) + ' MB allowed for one analysis. Analyze them separately.';
          break;
        case 'TIMEOUT':
          msg = 'The AI provider took too long to respond. Please try again.';
          retryable = true;
          break;
        case 'BAD_RESPONSE':
          msg = 'The AI returned a response the script could not use. Please re-run this row.';
          detail = redactKeys(context.detail || 'Malformed or missing AI output.');
          break;
        case 'SETUP_MISSING':
          msg = 'A required tab or setup element is missing. Run \"Repair Setup\" from the menu to recreate it.';
          break;
        case 'ADMIN_RESTRICTED':
          msg = 'Your Google Workspace administrator has restricted this script. Ask them to allow the required permissions.';
          break;
        default:
          msg = 'Something went wrong. See Error Details for more information.';
      }
    } else if (httpStatus) {
      var h = Number(httpStatus);
      if (message) detail = 'HTTP ' + h + ': ' + redactKeys(message);
      if (h === 401 || h === 403) {
        msg = invalidKeyMessage(provider);
      } else if (h === 429) {
        msg = rateLimitMessage(provider);
        retryable = true;
      } else if (h >= 500) {
        msg = 'The AI provider had a temporary problem. Please try again.';
        retryable = true;
      } else if (h === 404) {
        msg = 'The model is no longer available. The script will try its backup model; if it still fails, the provider may have deprecated the model.';
      } else {
        msg = 'The AI provider returned an error. See Error Details for more information.';
      }
    } else if (code === 'RATE_LIMIT_EXCEEDED' || /rate\s*limit/i.test(message)) {
      msg = rateLimitMessage(provider);
      retryable = true;
    } else if (/model.*(not found|deprecated|does not exist)/i.test(message) || /models.*not found/i.test(message)) {
      msg = 'The model is no longer available. The script will try its backup model; if it still fails, update the model in Config.gs.';
    } else if (/quota|billing|account balance/i.test(message) && isGemini(provider)) {
      msg = 'You hit your Gemini usage limit. Enable billing in Google AI Studio or wait for the free tier to reset.';
    } else if (/quota|billing|insufficient_quota|billing_not_active/i.test(message) && !isGemini(provider)) {
      msg = 'Your OpenAI account has no credits or quota. Add credits on your OpenAI billing page.';
    } else if (/UrlFetch|network|DNS|timeout|ETIMEDOUT/i.test(message)) {
      msg = 'Could not reach the AI provider. Check your internet connection and try again.';
      retryable = true;
    } else {
      msg = 'Something went wrong. See Error Details for more information.';
      detail = detail || redactKeys(context.detail || 'Unexpected error.');
    }

    return {
      userMessage: msg,
      detail: detail,
      retryable: retryable
    };
  }

  // Convenience: build a local error object our own code can throw.
  function localError(localCode, detail) {
    return { localCode: localCode, detail: detail };
  }

  return {
    mapError: mapError,
    localError: localError,
    redactKeys: redactKeys
  };
})();