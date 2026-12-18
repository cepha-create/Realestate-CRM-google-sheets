// SelfCheck.gs
// PURE LOGIC - no Apps Script services. Verifies that every config path and
// every required module/function exists, so load-order or refactoring bugs are
// caught early (menu > Real Estate AI > Run Self Check).

var REAL_AI = REAL_AI || {};

REAL_AI.SelfCheck = (function () {

  function isObj(v) { return v && typeof v === 'object'; }
  function isFn(v) { return typeof v === 'function'; }

  // Returns { ok, messages }.
  function selfCheck() {
    var ok = true;
    var messages = [];

    if (!isObj(REAL_AI)) { return { ok: false, messages: ['REAL_AI global namespace missing.'] }; }

    var c = REAL_AI.CONFIG;
    if (!isObj(c)) {
      return { ok: false, messages: ['REAL_AI.CONFIG is missing (Config.gs did not load).'] };
    }

    // 1. Every required CONFIG path must be defined.
    var configKeys = [
      'PRODUCT_NAME', 'MENU_NAME',
      'METADATA_HUB_KEY', 'METADATA_SETTINGS_KEY', 'HUB_FALLBACK_TITLE', 'SETTINGS_FALLBACK_TITLE',
      'MAX_RUN_MS', 'STOP_BUFFER_MS', 'LOCK_WAIT_MS', 'MAX_RETRIES', 'BASE_RETRY_MS',
      'MAX_CUSTOM_INSTRUCTIONS', 'DEFAULT_USER_NAME_PLACEHOLDER',
      'HUB_HEADERS', 'AI_WRITABLE_HEADERS', 'HUB_COLUMN_WIDTHS',
      'HUB_MAIN_COLUMN_COUNT', 'HUB_COLLAPSE_GROUP', 'HUB_WRAP_STRATEGY',
      'HUB_MAIN_ROW_HEIGHT', 'HUB_LINKIFY_PDF',
      'SETTINGS_LABEL_A_WIDTH', 'SETT_A_SPACER_WIDTH', 'SETT_B_LABEL_WIDTH', 'SETT_C_VALUE_WIDTH', 'SETT_D_HELP_WIDTH', 'SETT_DESIGN',
      'HUB_DATA_ROW_HEIGHT', 'STATUS_DROPDOWN_ROWS', 'MAX_FORMAT_ROWS',
      'STATUS_OK', 'STATUS_READY', 'STATUS_QUEUED', 'STATUS_PROCESSING',
      'STATUS_PROGRESS_READING', 'STATUS_PROGRESS_SUMMARY', 'STATUS_PROGRESS_EMAIL', 'STATUS_DONE_EMAIL_FAILED',
      'SEVERITY_BG', 'SEVERITY_TEXT', 'SEVERITY_COLORS',
      'HEADER_BG', 'HEADER_TEXT', 'BANDING_ODD', 'BANDING_EVEN', 'ACCENT', 'TAB_COLOR_HUB', 'TAB_COLOR_SETTINGS',
      'STATUS_BG_DONE', 'STATUS_BG_ERROR', 'STATUS_BG_PROGRESS', 'STATUS_BG_DEFAULT', 'STATUS_BG_READY'
    ];
    for (var i = 0; i < configKeys.length; i++) {
      if (c[configKeys[i]] === undefined) {
        ok = false;
        messages.push('CONFIG missing: ' + configKeys[i]);
      }
    }
    if (!Array.isArray(c.HUB_HEADERS) || !c.HUB_HEADERS.length) {
      ok = false;
      messages.push('CONFIG.HUB_HEADERS must be a non-empty array.');
    }

    // 2. Both providers must be fully configured.
    var providers = ['GEMINI', 'OPENAI'];
    for (var p = 0; p < providers.length; p++) {
      var key = providers[p];
      var prov = c.PROVIDERS && c.PROVIDERS[key];
      if (!isObj(prov)) {
        ok = false; messages.push('CONFIG.PROVIDERS.' + key + ' missing.');
        continue;
      }
      var need = ['primaryModel', 'fallbackModel', 'endpointGenerate', 'listModelsEndpoint', 'maxInlineBytes', 'maxUploadBytes', 'supportsFileUpload'];
      for (var n = 0; n < need.length; n++) {
        if (prov[need[n]] === undefined) {
          ok = false; messages.push('CONFIG.PROVIDERS.' + key + '.' + need[n] + ' missing.');
        }
      }
    }

    // 3. Every required module/function must exist.
    var modules = [
      ['DriveUrl', 'extractFileId'],
      ['Drive', 'getBlobByUrl'],
      ['Log', 'timed'], ['Log', 'reset'], ['Log', 'totalSeconds'],
      ['Prompts', 'buildInspectionPrompt'], ['Prompts', 'buildInspectionSchema'],
      ['Prompts', 'buildStage1Prompt'], ['Prompts', 'buildStage2Prompt'], ['Prompts', 'buildStage2Schema'],
      ['Prompts', 'buildNextStepsPrompt'], ['Prompts', 'buildEmailOnlyPrompt'], ['Prompts', 'buildRepairRequestPrompt'],
      ['Validate', 'parseJson'], ['Validate', 'validateInspection'], ['Validate', 'validateEmail'],
      ['Validate', 'normalizePageRef'],
      ['Validate', 'formatDefects'], ['Validate', 'formatMaintenance'], ['Validate', 'formatLimitations'], ['Validate', 'formatSteps'],
      ['Validate', 'buildSettingsMap'],
      ['Errors', 'mapError'], ['Errors', 'localError'],
      ['Providers', 'callInspection'], ['Providers', 'callInspectionFiles'], ['Providers', 'callText'], ['Providers', 'checkModels'], ['Providers', 'testConnection'],
      ['Files', 'readLinks'], ['Files', 'openFiles'], ['Files', 'parseLinksText'],
      ['Setup', 'keyProp'], ['Setup', 'hasKey'], ['Setup', 'buildMenu'], ['Setup', 'setupWizard'],
      ['Sheet', 'findSheet'], ['Sheet', 'getHub'], ['Sheet', 'getSettings'], ['Sheet', 'readPdfLink'],
      ['Sheet', 'findHeaderColumn'], ['Sheet', 'ensureHeaders'], ['Sheet', 'readRowByHeaders'],
      ['Sheet', 'writeValueByHeader'], ['Sheet', 'readSettings'], ['Sheet', 'buildSettingsSheet'],
      ['Sheet', 'buildHubSheet'], ['Sheet', 'applyWarningProtection'], ['Sheet', 'applyHubFormatting'], ['Sheet', 'applySettingsFormatting'],
      ['Sheet', 'restoreDefaultColumns'], ['Sheet', 'seedSampleRows'],
      ['Code', 'analyzeSelectedRow'], ['Code', 'analyzeAllReadyRows'], ['Code', 'draftEmailForSelectedRow'], ['Code', 'draftRepairRequestForSelectedRow'], ['Code', 'processRow']
    ];
    for (var m = 0; m < modules.length; m++) {
      var mod = REAL_AI[modules[m][0]];
      var fn = modules[m][1];
      if (!isObj(mod) || !isFn(mod[fn])) {
        ok = false;
        messages.push('Missing function: ' + modules[m][0] + '.' + fn);
      }
    }

    if (ok) messages.push('All checks passed.');
    return { ok: ok, messages: messages };
  }

  return {
    selfCheck: selfCheck
  };
})();