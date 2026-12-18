// Setup.gs
// Menu, setup wizard, API-key storage (UserProperties, never in cells), test
// connection, welcome dialog, repair setup, and helper entry points.

var REAL_AI = REAL_AI || {};

REAL_AI.Setup = (function () {

  function cfg() { return REAL_AI.CONFIG; }

  function ui() {
    return SpreadsheetApp.getUi();
  }

  // --- API key storage (never logged, never in cells) ---
  function keyProp() {
    return PropertiesService.getUserProperties().getProperty('AI_API_KEY');
  }

  function storeKey(k) {
    PropertiesService.getUserProperties().setProperty('AI_API_KEY', k);
  }

  function clearKey() {
    PropertiesService.getUserProperties().deleteProperty('AI_API_KEY');
  }

  function hasKey() {
    return !!keyProp();
  }

  // --- Menu ---
  function buildMenu() {
    var menu = SpreadsheetApp.getUi().createMenu(cfg().MENU_NAME);
    menu.addItem('Setup Wizard', 'realAiSetupWizard');
    menu.addItem('Test Connection', 'realAiTestConnection');
    menu.addItem('Analyze Selected Row', 'realAiAnalyzeSelectedRow');
    menu.addItem('Analyze All Ready Rows', 'realAiAnalyzeAllReadyRows');
    menu.addItem('View report for this row', 'realAiViewReport');
    menu.addItem('Draft client email for this row', 'realAiDraftEmail');
    menu.addItem('Draft repair request for this row', 'realAiDraftRepairRequest');
    menu.addItem('Fill custom fields for this row', 'realAiFillCustomFields');

    menu.addItem('Create CRM tabs', 'realAiCreateCrmTabs');
    menu.addItem('Extract contract deadlines', 'realAiExtractContract');
    menu.addItem('Draft follow-up message', 'realAiFollowUpMessage');
    menu.addItem("Today's brief", 'realAiTodayBrief');

    menu.addItem('Test File Access', 'realAiTestFileAccess');
    menu.addItem('Restore Default Columns', 'realAiRestoreDefaultColumns');
    menu.addItem('Repair Setup', 'realAiRepairSetup');
    menu.addItem('Refresh Formatting', 'realAiRefreshFormatting');
    menu.addItem('Run Self Check', 'realAiSelfCheck');
    menu.addItem('Clear Saved Key', 'realAiClearSavedKey');
    menu.addSeparator();
    menu.addItem('About / Help', 'realAiAbout');
    menu.addToUi();
  }

  function showWelcomeIfFirstRun() {
    var shown = PropertiesService.getUserProperties().getProperty('AI_WELCOME_SEEN');
    if (shown) return;
    var msg =
      'Welcome to the AI Document Analyzer!\n\n' +
      'To use it you need an API key (Gemini by default, or OpenAI). ' +
      'You will also need to authorize this script.\n\n' +
      'When Google shows an \'app isn\'t verified\' screen, click:\n' +
      '  Advanced \u2192 Go to \u2018' + cfg().PRODUCT_NAME + ' (unsafe)\u2019 \u2192 Allow\n\n' +
      'This happens because the script is a personal/custom project and has not ' +
      'been reviewed by Google. It is safe: the script only reads the Drive file ' +
      'you link and sends it to the AI provider you select.\n\n' +
      'Run \u2018Setup Wizard\u2019 from the ' + cfg().MENU_NAME + ' menu to get started.';
    ui().alert(cfg().PRODUCT_NAME, msg, ui().ButtonSet.OK);
    PropertiesService.getUserProperties().setProperty('AI_WELCOME_SEEN', 'true');
  }

  // Prompt for a provider and API key, store the key, then auto-test.
  function setupWizard() {
    var resp = ui().prompt(
      'Setup Wizard',
      'Choose your AI provider. Type GEMINI or OPENAI (default GEMINI):',
      ui().ButtonSet.OK_CANCEL);
    if (resp.getSelectedButton() !== ui().Button.OK) return;
    var provider = String(resp.getResponseText() || 'GEMINI').toUpperCase().trim();
    if (provider !== 'GEMINI' && provider !== 'OPENAI') {
      ui().alert('Provider must be GEMINI or OPENAI.');
      return;
    }

    // Make sure the Settings tab exists so wizard values have somewhere to live.
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var settings = REAL_AI.Sheet.getSettings(ss);
    if (!settings) {
      REAL_AI.Sheet.buildSettingsSheet(ss);
      settings = REAL_AI.Sheet.getSettings(ss);
    }
    if (settings) setSettingField(settings, 'ai provider', provider === 'OPENAI' ? 'OpenAI' : 'Gemini');

    // Prompt for the user name used to sign the client email.
    var nameResp = ui().prompt(
      'User Name',
      'Enter your name (used to sign the client email). Leave blank to use "' + cfg().DEFAULT_USER_NAME_PLACEHOLDER + '":',
      ui().ButtonSet.OK_CANCEL);
    if (nameResp.getSelectedButton() === ui().Button.OK) {
      var userName = String(nameResp.getResponseText() || '').trim();
      if (settings) setSettingField(settings, 'user name', userName);
    }

    // Prompt for market region and currency (used in the prompt + cost cells).
    // Use a single read for defaults.
    var curSettings = REAL_AI.Sheet.readSettings(ss);
    var regionResp = ui().prompt(
      'Region',
      'Enter your market / region (e.g. "Ottawa, ON, Canada"). Current: ' + (curSettings.region || 'none') + '.',
      ui().ButtonSet.OK_CANCEL);
    if (regionResp.getSelectedButton() === ui().Button.OK) {
      var region = String(regionResp.getResponseText() || '').trim();
      if (settings && region) setSettingField(settings, 'region / location', region);
    }
    var currencyResp = ui().prompt(
      'Currency',
      'Enter the currency code used for repair costs (USD, CAD, AUD, GBP, EUR). Current: ' + (curSettings.currency || 'USD') + '.',
      ui().ButtonSet.OK_CANCEL);
    if (currencyResp.getSelectedButton() === ui().Button.OK) {
      var currency = String(currencyResp.getResponseText() || '').toUpperCase().trim();
      if (settings && currency) {
        setSettingField(settings, 'currency', currency);
        applyCurrencyValidation(settings, currency);
      }
    }

    var keyResp = ui().prompt(
      'API Key',
      'Paste your ' + (provider === 'GEMINI' ? 'Gemini' : 'OpenAI') + ' API key. ' +
      'It is stored privately in your Google account and is never shown again.',
      ui().ButtonSet.OK_CANCEL);
    if (keyResp.getSelectedButton() !== ui().Button.OK) return;
    var key = String(keyResp.getResponseText() || '').trim();
    if (!key) {
      ui().alert('No key was entered.');
      return;
    }
    storeKey(key);
    writeKeyStatus(true);
    ui().alert('Key saved. Now testing the connection...');
    testConnection();
  }

  function testConnection() {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var settings = REAL_AI.Sheet.readSettings(ss);
    var key = keyProp();
    if (!key) {
      ui().alert('No API key saved. Run Setup Wizard first.');
      return;
    }
    try {
      REAL_AI.Providers.testConnection(settings.provider, key); // uses the same retry logic as analysis
      var msg = 'Key works (' + settings.provider + ').';
      try {
        var cm = REAL_AI.Providers.checkModels(settings.provider, key);
        if (cm.missing.length) msg += '\nConfigured models NOT found: ' + cm.missing.join(', ');
        else msg += '\nConfigured models OK: ' + cm.present.join(', ');
      } catch (me) {
        msg += '\n(Model list unavailable: ' + REAL_AI.Errors.mapError(me, settings.provider, { detail: String(me) }).userMessage + ')';
      }
      ui().alert('Connection OK: ' + msg);
      writeLastConnection(ss, 'OK');
    } catch (e) {
      var m = REAL_AI.Errors.mapError(e, settings.provider, { detail: String((e && e.message) || e) });
      writeLastConnection(ss, 'Failed');
      ui().alert('Connection failed: ' + m.userMessage + (m.detail ? '\nDetails: ' + m.detail : ''));
    }
  }

  function clearSavedKey() {
    clearKey();
    writeKeyStatus(false);
    ui().alert('Saved API key removed.');
  }

  function testFileAccess() {
    var resp = ui().prompt('Test File Access', 'Paste a Google Drive PDF link to verify the script can open it:', ui().ButtonSet.OK_CANCEL);
    if (resp.getSelectedButton() !== ui().Button.OK) return;
    var url = String(resp.getResponseText() || '').trim();
    var providerCfg = cfg().PROVIDERS[settingsProviderKey()];
    var result = REAL_AI.Drive.getBlobByUrl(url, providerCfg);
    if (result.ok) {
      ui().alert('File opened. It is a PDF (' + Math.round(result.sizeBytes / 1024) + ' KB) and ready to analyze.');
    } else {
      var m = REAL_AI.Errors.mapError(result.error, settingsProviderKey(), { limitMb: result.limitMb });
      ui().alert('Problem: ' + m.userMessage);
    }
  }

  function settingsProviderKey() {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    return REAL_AI.Sheet.readSettings(ss).provider;
  }

  // Normalize a label/row value for comparison (ignores spaces and slashes).
  function norm(s) { return String(s).toLowerCase().replace(/[\s/]/g, ''); }

  // Write/update a setting field: label in column B, value in column C.
  function setSettingField(settings, label, value) {
    var lastRow = settings.getLastRow();
    var target = norm(label);
    for (var r = 1; r <= lastRow; r++) {
      if (norm(settings.getRange(r, 2).getValue()) === target) {
        settings.getRange(r, 3).setValue(value);
        return true;
      }
    }
    return false;
  }

  // Reflect the saved/not-saved key state in the Settings 'API Key status' cell.
  function writeKeyStatus(saved) {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var settings = REAL_AI.Sheet.getSettings(ss);
    if (settings) setSettingField(settings, 'API Key status', saved ? 'Saved' : 'Not saved');
  }

  // Re-apply a dropdown to the Currency value cell so a wizard-entered code stays
  // in the dropdown (matching the Settings tab design).
  function applyCurrencyValidation(settings, currency) {
    try {
      var lastRow = settings.getLastRow();
      var target = norm('Currency');
      var row = 0;
      for (var r = 1; r <= lastRow; r++) {
        if (norm(settings.getRange(r, 2).getValue()) === target) { row = r; break; }
      }
      if (!row) return;
      var allowed = ['USD', 'CAD', 'AUD', 'GBP', 'EUR'];
      if (allowed.indexOf(String(currency).toUpperCase()) === -1) allowed.push(String(currency).toUpperCase());
      var rule = SpreadsheetApp.newDataValidation().requireValueInList(allowed, true).setAllowInvalid(true).build();
      settings.getRange(row, 3).setDataValidation(rule);
    } catch (e) { /* validation unavailable - ignore */ }
  }

  // Record the last Test Connection result under 'Last connection test'.
  function writeLastConnection(ss, result) {
    var settings = REAL_AI.Sheet.getSettings(ss);
    if (!settings) return;
    var stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
    setSettingField(settings, 'Last connection test', stamp + ' - ' + result);
  }

  // Recreate the Hub and Settings tabs from defaults if missing; tag markers;
  // add sample rows; apply warning protection.
  function repairSetup() {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    try {
      var hub = REAL_AI.Sheet.buildHubSheet(ss);
      var settings = REAL_AI.Sheet.buildSettingsSheet(ss);
      var seeded = REAL_AI.Sheet.seedSampleRows(ss);
      polishHubRows();
      REAL_AI.Sheet.applyWarningProtection(ss);
      var msg = 'Setup repaired. Hub and Settings tabs are ready.';
      if (seeded > 0) msg += ' Sample rows were added.';
      ui().alert(msg);
    } catch (e) {
      var text = (e && (e.userMessage || e.message)) ? (e.userMessage || e.message) : String(e);
      ui().alert('Repair Setup did not fully complete. Your existing Settings tab was left unchanged.\n\n' + text);
    }
  }

  function restoreDefaultColumns() {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    try {
      var added = REAL_AI.Sheet.restoreDefaultColumns(ss);
      if (added.length) {
        ui().alert('Restored missing columns: ' + added.join(', '));
      } else {
        ui().alert('All AI columns are already present.');
      }
    } catch (e) {
      var m = REAL_AI.Errors.mapError(e, settingsProviderKey(), { detail: String(e) });
      ui().alert('Problem: ' + m.userMessage);
    }
  }

  function about() {
    ui().alert(
      cfg().PRODUCT_NAME,
      'This template analyzes home inspection PDFs with AI and fills in an estimate ' +
      'and draft email.\n\n' +
      'Outputs are estimates, not professional inspections or repair quotes. ' +
      'Documents are sent to the selected AI provider.\n\n' +
      'Menu: ' + cfg().MENU_NAME + '.',
      ui().ButtonSet.OK);
  }

  function runSelfCheck() {
    var res = REAL_AI.SelfCheck.selfCheck();
    if (res.ok) {
      ui().alert(cfg().PRODUCT_NAME, 'All checks passed. Configuration, providers and all required functions are in place.', ui().ButtonSet.OK);
      return;
    }
    ui().alert(
      cfg().PRODUCT_NAME,
      'Self check found issues:\n\n' + res.messages.join('\n') + '\n\nRun Repair Setup, then reload the sheet. If it persists, check all .gs files loaded.',
      ui().ButtonSet.OK
    );
  }

  return {
    buildMenu: buildMenu,
    showWelcomeIfFirstRun: showWelcomeIfFirstRun,
    setupWizard: setupWizard,
    testConnection: testConnection,
    clearSavedKey: clearSavedKey,
    testFileAccess: testFileAccess,
    repairSetup: repairSetup,
    restoreDefaultColumns: restoreDefaultColumns,
    about: about,
    runSelfCheck: runSelfCheck,
    keyProp: keyProp,
    hasKey: hasKey
  };
})();

function onOpen(e) {
  REAL_AI.Setup.buildMenu();
  try {
    REAL_AI.Setup.showWelcomeIfFirstRun();
  } catch (err) {
    // The welcome dialog must never prevent the menu from being created if the
    // user has not authorized the script yet.
  }
}

function onInstall(e) {
  onOpen(e);
}

// --- Menu entry points (must be top-level for Apps Script) ---
function realAiSetupWizard() { REAL_AI.Setup.setupWizard(); }
function realAiTestConnection() { REAL_AI.Setup.testConnection(); }
function realAiAnalyzeSelectedRow() { REAL_AI.Code.analyzeSelectedRow(); }
function realAiAnalyzeAllReadyRows() { REAL_AI.Code.analyzeAllReadyRows(); }
function realAiDraftEmail() { REAL_AI.Code.draftEmailForSelectedRow(); }
function realAiDraftRepairRequest() { REAL_AI.Code.draftRepairRequestForSelectedRow(); }
function realAiTestFileAccess() { REAL_AI.Setup.testFileAccess(); }
function realAiRestoreDefaultColumns() { REAL_AI.Setup.restoreDefaultColumns(); }
function realAiRepairSetup() { REAL_AI.Setup.repairSetup(); }
function realAiSelfCheck() { REAL_AI.Setup.runSelfCheck(); }
function realAiClearSavedKey() { REAL_AI.Setup.clearSavedKey(); }
function realAiAbout() { REAL_AI.Setup.about(); }