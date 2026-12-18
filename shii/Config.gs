// Config.gs
// Central configuration. Provider names, limits, column layouts and display
// settings live here so they are easy to update. Never store API keys here.

var REAL_AI = REAL_AI || {};

REAL_AI.CONFIG = {
  PRODUCT_NAME: 'AI Real Estate Document Analyzer + CRM',
  MENU_NAME: 'Real Estate AI',

  // One font for every sheet we build (falls back silently if unavailable).
  FONT_FAMILY: 'Open Sans',

  // Provider settings. Model names change over time; keep them here.
  PROVIDERS: {
    GEMINI: {
      key: 'GEMINI',
      label: 'Gemini',
      primaryModel: 'gemini-3.8-flash',
      fallbackModel: 'gemini-3.7-flash',
      endpointGenerate: 'https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent',
      uploadEndpoint: 'https://generativelanguage.googleapis.com/upload/v1beta/files',
      listModelsEndpoint: 'https://generativelanguage.googleapis.com/v1beta/models',
      keyHeader: 'x-goog-api-key',
      maxInlineBytes: 5 * 1024 * 1024,
      maxUploadBytes: 30 * 1024 * 1024,
      maxPages: 1000,
      supportsFileUpload: true,
      inlineMime: 'application/pdf'
    },
    OPENAI: {
      key: 'OPENAI',
      label: 'OpenAI',
      primaryModel: 'gpt-4.1',
      fallbackModel: 'gpt-4o',
      endpointGenerate: 'https://api.openai.com/v1/chat/completions',
      uploadEndpoint: 'https://api.openai.com/v1/files',
      listModelsEndpoint: 'https://api.openai.com/v1/models',
      authHeader: 'Authorization',
      authPrefix: 'Bearer ',
      maxInlineBytes: 5 * 1024 * 1024,
      maxUploadBytes: 30 * 1024 * 1024,
      maxPages: null,
      supportsFileUpload: true,
      inlineMime: 'application/pdf'
    }
  },

  MAX_RUN_MS: 6 * 60 * 1000,
  STOP_BUFFER_MS: 45 * 1000,
  LOCK_WAIT_MS: 15000,

  MAX_RETRIES: 3,
  BASE_RETRY_MS: 1000,

  METADATA_HUB_KEY: 'real_ai_hub_sheet_id',
  METADATA_SETTINGS_KEY: 'real_ai_settings_sheet_id',
  HUB_FALLBACK_TITLE: 'AI Document Hub',
  SETTINGS_FALLBACK_TITLE: 'Settings',

  MAX_CUSTOM_INSTRUCTIONS: 1000,
  DEFAULT_USER_NAME_PLACEHOLDER: '[Your name]',

  // Hub headers, in display order. Looked up by name, so columns can be reordered.
  // The first HUB_MAIN_COLUMN_COUNT headers form the compact main table; the
  // remaining detail columns live in a column group to the right.
  // 'Highest Severity' is a colored cell next to the defect count.
  HUB_MAIN_COLUMN_COUNT: 8,
  HUB_HEADERS: [
    'Property Address',
    'Client Name',
    'PDF Link (Google Drive)',
    'Status',
    'Defects Found',
    'Highest Severity',
    'Estimated Repair Range (Low / High)',
    'Last Run',
    'Major Defects (with severity)',
    'Maintenance Items',
    'Inspection Limitations',
    'Recommended Next Steps',
    'Draft Email to Client',
    'Draft Repair Request',
    'Cost Notes',
    'Error Details'
  ],

  AI_WRITABLE_HEADERS: [
    'Status',
    'Last Run',
    'Defects Found',
    'Highest Severity',
    'Major Defects (with severity)',
    'Maintenance Items',
    'Estimated Repair Range (Low / High)',
    'Cost Notes',
    'Inspection Limitations',
    'Recommended Next Steps',
    'Draft Repair Request',
    'Draft Email to Client',
    'Error Details'
  ],

  // Column widths (pixels) applied to the Hub for readability. PDF Link stays
  // narrow; the real URL is kept in the cell and clipped.
  HUB_COLUMN_WIDTHS: {
    'Property Address': 220,
    'Client Name': 180,
    'PDF Link (Google Drive)': 160,
    'Status': 270,
    'Defects Found': 80,
    'Highest Severity': 110,
    'Estimated Repair Range (Low / High)': 170,
    'Last Run': 200,
    'Major Defects (with severity)': 330,
    'Maintenance Items': 290,
    'Inspection Limitations': 240,
    'Recommended Next Steps': 280,
    'Draft Email to Client': 340,
    'Draft Repair Request': 320,
    'Cost Notes': 220,
    'Error Details': 260
  },

  SETTINGS_LABEL_A_WIDTH: 300,
  // Settings tab layout (columns B..D; A is a narrow spacer).
  SETT_A_SPACER_WIDTH: 40,
  SETT_B_LABEL_WIDTH: 220,
  SETT_C_VALUE_WIDTH: 260,
  SETT_D_HELP_WIDTH: 360,
  // Settings visual palette (design spec).
  SETT_DESIGN: {
    deep: '#1F4E79',
    lightBlue: '#DCEBF7',
    midBlue: '#4A90C2',
    green: '#2E7D52',
    lightGreen: '#E3F1E8',
    amber: '#FFF3C4',
    error: '#F8D7DA',
    muted: '#6B7785',
    border: '#D5DEE6',
    banded: '#F5F9FC',
    body: '#111827'
  },
  HUB_DATA_ROW_HEIGHT: 34,
  HUB_MAIN_ROW_HEIGHT: 34,
  // Convert plain-text PDF URL cells to a clickable "Open PDF" label so the
  // narrow PDF column stays tidy (the real URL is kept as the hyperlink).
  HUB_LINKIFY_PDF: false,
  STATUS_DROPDOWN_ROWS: 1000,
  // Number of rows we pre-format (widths, top align, row height, PDF plain-text)
  // so new rows below the sample data inherit the behavior.
  MAX_FORMAT_ROWS: 1000,
  // Group the detail columns (Last Run onward) so they can be toggled.
  HUB_COLLAPSE_GROUP: true,
  // Wrap strategy for the detail cells: 'CLIP' = fixed row height, extra text
  // is hidden (clipped), matching the design spec.
  HUB_WRAP_STRATEGY: 'CLIP',

  // Soft severity palette + dark text (design spec). Cells with several
  // severities are colored by the highest severity only.
  SEVERITY_BG: {
    critical: '#F2B8B5',
    major: '#F8CBA4',
    moderate: '#FFF3C4',
    minor: '#DCEBF7',
    routine: '#EEF1F4'
  },
  SEVERITY_TEXT: '#1F2933',
  // Alias kept for compatibility.
  SEVERITY_COLORS: {
    critical: '#F2B8B5',
    major: '#F8CBA4',
    moderate: '#FFF3C4',
    minor: '#DCEBF7',
    routine: '#EEF1F4'
  },

  // Hub display colors (design spec).
  HEADER_BG: '#DCEBF7',
  HEADER_TEXT: '#1F4E79',
  BANDING_ODD: '#ffffff',
  BANDING_EVEN: '#F5F9FC',
  ACCENT: '#4a6fa5',
  TAB_COLOR_HUB: '#4a6fa5',
  TAB_COLOR_SETTINGS: '#8aa2c0',
  STATUS_BG_READY: '#DCEBF7',
  STATUS_BG_DONE: '#E3F1E8',
  STATUS_BG_ERROR: '#F8D7DA',
  STATUS_BG_PROGRESS: '#FFF3C4',
  STATUS_BG_DEFAULT: '#ffffff',

  // ---- Status texts. Every progress text is a REAL step the code performs. ----
  STATUS_OK: 'Done',
  STATUS_READY: 'Ready',
  STATUS_QUEUED: 'Queued',
  STATUS_PROCESSING: 'Processing',
  STATUS_OPENING_PDF: 'Opening PDF\u2026',
  STATUS_READING_REPORT: 'Reading report (about 1 min)\u2026',
  STATUS_CHECKING_RESULTS: 'Checking results\u2026',
  STATUS_WRITING_RESULTS: 'Writing results\u2026',
  STATUS_NEXT_STEPS: 'Preparing next steps\u2026',
  STATUS_DRAFT_EMAIL: 'Drafting email\u2026',
  STATUS_DRAFT_REQUEST: 'Drafting request\u2026',
  // Older names kept so other files and tests that reference them still work.
  STATUS_PROGRESS_READING: 'Opening PDF\u2026',
  STATUS_PROGRESS_SUMMARY: 'Reading report (about 1 min)\u2026',
  STATUS_PROGRESS_EMAIL: 'Drafting email\u2026',
  STATUS_DONE_EMAIL_FAILED: 'Done (email failed, see Error Details)',
  // A status that starts with one of these is a run in progress (never final).
  PROGRESS_PREFIXES: ['Processing', 'Opening', 'Reading', 'Checking', 'Writing', 'Preparing', 'Drafting']
};