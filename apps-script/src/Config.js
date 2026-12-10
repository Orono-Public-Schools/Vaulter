// ============================================================
// Config.js — Central constants.
//
// Nothing district-specific lives here. The Sheet is the one this
// script is bound to, the Workspace customer is whoever runs it, and
// per-install values (Gemini key, optional overrides) are Script
// Properties: Project Settings → Script properties.
//   VERTEX_PROJECT_ID  recommended: Cloud project for AI triage via Vertex AI
//   VERTEX_LOCATION    optional, default "us" (US multi-region)
//   GEMINI_API_KEY     alternative to Vertex: an AI Studio key
//   GEMINI_MODEL       optional, overrides the model below
//   Without either, every keyword hit is flagged (no false-positive filter)
//   and the dashboard's AI buttons are unavailable.
//   SPREADSHEET_ID   optional, use a Sheet other than the bound one
//   DASHBOARD_URL    optional, the deployed web app URL for the Sheet menu
// ============================================================

const SPREADSHEET_ID = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID')
  || (SpreadsheetApp.getActiveSpreadsheet() && SpreadsheetApp.getActiveSpreadsheet().getId());

const SHEETS = {
  VAULT_DATA:    'Vault_Data',
  ALERTS_CONFIG: 'Alerts_Config',
  APP_CONFIG:    'App_Config',
  SETUP:         'Setup',
  FLAGGED:       'Flagged',
  RUN_LOG:       'Run_Log',
  AI_FILTERED:   'AI_Filtered',
  ACCESS_LIST:   'Access_List',
};

// Gemini model for triage and keyword suggestions. Use a stable model,
// not a -preview one: previews can be retired on short notice.
// Current list: https://aistudio.google.com/docs/models
// The GEMINI_MODEL script property overrides it, for when a model is not
// offered to a project or location, or Google retires one before a code update.
const GEMINI_MODEL = (PropertiesService.getScriptProperties().getProperty('GEMINI_MODEL') || '').trim()
  || 'gemini-3.8-flash'; // stable; 3.6 Flash 404s on Vertex for some projects (2026-12-10)

// Admin SDK alias for "the customer of the signed-in admin".
const CUSTOMER_ID = 'my_customer';

const VAULT_API  = 'https://vault.googleapis.com/v1';
const ADMIN_API  = 'https://admin.googleapis.com/admin/directory/v1';

// Vault corpus for Gemini for Google Workspace activity.
// Verify against: https://developers.google.com/vault/reference/rest/v1/matters.exports#CorpusQuery
const GEMINI_CORPUS = 'GEMINI';

// How long (ms) to wait between export status polls
const EXPORT_POLL_INTERVAL_MS = 10000;
const EXPORT_POLL_MAX_ATTEMPTS = 30;
