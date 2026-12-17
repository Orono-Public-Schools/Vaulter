// ============================================================
// WebApp.js — Apps Script web app entry point.
// Serves the dashboard and handles API requests from the frontend.
// ============================================================

function doGet(e) {
  const userEmail = Session.getActiveUser().getEmail();
  if (!isAuthorized_(userEmail)) {
    return HtmlService.createHtmlOutput(
      '<h2 style="font-family:sans-serif;color:#cc0000;">Access Denied</h2>' +
      '<p style="font-family:sans-serif;">Your account is not authorized to view this dashboard.</p>'
    ).setTitle('Vaulter — Access Denied');
  }

  const tpl = HtmlService.createTemplateFromFile('index');
  tpl.userEmail = userEmail;
  tpl.userRole  = getUserRole_(userEmail);
  // ?demo=1 opens the dashboard in demo mode (sample data, see Demo.html); ?demo=0 forces live.
  tpl.demoParam = String((e && e.parameter && e.parameter.demo) || '');
  // ?page=filtered opens the AI filtered log (linked from the alert email).
  tpl.pageParam = String((e && e.parameter && e.parameter.page) || '').replace(/[^a-z]/g, '');

  return tpl
    .evaluate()
    .setTitle('Vaulter Dashboard')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ── Authorization ────────────────────────────────────────────

function isAuthorized_(email) {
  if (!email) return false;
  const lc = email.toLowerCase();
  // Check Access_List sheet
  try {
    const ss    = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName(SHEETS.ACCESS_LIST);
    if (sheet && sheet.getLastRow() > 1) {
      const emails = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1)
        .getValues().map(r => String(r[0]).trim().toLowerCase());
      if (emails.includes(lc)) return true;
    }
  } catch (e) {
    Logger.log('isAuthorized_ Access_List error: ' + e.message);
  }
  // Fallback: check legacy Dashboard Access in App_Config
  const config = getAppConfig_();
  const allowed = (config['Dashboard Access'] || '')
    .split(',').map(e => e.trim().toLowerCase()).filter(Boolean);
  return allowed.includes(lc);
}

/** Role from the Access_List sheet ('Admin' | 'Viewer'), or '' if only the legacy list allowed them. */
function getUserRole_(email) {
  try {
    const sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEETS.ACCESS_LIST);
    if (!sheet || sheet.getLastRow() <= 1) return '';
    const lc  = String(email || '').trim().toLowerCase();
    const row = sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).getValues()
      .find(r => String(r[0]).trim().toLowerCase() === lc);
    return row ? String(row[1] || 'Viewer') : '';
  } catch (e) {
    return '';
  }
}

// ── Client-callable API functions ────────────────────────────
// These are called via google.script.run from the frontend.

/**
 * Returns the current pending export status for the dashboard banner.
 */
function getPendingExportStatus() {
  const props   = PropertiesService.getScriptProperties();
  const pending = JSON.parse(props.getProperty('PENDING_EXPORTS') || '[]');
  return { count: pending.length };
}

/**
 * Everything the dashboard needs in one call: the newest flags, totals over
 * every row, the recent run log and the pipeline readout. Cached for 60 s;
 * writes call invalidateDashCache_().
 */
function getDashboardData() {
  const cache  = CacheService.getScriptCache();
  const cached = cache.get('VAULTER_DASH');
  if (cached) return JSON.parse(cached);

  const ss    = SpreadsheetApp.openById(SPREADSHEET_ID);
  const flags = readFlags_(ss);
  // The queue shows open flags; reviewed and AI-cleared ones are history.
  // Send every open flag (an old one must never fall off the list) and the
  // newest reviewed ones for the Reviewed tab.
  const open = flags.filter(f => f.reviewed !== 'TRUE');
  const done = flags.filter(f => f.reviewed === 'TRUE');
  const data  = {
    totals: {
      all:        flags.length,
      unreviewed: open.length,
      reviewed:   done.length,
    },
    flags:    open.slice(0, DASH_MAX_OPEN).concat(done.slice(0, DASH_MAX_REVIEWED))
      .sort((a, b) => b.timestamp.localeCompare(a.timestamp)),
    runLog:   getRecentRuns_(ss),
    pipeline: getPipelineStatus_(ss),
  };
  try { cache.put('VAULTER_DASH', JSON.stringify(data), 60); } catch (e) {}
  return data;
}

/** Every Flagged row as an object, newest first. */
const DASH_MAX_OPEN     = 1000; // open flags sent to the dashboard (Bulk review loads them all)
const DASH_MAX_REVIEWED = 300;  // newest reviewed / AI-cleared flags, for the Reviewed tab

function readFlags_(ss) {
  const sheet = ss.getSheetByName(SHEETS.FLAGGED);
  if (!sheet || sheet.getLastRow() <= 1) return [];
  return sheet.getRange(2, 1, sheet.getLastRow() - 1, 14).getValues()
    .filter(r => r[0])
    .map(r => ({
      flagId:         r[0],
      exportId:       r[1],
      userEmail:      r[2],
      ouPath:         r[3], // stores grade (e.g. "Grade 09")
      timestamp:      cellString_(r[4]),
      queryText:      r[5],
      category:       r[6],
      matchedKeyword: r[7],
      severity:       r[8],
      alertSent:      isTrue_(r[9]) ? 'TRUE' : 'FALSE',
      alertSentAt:    cellString_(r[10]),
      reviewed:       isTrue_(r[11]) ? 'TRUE' : 'FALSE',
      reviewedBy:     r[12] || '',
      notes:          r[13] || '',
    }))
    .sort((a, b) => b.timestamp.localeCompare(a.timestamp));
}

function isTrue_(v) { return v === true || v === 'TRUE'; }

/** Sheet cells may come back as Date objects; the client wants strings. */
function cellString_(v) {
  if (v instanceof Date) return v.toISOString();
  return v == null ? '' : String(v);
}

/** Readout strip: schedule, last run, rule count, exports in flight. */
function getPipelineStatus_(ss) {
  const setup = getSetupConfig_();
  const rules = ss.getSheetByName(SHEETS.ALERTS_CONFIG);
  const ruleCount = rules && rules.getLastRow() > 1
    ? rules.getRange(2, 1, rules.getLastRow() - 1, 4).getValues().filter(r => r[0] && isTrue_(r[3])).length
    : 0;
  const runs = getRecentRuns_(ss);
  let pending = 0;
  try { pending = JSON.parse(PropertiesService.getScriptProperties().getProperty('PENDING_EXPORTS') || '[]').length; } catch (e) {}
  return {
    status:         setup.status || 'Active',
    frequency:      setup.frequency || 'daily',
    importTime:     normalizeTime_(setup.importTime || '06:00'),
    importDay:      setup.importDay || 'Monday',
    nextRun:        describeNextRun_(setup, new Date(), Session.getScriptTimeZone()),
    lastRun:        runs[0] || null,
    ruleCount,
    pendingExports: pending,
  };
}

function describeNextRun_(setup, now, tz) {
  if ((setup.status || '') === 'Paused') return 'Paused';
  const freq = (setup.frequency || 'daily').toLowerCase();
  if (freq === 'hourly') return 'Within the hour';
  const time  = normalizeTime_(setup.importTime || '06:00');
  const nowHM = Utilities.formatDate(now, tz, 'HH:mm');
  if (freq === 'weekly') {
    const today = Utilities.formatDate(now, tz, 'EEEE');
    const day   = setup.importDay || 'Monday';
    return (today === day && nowHM < time) ? `Today ${time}` : `${day} ${time}`;
  }
  return (nowHM < time ? 'Today ' : 'Tomorrow ') + time;
}

function getTrendData_() {
  const ss    = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName(SHEETS.VAULT_DATA);
  if (sheet.getLastRow() <= 1) return { byDay: [], byOU: [], byUser: [] };

  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 10).getValues();

  // Records by day (col F = Timestamp)
  const dayMap = {};
  rows.forEach(r => {
    const d = r[5] ? r[5].toString().substring(0, 10) : 'Unknown';
    dayMap[d] = (dayMap[d] || 0) + 1;
  });
  const byDay = Object.entries(dayMap)
    .sort(([a], [b]) => a.localeCompare(b))
    .map(([date, count]) => ({ date, count }));

  // Records by OU (col E)
  const ouMap = {};
  rows.forEach(r => {
    const ou = r[4] || 'Unknown';
    ouMap[ou] = (ouMap[ou] || 0) + 1;
  });
  const byOU = Object.entries(ouMap)
    .sort(([, a], [, b]) => b - a)
    .map(([ou, count]) => ({ ou, count }));

  // Top users by volume (col D)
  const userMap = {};
  rows.forEach(r => {
    const u = r[3] || 'Unknown';
    userMap[u] = (userMap[u] || 0) + 1;
  });
  const byUser = Object.entries(userMap)
    .sort(([, a], [, b]) => b - a)
    .slice(0, 20)
    .map(([user, count]) => ({ user, count }));

  return { byDay, byOU, byUser };
}

function getRecentRuns_(ss) {
  ss = ss || SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName(SHEETS.RUN_LOG);
  if (sheet.getLastRow() <= 1) return [];

  const startRow = Math.max(2, sheet.getLastRow() - 9);
  return sheet.getRange(startRow, 1, sheet.getLastRow() - startRow + 1, 8).getValues()
    .filter(r => r[0])
    .reverse()
    .map(r => ({
      runId:      r[0],
      startedAt:  cellString_(r[1]),
      completedAt:cellString_(r[2]),
      status:     r[3],
      imported:   r[4],
      flagged:    r[5],
      alerted:    r[6],
      error:      r[7],
    }));
}

/**
 * Marks a flagged item as reviewed.
 * Called from the dashboard by an authorized user.
 */
function getFilteredLog() {
  const userEmail = Session.getActiveUser().getEmail();
  if (!isAuthorized_(userEmail)) throw new Error('Unauthorized');
  const ss    = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName(SHEETS.AI_FILTERED);
  if (!sheet || sheet.getLastRow() <= 1) return [];
  return sheet.getRange(2, 1, sheet.getLastRow() - 1, 9).getValues()
    .filter(r => r[0])
    .sort((a, b) => new Date(b[0]) - new Date(a[0])) // newest first
    .slice(0, 200)
    .map(r => ({
      filteredAt:  r[0] ? String(r[0]).substring(0, 19).replace('T', ' ') : '',
      userEmail:   r[1],
      ouPath:      r[2],
      category:    r[3],
      keyword:     r[4],
      verdict:     r[5],
      assessment:  r[6],
      reasoning:   r[7],
      promptText:  r[8],
    }));
}

function clearFilteredLog() {
  const userEmail = Session.getActiveUser().getEmail();
  if (!isAuthorized_(userEmail)) throw new Error('Unauthorized');
  const ss    = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName(SHEETS.AI_FILTERED);
  if (sheet && sheet.getLastRow() > 1) sheet.deleteRows(2, sheet.getLastRow() - 1);
  return { success: true };
}

function invalidateDashCache_() {
  try { CacheService.getScriptCache().remove('VAULTER_DASH'); } catch (e) {}
}

function markReviewed(flagId, notes) {
  const userEmail = Session.getActiveUser().getEmail();
  if (!isAuthorized_(userEmail)) throw new Error('Unauthorized');

  const ss    = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName(SHEETS.FLAGGED);
  const data  = sheet.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === flagId) {
      sheet.getRange(i + 1, 12).setValue('TRUE');      // Reviewed
      sheet.getRange(i + 1, 13).setValue(userEmail);   // Reviewed By
      sheet.getRange(i + 1, 14).setValue(notes || ''); // Notes
      invalidateDashCache_();
      return { success: true };
    }
  }
  return { success: false, error: 'Flag ID not found' };
}

/** Returns unreviewed flagged items for client-driven bulk AI review. */
function getUnreviewedFlags() {
  const userEmail = Session.getActiveUser().getEmail();
  if (!isAuthorized_(userEmail)) throw new Error('Unauthorized');
  const ss    = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName(SHEETS.FLAGGED);
  if (sheet.getLastRow() <= 1) return [];
  return sheet.getRange(2, 1, sheet.getLastRow() - 1, 14).getValues()
    .filter(r => r[0] && !isTrue_(r[11]))
    .map(r => ({
      flagId:         r[0],
      userEmail:      r[2],
      ouPath:         r[3],
      timestamp:      cellString_(r[4]),
      promptText:     r[5],
      category:       r[6],
      matchedKeyword: r[7],
      severity:       r[8],
      alertSent:      isTrue_(r[9]) ? 'TRUE' : 'FALSE',
      alertSentAt:    cellString_(r[10]),
      notes:          r[13] || '',
    }));
}

/** Applies an AI review result to a single flagged row. */
function applyAIReview(flagId, severity, assessment, reasoning) {
  const userEmail = Session.getActiveUser().getEmail();
  if (!isAuthorized_(userEmail)) throw new Error('Unauthorized');
  const ss    = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName(SHEETS.FLAGGED);
  const rows  = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] !== flagId) continue;
    // A person's review is final: never overwrite it with an AI verdict
    // (for example from a Bulk review queue loaded before someone else closed the flag).
    if (isTrue_(rows[i][11]) && rows[i][12] !== 'AI Auto-Review') {
      return { success: true, skipped: 'already reviewed by ' + rows[i][12] };
    }
    const note = `AI (${severity}): ${assessment} — ${reasoning}`;
    if (severity === 'Likely False Positive') {
      sheet.getRange(i + 1, 12).setValue('TRUE');
      sheet.getRange(i + 1, 13).setValue('AI Auto-Review');
    }
    sheet.getRange(i + 1, 14).setValue(note);
    invalidateDashCache_();
    return { success: true };
  }
  return { success: false };
}

/**
 * Clears all data rows from the Vault_Data sheet.
 * Used to purge legacy records from before in-memory scanning was introduced.
 */
function clearVaultData() {
  const userEmail = Session.getActiveUser().getEmail();
  if (!isAuthorized_(userEmail)) throw new Error('Unauthorized');
  const ss    = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName(SHEETS.VAULT_DATA);
  if (sheet && sheet.getLastRow() > 1) sheet.deleteRows(2, sheet.getLastRow() - 1);
  return { success: true };
}

function clearAllFlagged() {
  const userEmail = Session.getActiveUser().getEmail();
  if (!isAuthorized_(userEmail)) throw new Error('Unauthorized');
  const ss    = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName(SHEETS.FLAGGED);
  if (sheet.getLastRow() > 1) sheet.deleteRows(2, sheet.getLastRow() - 1);
  invalidateDashCache_();
  return { success: true };
}

function reviewFlagWithAI(flagId, promptText, matchedKeyword, category) {
  const userEmail = Session.getActiveUser().getEmail();
  if (!isAuthorized_(userEmail)) throw new Error('Unauthorized');
  const backend = getAiBackend_();
  if (!backend) throw new Error(AI_NOT_CONFIGURED);
  return { flagId, ...callGeminiReview_(backend, promptText, matchedKeyword, category) };
}

// ── Gemini backends ──────────────────────────────────────────
//
// Two ways to reach Gemini, chosen by Script Properties:
//   VERTEX_PROJECT_ID  a Google Cloud project with aiplatform.googleapis.com
//                      (shown as "Agent Platform API" since 2026) on and
//                      billing linked. Calls run as the script's account
//                      (its OAuth token, no key). VERTEX_LOCATION is optional,
//                      default "us" (US multi-region, processing stays in the US).
//   GEMINI_API_KEY     an AI Studio key. Used when no Vertex project is set.

const AI_NOT_CONFIGURED = 'AI triage is not configured: set VERTEX_PROJECT_ID or GEMINI_API_KEY in Script Properties.';

function getAiBackend_() {
  const props   = PropertiesService.getScriptProperties();
  const project = (props.getProperty('VERTEX_PROJECT_ID') || '').trim();
  if (project) {
    return { kind: 'vertex', project, location: (props.getProperty('VERTEX_LOCATION') || 'us').trim() };
  }
  const key = (props.getProperty('GEMINI_API_KEY') || '').trim();
  return key ? { kind: 'key', key } : null;
}

function vertexHost_(location) {
  if (location === 'global') return 'https://aiplatform.googleapis.com';
  if (location === 'us' || location === 'eu') return `https://aiplatform.${location}.rep.googleapis.com`;
  return `https://${location}-aiplatform.googleapis.com`;
}

/** Builds one generateContent request (UrlFetchApp params, usable with fetchAll). */
function geminiRequest_(backend, systemPrompt, userText, generationConfig) {
  const payload = JSON.stringify({
    systemInstruction: { parts: [{ text: systemPrompt }] },
    contents: [{ role: 'user', parts: [{ text: userText }] }],
    generationConfig,
  });

  let url, headers = {};
  if (backend.kind === 'vertex') {
    url = `${vertexHost_(backend.location)}/v1/projects/${encodeURIComponent(backend.project)}`
        + `/locations/${encodeURIComponent(backend.location)}/publishers/google/models/${GEMINI_MODEL}:generateContent`;
    headers = {
      Authorization: 'Bearer ' + ScriptApp.getOAuthToken(),
      // Bill and count quota against the Vertex project, not Apps Script's hidden one.
      'x-goog-user-project': backend.project,
    };
  } else {
    url = `https://generativelanguage.googleapis.com/v1beta/models/${GEMINI_MODEL}:generateContent?key=${encodeURIComponent(backend.key)}`;
  }

  return { url, method: 'post', contentType: 'application/json', headers, payload, muteHttpExceptions: true };
}

/** Sends one generateContent request and returns the model's text. */
function callGemini_(backend, systemPrompt, userText, generationConfig) {
  const req = geminiRequest_(backend, systemPrompt, userText, generationConfig);
  return geminiText_(backend, UrlFetchApp.fetch(req.url, req));
}

/** Returns the model's text from a generateContent response, or throws. */
function geminiText_(backend, res) {
  const label = backend.kind === 'vertex' ? 'Vertex AI' : 'Gemini API';
  if (res.getResponseCode() !== 200) throw new Error(`${label} error ${res.getResponseCode()}: ${res.getContentText()}`);

  const parts = JSON.parse(res.getContentText())?.candidates?.[0]?.content?.parts || [];
  const raw = parts.filter(p => p.text && !p.thought).map(p => p.text).join('');
  if (!raw) throw new Error(`Empty response from ${label}.`);
  return raw;
}

/**
 * Diagnostic: run from the script editor when AI triage fails. Tries the
 * configured backend, then (for Vertex) a few models at a few locations,
 * and logs which ones answer. Sends no student data.
 */
function testAiAccess() {
  const backend = getAiBackend_();
  if (!backend) { Logger.log(AI_NOT_CONFIGURED); return; }
  const models = [...new Set([GEMINI_MODEL, 'gemini-3.8-flash', 'gemini-3.6-flash', 'gemini-3.5-flash', 'gemini-3.1-flash-lite'])];
  const locations = backend.kind === 'vertex'
    ? [...new Set([backend.location, 'global', 'us', 'us-central1'])]
    : ['(api key)'];
  Logger.log(`Backend: ${backend.kind}${backend.project ? ' / project ' + backend.project : ''}`);
  for (const loc of locations) {
    for (const model of models) {
      const url = backend.kind === 'vertex'
        ? `${vertexHost_(loc)}/v1/projects/${encodeURIComponent(backend.project)}/locations/${encodeURIComponent(loc)}/publishers/google/models/${model}:generateContent`
        : `https://generativelanguage.googleapis.com/v1beta/models/${model}:generateContent?key=${encodeURIComponent(backend.key)}`;
      const headers = backend.kind === 'vertex'
        ? { Authorization: 'Bearer ' + ScriptApp.getOAuthToken(), 'x-goog-user-project': backend.project }
        : {};
      const res = UrlFetchApp.fetch(url, {
        method: 'post', contentType: 'application/json', headers, muteHttpExceptions: true,
        payload: JSON.stringify({ contents: [{ role: 'user', parts: [{ text: 'Reply with OK.' }] }], generationConfig: { maxOutputTokens: 256 } }),
      });
      const code = res.getResponseCode();
      let msg = '';
      if (code !== 200) { try { msg = JSON.parse(res.getContentText()).error.message.substring(0, 140); } catch (e) { msg = res.getContentText().substring(0, 140); } }
      Logger.log(`${code === 200 ? 'OK ' : 'ERR'} ${code}  ${loc.padEnd(12)} ${model.padEnd(24)} ${msg}`);
    }
  }
}

const REVIEW_SYSTEM_PROMPT = `You are a school safety analyst reviewing flagged student AI prompts at a K-12 school.
Assess whether the flagged query is a genuine safety concern or a false positive.
Consider: academic/educational intent = likely false positive. Specific personal operational detail = concern.
Pasted articles, readings, quizzes, worksheets and source texts that merely contain the keyword are likely false positives; judge what the student is asking for and anything they write about themselves.
Long prompts are excerpted: the start, then the text around the matched keyword.
Keep assessment to one short sentence. Keep reasoning to 1-2 short sentences max.
Respond ONLY with valid JSON: {"severity":"Genuine Concern"|"Likely False Positive"|"Needs Review","assessment":"one sentence verdict","reasoning":"1-2 short sentences"}`;

/**
 * Short prompts go whole. Long ones (often a pasted article) send the start,
 * where the student's own request usually is, plus the text around the
 * keyword, which may sit thousands of characters in.
 */
function reviewExcerpt_(promptText, matchedKeyword) {
  const text = String(promptText || '');
  if (text.length <= 1200) return text;
  const head = text.substring(0, 400);
  const at   = matchedKeyword ? text.toLowerCase().indexOf(String(matchedKeyword).toLowerCase()) : -1;
  if (at < 0 || at < 400) return text.substring(0, 1200) + ' …';
  const from = Math.max(400, at - 400);
  return `${head} … ${text.substring(from, Math.min(text.length, at + 400))} …`;
}

function reviewRequest_(backend, promptText, matchedKeyword, category) {
  return geminiRequest_(backend, REVIEW_SYSTEM_PROMPT,
    `Prompt: "${reviewExcerpt_(promptText, matchedKeyword)}"\nMatched keyword: "${matchedKeyword}"\nCategory: "${category}"`,
    { temperature: 0.2, maxOutputTokens: 2048, responseMimeType: 'application/json' });
}

function parseReview_(raw) {
  try {
    return JSON.parse(raw);
  } catch (e) {
    // Truncated or malformed JSON — return a safe needs-review default
    Logger.log('Gemini JSON parse failed: ' + e.message + ' raw: ' + raw.substring(0, 200));
    return { severity: 'Needs Review', assessment: 'AI response could not be parsed.', reasoning: 'The prompt may be too long or the AI response was truncated. Review manually.' };
  }
}

function callGeminiReview_(backend, promptText, matchedKeyword, category) {
  const req = reviewRequest_(backend, promptText, matchedKeyword, category);
  return parseReview_(geminiText_(backend, UrlFetchApp.fetch(req.url, req)));
}

/**
 * Calls Gemini to suggest K-12 safety alert keyword categories.
 * Returns array of {category, keywords, severity, action} objects.
 */
function suggestAlertCriteria() {
  const userEmail = Session.getActiveUser().getEmail();
  if (!isAuthorized_(userEmail)) throw new Error('Unauthorized');
  const backend = getAiBackend_();
  if (!backend) throw new Error(AI_NOT_CONFIGURED);

  const systemPrompt = `You are a K-12 school safety expert helping configure an AI monitoring system for student Gemini AI usage.
Generate a comprehensive list of alert categories and keywords for flagging potentially harmful student prompts.
Focus on real safety concerns: self-harm, violence/threats, sexual content, drugs/substances, harassment/bullying, cheating/academic dishonesty, radicalization, weapons.
Use specific multi-word phrases (not single short words) to minimize false positives. Think like a school counselor or administrator.
Respond ONLY with a valid JSON array: [{"category":"Category Name","keywords":"phrase1,phrase2,phrase3","severity":"Critical|High|Medium|Low","action":"Both|Email|Sheet"}]
Include 8-10 categories with 6-10 specific keywords/phrases each.`;

  const raw = callGemini_(backend, systemPrompt,
    'Generate K-12 student safety monitoring criteria for a Minnesota school district. Cover all major safety concern categories.',
    { temperature: 0.3, maxOutputTokens: 4096, responseMimeType: 'application/json' });
  return JSON.parse(raw);
}

/**
 * Appends selected AI-suggested criteria rows to the Alerts_Config sheet.
 */
function applyAlertCriteria(categories) {
  const userEmail = Session.getActiveUser().getEmail();
  if (!isAuthorized_(userEmail)) throw new Error('Unauthorized');
  if (!categories || !categories.length) return { success: true, added: 0 };
  const ss    = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName(SHEETS.ALERTS_CONFIG);
  const rows  = categories.map(c => [c.category, c.keywords, c.severity, 'TRUE', c.action || 'Email']);
  sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, 5).setValues(rows);
  return { success: true, added: rows.length };
}

// ── Settings ─────────────────────────────────────────────────

/**
 * Returns all current settings + OU list for the Settings tab.
 */
function getSettingsData() {
  const userEmail = Session.getActiveUser().getEmail();
  if (!isAuthorized_(userEmail)) throw new Error('Unauthorized');

  const appConfig   = getAppConfig_();
  const setupConfig = getSetupConfig_();
  const ous         = getOUList_();

  return {
    ous,
    selectedOUs:    (setupConfig.ous || []).filter(Boolean),
    dateRange:      setupConfig.dateRange  || 'week',
    frequency:      setupConfig.frequency  || 'daily',
    importTime:     normalizeTime_(setupConfig.importTime || '06:00'),
    importDay:      setupConfig.importDay  || 'Monday',
    status:         setupConfig.status     || 'Active',
    adminEmail:     appConfig['Admin Email']        || '',
    alertRecipients:appConfig['Alert Recipients']   || '',
    dashboardAccess:appConfig['Dashboard Access']   || '',
    fromName:       appConfig['From Name']           || 'Vaulter Alerts',
    replyTo:        appConfig['Reply-To']            || '',
    alertCooldown:  appConfig['Alert Cooldown (h)'] || '1',
  };
}

/**
 * Saves settings from the Settings tab back to the sheets.
 */
function saveSettings(data) {
  if (!data) throw new Error('No settings data received. Please try again.');
  const userEmail = Session.getActiveUser().getEmail();
  if (!isAuthorized_(userEmail)) throw new Error('Unauthorized');

  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);

  // Write App_Config
  const appSheet = ss.getSheetByName(SHEETS.APP_CONFIG);
  const appData  = appSheet.getDataRange().getValues();
  const appMap   = {
    'Admin Email':        data.adminEmail || '',
    'Alert Recipients':   data.alertRecipients || '',
    'Dashboard Access':   data.dashboardAccess || '',
    'From Name':          data.fromName || '',
    'Reply-To':           data.replyTo || '',
    'Alert Cooldown (h)': data.alertCooldown || '',
  };
  for (let i = 1; i < appData.length; i++) {
    if (appMap.hasOwnProperty(appData[i][0])) {
      appSheet.getRange(i + 1, 2).setValue(appMap[appData[i][0]]);
    }
  }

  // Write Setup
  const setupSheet = ss.getSheetByName(SHEETS.SETUP);
  const setupData  = setupSheet.getDataRange().getValues();
  const setupMap   = {
    'OUs to Import':       (data.selectedOUs || []).join(','),
    'Date Range':          data.dateRange,
    'Import Frequency':    data.frequency,
    'Import Time (24h)':   data.importTime,
    'Import Day':          data.importDay,
    'Status':              data.status,
  };
  for (let i = 1; i < setupData.length; i++) {
    if (setupMap.hasOwnProperty(setupData[i][0])) {
      const cell = setupSheet.getRange(i + 1, 2);
      if (setupData[i][0] === 'Import Time (24h)') cell.setNumberFormat('@'); // keep "06:00" as text
      cell.setValue(setupMap[setupData[i][0]]);
    }
  }

  // Reinstall trigger if schedule changed
  installTrigger();
  invalidateDashCache_();

  return { success: true };
}

// ── Access Management ────────────────────────────────────────

function getAccessList() {
  const userEmail = Session.getActiveUser().getEmail();
  if (!isAuthorized_(userEmail)) throw new Error('Unauthorized');
  const ss    = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName(SHEETS.ACCESS_LIST);
  if (!sheet || sheet.getLastRow() <= 1) return [];
  return sheet.getRange(2, 1, sheet.getLastRow() - 1, 4).getValues()
    .filter(r => r[0])
    .map(r => ({
      email:   String(r[0]).trim(),
      role:    r[1] || 'Viewer',
      addedBy: r[2] || '',
      addedAt: r[3] ? String(r[3]).substring(0, 19).replace('T', ' ') : '',
    }));
}

function addAccessUser(email, role) {
  const userEmail = Session.getActiveUser().getEmail();
  if (!isAuthorized_(userEmail)) throw new Error('Unauthorized');
  if (!email || !email.includes('@')) throw new Error('Invalid email address');

  const ss    = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName(SHEETS.ACCESS_LIST);

  // Check for duplicate
  if (sheet.getLastRow() > 1) {
    const existing = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1)
      .getValues().map(r => String(r[0]).trim().toLowerCase());
    if (existing.includes(email.trim().toLowerCase())) {
      return { success: false, error: 'User already has access' };
    }
  }

  sheet.appendRow([email.trim(), role || 'Viewer', userEmail, new Date()]);
  return { success: true };
}

function removeAccessUser(email) {
  const userEmail = Session.getActiveUser().getEmail();
  if (!isAuthorized_(userEmail)) throw new Error('Unauthorized');

  const ss    = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName(SHEETS.ACCESS_LIST);
  if (sheet.getLastRow() <= 1) return { success: false, error: 'User not found' };

  const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getValues();
  for (let i = 0; i < data.length; i++) {
    if (String(data[i][0]).trim().toLowerCase() === email.trim().toLowerCase()) {
      sheet.deleteRow(i + 2);
      return { success: true };
    }
  }
  return { success: false, error: 'User not found' };
}

function updateAccessRole(email, newRole) {
  const userEmail = Session.getActiveUser().getEmail();
  if (!isAuthorized_(userEmail)) throw new Error('Unauthorized');

  const ss    = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName(SHEETS.ACCESS_LIST);
  if (sheet.getLastRow() <= 1) return { success: false, error: 'User not found' };

  const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getValues();
  for (let i = 0; i < data.length; i++) {
    if (String(data[i][0]).trim().toLowerCase() === email.trim().toLowerCase()) {
      sheet.getRange(i + 2, 2).setValue(newRole);
      return { success: true };
    }
  }
  return { success: false, error: 'User not found' };
}

/**
 * Fetches all OUs from the Admin SDK.
 */
function getOUList_() {
  try {
    const res  = UrlFetchApp.fetch(
      `${ADMIN_API}/customer/${CUSTOMER_ID}/orgunits?type=all`,
      authFetchOptions_()
    );

    const code = res.getResponseCode();
    if (code !== 200) {
      Logger.log(`getOUList_ HTTP ${code}: ${res.getContentText()}`);
      return [{ path: '/', name: '/ (All Users)', depth: 0 }];
    }

    const data = JSON.parse(res.getContentText());
    const ous  = (data.organizationUnits || [])
      .map(ou => ({ path: ou.orgUnitPath, name: ou.name }))
      .sort((a, b) => a.path.localeCompare(b.path));

    Logger.log(`getOUList_ fetched ${ous.length} OUs`);

    return [{ path: '/', name: '/ (All Users)', depth: 0 }, ...ous.map(ou => ({
      path:  ou.path,
      name:  ou.name,
      depth: (ou.path.match(/\//g) || []).length - 1,
    }))];
  } catch (e) {
    Logger.log('getOUList_ error: ' + e.message);
    return [{ path: '/', name: '/ (All Users)', depth: 0 }];
  }
}

/**
 * Runs the full import → scan → alert pipeline immediately.
 * Called from the dashboard "Run Now" button.
 */
function runPipelineNow() {
  const userEmail = Session.getActiveUser().getEmail();
  if (!isAuthorized_(userEmail)) throw new Error('Unauthorized');
  runPipeline();
  return { success: true };
}

// Required for HtmlService.createTemplateFromFile
function include_(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/**
 * Normalises an importTime value to HH:MM (required by <input type="time">).
 * Handles Date objects (when the Sheet cell is time-formatted) and plain strings.
 */
function normalizeTime_(val) {
  if (!val) return '06:00';
  if (val instanceof Date) {
    const h = String(val.getHours()).padStart(2, '0');
    const m = String(val.getMinutes()).padStart(2, '0');
    return `${h}:${m}`;
  }
  // HH:MM, H:MM, H:MM:SS, optionally with AM/PM (how Sheets displays a time cell)
  const t = String(val).trim().match(/^(\d{1,2}):(\d{2})(?::\d{2})?\s*([AaPp][Mm])?$/);
  if (!t) return '06:00';
  let h = parseInt(t[1], 10);
  if (t[3]) h = (h % 12) + (/p/i.test(t[3]) ? 12 : 0);
  if (h > 23) return '06:00';
  return `${String(h).padStart(2, '0')}:${t[2]}`;
}
