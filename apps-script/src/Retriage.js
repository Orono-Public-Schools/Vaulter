// ============================================================
// Retriage.js — Runs AI triage over flags that never got it.
//
// Flags written while AI triage was off or failing (no key, billing,
// model errors) sit in the queue with no AI note. Run retriageBacklog
// once from the editor: it reviews them in parallel batches, marks
// likely false positives reviewed by "AI Auto-Review" (as Bulk review
// does), notes the verdict on the rest, and keeps re-scheduling itself
// every minute until the backlog is done. Safe to run again.
//
// clearOpenAiFalsePositives is a one-time cleanup: it closes flags still
// open whose AI note already says "Likely False Positive" (v52-v53 kept
// Critical ones open for a person; since v54 the AI sets them aside).
//
// removeFlagsOutsideImportedOUs deletes flags from OUs that are no longer
// in Setup's "OUs to Import" (for example after turning off /Staff), so
// the queue and the retriage cost cover only the OUs being watched.
// ============================================================

const RETRIAGE_BATCH       = 10;               // requests sent together with fetchAll
const RETRIAGE_BUDGET_MS   = 4.5 * 60 * 1000;  // stop well inside the 6-minute cap
const RETRIAGE_RUNNING_KEY = 'RETRIAGE_RUNNING_SINCE';
const RETRIAGE_STALLS_KEY  = 'RETRIAGE_STALLED_RUNS';  // consecutive runs that reviewed nothing
const RETRIAGE_MAX_STALLS  = 3;

function retriageBacklog() {
  const backend = getAiBackend_();
  if (!backend) throw new Error(AI_NOT_CONFIGURED);

  const props = PropertiesService.getScriptProperties();
  const since = Number(props.getProperty(RETRIAGE_RUNNING_KEY) || 0);
  if (since && Date.now() - since < 6 * 60 * 1000) {
    Logger.log('Retriage: another run is in progress. Not starting a second one.');
    return;
  }
  props.setProperty(RETRIAGE_RUNNING_KEY, String(Date.now()));
  deleteRetriageTriggers_();

  try {
    const start = Date.now();
    const sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEETS.FLAGGED);
    if (sheet.getLastRow() <= 1) { Logger.log('Retriage: Flagged is empty.'); return; }

    const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, 14).getValues();
    const todo = data
      .map((r, i) => ({ r, row: i + 2 }))
      .filter(({ r }) => r[0] && !isTrue_(r[11]) && needsRetriage_(r[13]));
    Logger.log(`Retriage: ${todo.length} unreviewed flag(s) without an AI verdict.`);

    let reviewed = 0, dismissed = 0, failed = 0, lastError = '';
    for (let i = 0; i < todo.length; i += RETRIAGE_BATCH) {
      if (Date.now() - start > RETRIAGE_BUDGET_MS) break;
      const batch = todo.slice(i, i + RETRIAGE_BATCH);
      const requests = batch.map(t => reviewRequest_(backend, t.r[5], t.r[7], t.r[6]));
      // A network failure ("Address unavailable", DNS, timeout) throws instead
      // of returning a response. Retry once, then end this run and let the
      // next one carry on.
      let responses;
      try {
        responses = UrlFetchApp.fetchAll(requests);
      } catch (e) {
        Utilities.sleep(5000);
        try {
          responses = UrlFetchApp.fetchAll(requests);
        } catch (e2) {
          failed += batch.length;
          lastError = String(e2.message).substring(0, 200);
          break;
        }
      }

      responses.forEach((res, j) => {
        const t = batch[j];
        let result;
        try {
          result = parseReview_(geminiText_(backend, res));
        } catch (e) {
          if (String(e.message).startsWith('Empty response')) {
            // Gemini declined to answer (often its own safety filter on a
            // serious prompt): that is a reason for a person to look.
            result = { severity: 'Needs Review', assessment: 'Gemini declined to assess this prompt.',
              reasoning: 'Often a sign the content is sensitive. Review manually.' };
          } else {
            failed++;
            lastError = String(e.message).substring(0, 200);
            return; // left as is; picked up on the next run
          }
        }
        // The row may have moved if someone cleared or edited Flagged meanwhile.
        if (sheet.getRange(t.row, 1).getValue() !== t.r[0]) return;

        const note = `AI (${result.severity}): ${result.assessment} — ${result.reasoning}`;
        if (result.severity === 'Likely False Positive') {
          sheet.getRange(t.row, 12, 1, 3).setValues([['TRUE', 'AI Auto-Review', note]]);
          dismissed++;
        } else {
          sheet.getRange(t.row, 14).setValue(note);
        }
        reviewed++;
      });

      // Every call failing (quota, billing, permissions): end this run early.
      if (reviewed === 0 && failed >= RETRIAGE_BATCH * 2) break;
    }

    invalidateDashCache_();
    const left = todo.length - reviewed;
    Logger.log(`Retriage: reviewed ${reviewed} (${dismissed} likely false positives marked reviewed), `
      + `${failed} failed, ${left} left.` + (lastError ? ` Last error: ${lastError}` : ''));

    const stalls = reviewed > 0 ? 0 : Number(props.getProperty(RETRIAGE_STALLS_KEY) || 0) + 1;
    props.setProperty(RETRIAGE_STALLS_KEY, String(stalls));
    if (left > 0 && stalls < RETRIAGE_MAX_STALLS) {
      ScriptApp.newTrigger('retriageBacklog').timeBased().after(60 * 1000).create();
      Logger.log('Retriage: continuing in about a minute.');
    } else if (left > 0) {
      props.deleteProperty(RETRIAGE_STALLS_KEY);
      Logger.log(`Retriage: stopped after ${RETRIAGE_MAX_STALLS} runs in a row with no successful call. Fix the error above, then run again.`);
    } else {
      props.deleteProperty(RETRIAGE_STALLS_KEY);
      Logger.log('Retriage: backlog done.');
    }
  } finally {
    props.deleteProperty(RETRIAGE_RUNNING_KEY);
  }
}

/** No AI verdict yet: empty notes, or the note left when the AI call failed at import. */
function needsRetriage_(notes) {
  const n = String(notes || '').trim();
  return n === '' || n.startsWith('AI review unavailable');
}

function deleteRetriageTriggers_() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'retriageBacklog')
    .forEach(t => ScriptApp.deleteTrigger(t));
}

/**
 * Run from the editor after removing an OU from "OUs to Import": deletes
 * every flag (reviewed or not) whose OU is not that list or below it.
 * Refuses to run with an empty list, which would delete everything.
 */
function removeFlagsOutsideImportedOUs() {
  const ous = (getSetupConfig_().ous || []).map(o => o.trim().replace(/\/+$/, '')).filter(Boolean);
  if (ous.length === 0) throw new Error('Setup has no OUs to Import; refusing to remove every flag.');
  const keep = ou => {
    const o = String(ou || '').trim();
    return ous.some(p => o === p || o.startsWith(p + '/'));
  };

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30 * 1000)) throw new Error('An import is running. Try again in a few minutes.');
  try {
    const sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEETS.FLAGGED);
    const last  = sheet.getLastRow();
    if (last <= 1) { Logger.log('Flagged is empty.'); return; }
    const cols  = sheet.getLastColumn();
    const data  = sheet.getRange(2, 1, last - 1, cols).getValues();
    const kept  = data.filter(r => keep(r[3]));
    const removedByOu = {};
    data.filter(r => !keep(r[3])).forEach(r => { removedByOu[r[3]] = (removedByOu[r[3]] || 0) + 1; });

    if (kept.length === data.length) { Logger.log(`Nothing to remove. Watching: ${ous.join(', ')}`); return; }
    sheet.getRange(2, 1, last - 1, cols).clearContent();
    if (kept.length) sheet.getRange(2, 1, kept.length, cols).setValues(kept);
    invalidateDashCache_();
    Logger.log(`Removed ${data.length - kept.length} flag(s): `
      + Object.entries(removedByOu).map(([ou, n]) => `${n} from ${ou || '(no OU)'}`).join(', ')
      + `. Kept ${kept.length} from ${ous.join(', ')}.`);
  } finally {
    lock.releaseLock();
  }
}

/**
 * One-time cleanup: marks every open flag whose AI note already reads
 * "Likely False Positive" as reviewed by AI Auto-Review, as the import does
 * now. Run once from the editor. Safe to run again.
 */
function clearOpenAiFalsePositives() {
  const sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEETS.FLAGGED);
  if (sheet.getLastRow() <= 1) { Logger.log('Flagged is empty.'); return 0; }

  const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, 14).getValues();
  const rows = [];
  data.forEach((r, i) => {
    if (r[0] && !isTrue_(r[11]) && /^AI \(Likely False Positive\):/.test(String(r[13] || '').trim())) rows.push(i + 2);
  });
  if (!rows.length) { Logger.log('No open flags with a Likely False Positive verdict.'); return 0; }

  sheet.getRangeList(rows.map(r => 'L' + r)).setValue('TRUE');            // Reviewed
  sheet.getRangeList(rows.map(r => 'M' + r)).setValue('AI Auto-Review');  // Reviewed By
  invalidateDashCache_();
  Logger.log(`Cleared ${rows.length} open flag(s) the AI had already called likely false positives.`);
  return rows.length;
}
