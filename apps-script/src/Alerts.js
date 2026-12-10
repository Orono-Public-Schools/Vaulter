// ============================================================
// Alerts.js — Sends email digests for un-alerted flagged content.
// ============================================================

/**
 * Reads un-alerted rows from Flagged sheet and sends one digest email to the
 * configured recipients. The digest lists the most severe items in detail and
 * counts the rest, so a backlog can never push it past Gmail's body-size limit
 * (that used to fail every night and, since nothing got marked as sent, grow
 * the backlog for the next night). Every pending row is marked as alerted:
 * the email gives the full count and points at the dashboard queue.
 * @returns {number} Number of flagged rows covered by the digest
 */
function runAlerts() {
  const pendingRows = getPendingAlertRows_();
  if (pendingRows.length === 0) {
    Logger.log('Alerts: nothing to send.');
    return 0;
  }

  const config     = getAppConfig_();
  const recipients = String(config['Alert Recipients'] || '')
    .split(',').map(e => e.trim()).filter(Boolean);

  if (recipients.length === 0) {
    Logger.log('Alerts: no recipients configured in App_Config.');
    return 0;
  }

  const sorted = [...pendingRows].sort(
    (a, b) => (SEVERITY_ORDER[a.row[8]] ?? 9) - (SEVERITY_ORDER[b.row[8]] ?? 9)
  );
  const dashboardUrl = getDashboardUrl_();

  // Shrink the detailed list until both bodies fit comfortably under the limit.
  let shown = Math.min(sorted.length, DIGEST_MAX_ITEMS);
  let text, html;
  for (;;) {
    text = buildEmailBody_(sorted, shown, dashboardUrl);
    html = buildEmailHtml_(sorted, shown, dashboardUrl);
    const bytes = Utilities.newBlob(text).getBytes().length + Utilities.newBlob(html).getBytes().length;
    if (bytes <= DIGEST_MAX_BYTES || shown === 0) break;
    shown = Math.floor(shown / 2);
  }

  const subject = `[Vaulter] ${sorted.length} flagged prompt${sorted.length > 1 ? 's' : ''} — ${Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'MMM d, yyyy')}`;

  GmailApp.sendEmail(recipients.join(','), subject, text, {
    htmlBody: html,
    name:     config['From Name'] || 'Vaulter Alerts',
    replyTo:  config['Reply-To']  || '',
  });

  markAlertsAsSent_(pendingRows);
  Logger.log(`Alerts: sent digest to ${recipients.join(', ')} covering ${sorted.length} item(s), ${shown} listed.`);
  return sorted.length;
}

function getDashboardUrl_() {
  return PropertiesService.getScriptProperties().getProperty('DASHBOARD_URL')
    || ScriptApp.getService().getUrl() || '';
}

// ── Config ──────────────────────────────────────────────────

function getAppConfig_() {
  const ss    = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName(SHEETS.APP_CONFIG);
  const data  = sheet.getDataRange().getValues().slice(1);
  const config = {};
  data.forEach(r => { if (r[0]) config[r[0]] = r[1]; });
  return config;
}

// ── Pending rows ─────────────────────────────────────────────

function getPendingAlertRows_() {
  const ss    = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName(SHEETS.FLAGGED);
  if (sheet.getLastRow() <= 1) return [];

  const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, 14).getValues();
  return data
    .map((r, i) => ({ row: r, sheetRow: i + 2 }))
    .filter(({ row }) => (row[9] === 'FALSE' || row[9] === false) // col J: Alert Sent
      && !isTrue_(row[11]));                                       // col L: already reviewed or cleared
}

function markAlertsAsSent_(rows) {
  if (rows.length === 0) return;
  const ss    = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName(SHEETS.FLAGGED);
  const now   = new Date().toISOString();
  // One read and one write for columns J:K (Alert Sent, Alert Sent At),
  // instead of two calls per row, so a large backlog cannot time out.
  const first = Math.min(...rows.map(r => r.sheetRow));
  const last  = Math.max(...rows.map(r => r.sheetRow));
  const range = sheet.getRange(first, 10, last - first + 1, 2);
  const vals  = range.getValues();
  rows.forEach(({ sheetRow }) => { vals[sheetRow - first] = ['TRUE', now]; });
  range.setValues(vals);
}

// ── Email builders ───────────────────────────────────────────

const SEVERITY_ORDER = { Critical: 0, High: 1, Medium: 2, Low: 3 };
const SEVERITY_COLORS = {
  Critical: '#cc0000',
  High:     '#e65c00',
  Medium:   '#e6a817',
  Low:      '#2a7ae2',
};

// Gmail rejects bodies past its per-message limit; stay well under it.
const DIGEST_MAX_ITEMS = 50;
const DIGEST_MAX_BYTES = 150 * 1024;
const DIGEST_TEXT_CHARS = 300;
const DIGEST_HTML_CHARS = 120;

function escapeHtml_(v) {
  return String(v ?? '').replace(/[&<>"']/g, c =>
    ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
}

function truncate_(v, n) {
  const t = String(v ?? '');
  return t.length > n ? t.substring(0, n) + '…' : t;
}

/** Counts of the rows not listed in detail, by severity, most severe first. */
function remainderCounts_(sorted, shown) {
  const counts = {};
  sorted.slice(shown).forEach(({ row }) => {
    const sev = row[8] || 'Unrated';
    counts[sev] = (counts[sev] || 0) + 1;
  });
  return Object.keys(counts)
    .sort((a, b) => (SEVERITY_ORDER[a] ?? 9) - (SEVERITY_ORDER[b] ?? 9))
    .map(sev => ({ sev, n: counts[sev] }));
}

function buildEmailBody_(sorted, shown, dashboardUrl) {
  let text = `Vaulter detected ${sorted.length} flagged prompt(s) requiring review.\n\n`;
  sorted.slice(0, shown).forEach(({ row }) => {
    text += `---\n`;
    text += `Severity:  ${row[8]}\n`;
    text += `Category:  ${row[6]}\n`;
    text += `User:      ${row[2]}\n`;
    text += `OU:        ${row[3]}\n`;
    text += `Time:      ${row[4]}\n`;
    text += `Keyword:   ${row[7]}\n`;
    text += `Query:     ${truncate_(row[5], DIGEST_TEXT_CHARS)}\n\n`;
  });
  const rest = remainderCounts_(sorted, shown);
  if (rest.length) {
    text += `---\n${sorted.length - shown} more not listed here: `
      + rest.map(r => `${r.n} ${r.sev}`).join(', ') + `.\n`;
  }
  text += `\nReview the full queue in the Vaulter dashboard${dashboardUrl ? ': ' + dashboardUrl : '.'}\n`;
  return text;
}

function buildEmailHtml_(sorted, shown, dashboardUrl) {
  const rowsHtml = sorted.slice(0, shown).map(({ row }) => {
    const color = SEVERITY_COLORS[row[8]] || '#333';
    return `
      <tr>
        <td style="padding:8px;border-bottom:1px solid #eee;">
          <strong style="color:${color}">${escapeHtml_(row[8])}</strong>
        </td>
        <td style="padding:8px;border-bottom:1px solid #eee;">${escapeHtml_(row[6])}</td>
        <td style="padding:8px;border-bottom:1px solid #eee;">${escapeHtml_(row[2])}</td>
        <td style="padding:8px;border-bottom:1px solid #eee;">${escapeHtml_(row[3])}</td>
        <td style="padding:8px;border-bottom:1px solid #eee;">${escapeHtml_(row[4])}</td>
        <td style="padding:8px;border-bottom:1px solid #eee;font-style:italic;">${escapeHtml_(truncate_(row[5], DIGEST_HTML_CHARS))}</td>
      </tr>`;
  }).join('');

  const rest = remainderCounts_(sorted, shown);
  const restHtml = rest.length
    ? `<p style="margin:16px 0 0;font-size:14px;"><strong>${sorted.length - shown} more not listed here:</strong> `
      + rest.map(r => `<span style="color:${SEVERITY_COLORS[r.sev] || '#333'}">${r.n} ${escapeHtml_(r.sev)}</span>`).join(', ')
      + `.</p>`
    : '';

  const link = dashboardUrl
    ? `<a href="${escapeHtml_(dashboardUrl)}" style="color:#1a73e8;">Open the Vaulter dashboard</a> to review and mark items as resolved.`
    : 'Log into the Vaulter dashboard to review and mark items as resolved.';

  const table = shown > 0 ? `
        <table style="width:100%;border-collapse:collapse;background:#fff;border-radius:6px;overflow:hidden;box-shadow:0 1px 3px rgba(0,0,0,.1);">
          <thead>
            <tr style="background:#f1f3f4;">
              <th style="padding:10px 8px;text-align:left;">Severity</th>
              <th style="padding:10px 8px;text-align:left;">Category</th>
              <th style="padding:10px 8px;text-align:left;">User</th>
              <th style="padding:10px 8px;text-align:left;">OU</th>
              <th style="padding:10px 8px;text-align:left;">Time</th>
              <th style="padding:10px 8px;text-align:left;">Query (preview)</th>
            </tr>
          </thead>
          <tbody>${rowsHtml}</tbody>
        </table>` : '';

  return `
    <div style="font-family:sans-serif;max-width:900px;margin:auto;">
      <div style="background:#1a73e8;color:#fff;padding:20px 24px;border-radius:8px 8px 0 0;">
        <h2 style="margin:0;">Vaulter Alert</h2>
        <p style="margin:4px 0 0;">${sorted.length} flagged prompt${sorted.length > 1 ? 's' : ''} detected</p>
      </div>
      <div style="padding:20px 24px;background:#f8f9fa;border-radius:0 0 8px 8px;">${table}${restHtml}
        <p style="color:#666;font-size:13px;margin-top:16px;">${link}</p>
      </div>
    </div>`;
}
