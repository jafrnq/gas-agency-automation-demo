const HEADERS = {
  Intake: ['Name', 'Email', 'Source', 'First seen at', 'Lead ID', 'Status'],
  Processed: ['Processed at', 'Lead ID', 'Normalized email', 'Idempotency key'],
  Webhook_Log: ['Recorded at', 'Lead ID', 'Outcome', 'HTTP status', 'Attempts', 'Error'],
  Config: ['Setting', 'Value'],
};

const OUTCOME = {
  processed: 'Processed',
  duplicate: 'Duplicate skipped',
  failed: 'Webhook failed',
  invalid: 'Invalid',
};

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Agency Ops')
    .addItem('Process New Leads', 'processNewLeads')
    .addItem('Send Daily Summary', 'sendDailySummary')
    .addItem('Setup Demo Sheets', 'setupDemoSheets')
    .addToUi();
}

function setupDemoSheets() {
  withDocumentLock_(() => {
    const book = SpreadsheetApp.getActiveSpreadsheet();
    const seedRows = {
      Intake: [
        ['Sample Lead', 'lead@example.com', 'Portfolio form', '', '', ''],
        ['Repeat Lead', 'LEAD@example.com', 'Portfolio form', '', '', ''],
        ['Incomplete Lead', 'invalid-email', 'Portfolio form', '', '', ''],
      ],
      Config: [
        ['WEBHOOK_URL', ''],
        ['SUMMARY_EMAIL', ''],
        ['DRY_RUN', true],
      ],
    };

    for (const [name, header] of Object.entries(HEADERS)) {
      const sheet = book.getSheetByName(name) || book.insertSheet(name);
      if (sheet.getLastRow() === 0) {
        const rows = [header, ...(seedRows[name] || [])];
        sheet.getRange(1, 1, rows.length, header.length).setValues(rows);
        sheet.setFrozenRows(1);
      }
      requireDemoSheet_(book, name);
    }
  });
}

function processNewLeads() {
  withDocumentLock_(() => {
    const book = SpreadsheetApp.getActiveSpreadsheet();
    const intake = requireDemoSheet_(book, 'Intake');
    const processed = requireDemoSheet_(book, 'Processed');
    const log = requireDemoSheet_(book, 'Webhook_Log');
    const config = readConfig_(book);
    const receipts = PropertiesService.getDocumentProperties();
    const byEmail = new Map();
    const byKey = new Map();
    for (const [, leadId, email, key] of dataRows_(processed, 'Processed')) {
      byEmail.set(normalizeEmail_(email), leadId);
      byKey.set(key, leadId);
    }
    const loggedSuccesses = new Set(dataRows_(log, 'Webhook_Log')
      .filter(([, , outcome]) => outcome === OUTCOME.processed)
      .map(([, leadId]) => leadId));

    const rows = dataRows_(intake, 'Intake');
    for (const [index, row] of rows.entries()) {
      const lead = {name: clean_(row[0]), email: normalizeEmail_(row[1]), source: clean_(row[2])};
      const [firstSeen, existingId, status] = row.slice(3);
      if (status === OUTCOME.processed || status === OUTCOME.duplicate) continue;
      if (!existingId && !Object.values(lead).some(Boolean)) continue;

      const leadId = existingId || Utilities.getUuid();
      const metadata = intake.getRange(index + 2, 4, 1, 3);
      if (!firstSeen || !existingId) {
        // Persist the identity before issuing any webhook request.
        metadata.setValues([[firstSeen || new Date(), leadId, status]]);
        SpreadsheetApp.flush();
      }

      const error = validateLead_(lead);
      if (error) {
        if (status !== OUTCOME.invalid) logOutcome_(log, leadId, OUTCOME.invalid, {error});
        intake.getRange(index + 2, 6).setValue(OUTCOME.invalid);
        continue;
      }

      const key = idempotencyKey_(book.getId(), lead.email);
      const property = 'agency.receipt.' + key;
      const previousId = byKey.get(key) || byEmail.get(lead.email);
      let outcome;
      if (previousId && previousId !== leadId) {
        outcome = OUTCOME.duplicate;
        logOutcome_(log, leadId, outcome, {});
      } else {
        // Keep an acknowledged delivery across interruptions until sheet changes commit.
        const saved = receipts.getProperty(property);
        let result;
        if (saved) {
          result = JSON.parse(saved);
        } else if (previousId) {
          result = {ok: true};
        } else {
          result = postLead_(config.WEBHOOK_URL, lead, key);
        }
        outcome = result.ok ? OUTCOME.processed : OUTCOME.failed;
        if (result.ok && !previousId) {
          if (!saved) receipts.setProperty(property, JSON.stringify(result));
          processed.appendRow([new Date(), leadId, sheetText_(lead.email), key]);
          byEmail.set(lead.email, leadId);
          byKey.set(key, leadId);
        }
        if (!result.ok || !loggedSuccesses.has(leadId)) {
          logOutcome_(log, leadId, outcome, result);
          if (result.ok) loggedSuccesses.add(leadId);
        }
      }

      intake.getRange(index + 2, 6).setValue(outcome);
      if (outcome === OUTCOME.processed) {
        SpreadsheetApp.flush();
        receipts.deleteProperty(property);
      }
    }
  });
}

// Retry transient responses with 500 ms and 1,000 ms delays, at most three attempts.
function postLead_(url, lead, key) {
  if (!/^https:\/\/[^/\s?#]+(?:[/?#]\S*)?$/i.test(url)) {
    return {ok: false, error: 'Set WEBHOOK_URL to an HTTPS endpoint in Config'};
  }
  for (let attempt = 1; attempt <= 3; attempt++) {
    let status;
    try {
      status = UrlFetchApp.fetch(url, {
        method: 'post',
        contentType: 'application/json',
        payload: JSON.stringify({...lead, idempotencyKey: key}),
        headers: {'Idempotency-Key': key},
        followRedirects: false,
        muteHttpExceptions: true,
      }).getResponseCode();
    } catch (error) {
      // Fetch exceptions can contain URLs or credentials. Keep those out of the sheet.
      return {ok: false, attempts: attempt, error: 'Fetch failed before an HTTP status was available'};
    }
    if (status >= 200 && status < 300) return {ok: true, status, attempts: attempt};
    const retryable = status === 429 || (status >= 500 && status < 600);
    if (!retryable || attempt === 3) {
      return {ok: false, status, attempts: attempt, error: 'Webhook returned HTTP ' + status};
    }
    Utilities.sleep(500 * 2 ** (attempt - 1));
  }
}

function sendDailySummary() {
  const book = SpreadsheetApp.getActiveSpreadsheet();
  const config = readConfig_(book);
  const counts = withDocumentLock_(() => summaryCounts_(
    dataRows_(requireDemoSheet_(book, 'Intake'), 'Intake'),
    dataRows_(requireDemoSheet_(book, 'Processed'), 'Processed'),
    dataRows_(requireDemoSheet_(book, 'Webhook_Log'), 'Webhook_Log'),
    new Date(),
    book.getSpreadsheetTimeZone()
  ));
  const subject = 'Agency Ops lead summary';
  const metrics = ['New', 'Processed', 'Duplicates skipped', 'Webhook failures'];
  const body = [subject, ...counts.map(({day, values}) =>
    day + ' — ' + metrics.map((metric, i) => metric + ': ' + values[i]).join(', ')
  )].join('\n');
  const html = '<h2>' + subject + '</h2><table><tr><th>Date</th>' +
    metrics.map(metric => '<th>' + metric + '</th>').join('') + '</tr>' +
    counts.map(({day, values}) => '<tr><th>' + day + '</th>' +
      values.map(value => '<td>' + value + '</td>').join('') + '</tr>').join('') + '</table>';
  // A blank or mistyped setting keeps the digest in preview mode.
  if (config.DRY_RUN.toLowerCase() !== 'false') {
    Logger.log(body);
    book.toast('Digest preview is in the Apps Script execution log.', 'Agency Ops');
    return {body, html};
  }
  if (!isEmail_(config.SUMMARY_EMAIL)) throw new Error('Set SUMMARY_EMAIL in Config.');
  GmailApp.sendEmail(config.SUMMARY_EMAIL, subject, body, {htmlBody: html});
}

function summaryCounts_(intake, processed, log, now, timeZone) {
  const dayOf = date => Utilities.formatDate(date, timeZone, 'yyyy-MM-dd');
  const today = dayOf(now);
  // Calendar arithmetic in UTC on the local date string handles 23- and 25-hour days.
  const priorDate = new Date(today + 'T00:00:00Z');
  priorDate.setUTCDate(priorDate.getUTCDate() - 1);
  const yesterday = priorDate.toISOString().slice(0, 10);
  const buckets = new Map([[yesterday, [0, 0, 0, 0]], [today, [0, 0, 0, 0]]]);
  const count = (date, index) => {
    if (!(date instanceof Date) || Number.isNaN(date.getTime())) return;
    const bucket = buckets.get(dayOf(date));
    if (bucket) bucket[index]++;
  };
  for (const row of intake) count(row[3], 0);
  for (const [date] of processed) count(date, 1);
  for (const [date, , outcome] of log) {
    if (outcome === OUTCOME.duplicate) count(date, 2);
    if (outcome === OUTCOME.failed) count(date, 3);
  }
  return Array.from(buckets, ([day, values]) => ({day, values}));
}

function logOutcome_(sheet, leadId, outcome, result) {
  sheet.appendRow([new Date(), leadId, outcome, result.status || '', result.attempts || 0, result.error || '']);
}

function validateLead_(lead) {
  const issues = [];
  if (!lead.name) issues.push('name is required');
  if (!isEmail_(lead.email)) issues.push('valid email is required');
  if (!lead.source) issues.push('source is required');
  return issues.join(', ');
}

function isEmail_(email) {
  return /^[^\s@,;<>]+@[^\s@,;<>]+\.[^\s@,;<>]+$/.test(email);
}

function idempotencyKey_(bookId, email) {
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, bookId + '\n' + email);
  return 'agency-v1-' + Utilities.base64EncodeWebSafe(digest).replace(/=+$/, '');
}

function sheetText_(text) {
  return /^[=+\-@']/.test(text) ? "'" + text : text;
}

function normalizeEmail_(value) {
  return clean_(value).toLowerCase();
}

function clean_(value) {
  return String(value ?? '').trim();
}

function readConfig_(book) {
  const config = {WEBHOOK_URL: '', SUMMARY_EMAIL: '', DRY_RUN: 'true'};
  for (const [key, value] of dataRows_(requireDemoSheet_(book, 'Config'), 'Config')) {
    if (Object.hasOwn(config, key)) config[key] = clean_(value);
  }
  return config;
}

function dataRows_(sheet, name) {
  const count = sheet.getLastRow() - 1;
  return count > 0 ? sheet.getRange(2, 1, count, HEADERS[name].length).getValues() : [];
}

function requireDemoSheet_(book, name) {
  const sheet = book.getSheetByName(name);
  const header = HEADERS[name];
  if (!sheet || sheet.getRange(1, 1, 1, header.length).getValues()[0]
    .some((value, index) => value !== header[index])) {
    throw new Error('Missing or unexpected headers in ' + name + '. Check Setup Demo Sheets.');
  }
  return sheet;
}

function withDocumentLock_(work) {
  const lock = LockService.getDocumentLock();
  lock.waitLock(5000);
  try {
    return work();
  } finally {
    try {
      SpreadsheetApp.flush();
    } finally {
      lock.releaseLock();
    }
  }
}
