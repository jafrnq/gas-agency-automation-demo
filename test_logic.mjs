import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {readFileSync} from 'node:fs';
import {createContext, runInContext} from 'node:vm';

const sheets = new Map();
const receipts = new Map();
const responses = [];
const requests = [];
const delays = [];
const previews = [];
const emails = [];
let locked = false;
let serial = 0;
let now = '2026-03-08T04:30:00Z';

class DemoDate extends Date {
  constructor(...args) {
    super(...(args.length ? args : [now]));
  }
}

class Sheet {
  rows = [];

  getLastRow() {
    return this.rows.length;
  }

  getRange(row, column, height = 1, width = 1) {
    return {
      getValues: () => Array.from({length: height}, (_, r) =>
        Array.from({length: width}, (_, c) => this.rows[row + r - 1]?.[column + c - 1] ?? '')
      ),
      setValues: values => values.forEach((record, r) =>
        record.forEach((value, c) => {
          this.rows[row + r - 1] ??= [];
          this.rows[row + r - 1][column + c - 1] = value;
        })
      ),
      setValue: value => this.getRange(row, column).setValues([[value]]),
    };
  }

  appendRow(row) {
    this.rows.push([...row]);
  }

  setFrozenRows() {}
}

const book = {
  getSheetByName: name => sheets.get(name),
  insertSheet: name => {
    const sheet = new Sheet();
    sheets.set(name, sheet);
    return sheet;
  },
  getId: () => 'test-book',
  getSpreadsheetTimeZone: () => 'America/New_York',
  toast: () => {},
};

const context = createContext({
  Date: DemoDate,
  SpreadsheetApp: {getActiveSpreadsheet: () => book, flush: () => assert.ok(locked)},
  LockService: {
    getDocumentLock: () => ({
      waitLock: () => {
        assert.equal(locked, false);
        locked = true;
      },
      releaseLock: () => {
        assert.ok(locked);
        locked = false;
      },
    }),
  },
  PropertiesService: {
    getDocumentProperties: () => ({
      getProperty: key => receipts.get(key),
      setProperty: (key, value) => receipts.set(key, value),
      deleteProperty: key => receipts.delete(key),
    }),
  },
  Utilities: {
    getUuid: () => 'lead-' + ++serial,
    DigestAlgorithm: {SHA_256: 'sha256'},
    computeDigest: (algorithm, text) => createHash(algorithm).update(text).digest(),
    base64EncodeWebSafe: bytes => Buffer.from(bytes).toString('base64url'),
    sleep: ms => delays.push(ms),
    formatDate: (date, timeZone, format) => {
      assert.equal(format, 'yyyy-MM-dd');
      const parts = new Intl.DateTimeFormat('en-US', {
        timeZone, year: 'numeric', month: '2-digit', day: '2-digit',
      }).formatToParts(date);
      const fields = Object.fromEntries(parts.map(({type, value}) => [type, value]));
      return [fields.year, fields.month, fields.day].join('-');
    },
  },
  UrlFetchApp: {
    fetch: (url, options) => {
      assert.ok(locked);
      requests.push({url, options});
      assert.ok(responses.length, 'Unexpected webhook request');
      const code = responses.shift();
      return {getResponseCode: () => code};
    },
  },
  Logger: {log: value => previews.push(value)},
  GmailApp: {sendEmail: (...args) => emails.push(args)},
});

runInContext(readFileSync(new URL('./Code.gs', import.meta.url), 'utf8'), context);
const run = name => runInContext(name + '()', context);
const setConfig = (row, value) => sheets.get('Config').getRange(row, 2).setValue(value);

run('setupDemoSheets');
run('setupDemoSheets');
assert.deepEqual([...sheets.keys()], ['Intake', 'Processed', 'Webhook_Log', 'Config']);
assert.equal(sheets.get('Intake').getLastRow(), 4);
setConfig(2, 'https://example.test/leads');

responses.push(500, 200);
run('processNewLeads');
const intake = sheets.get('Intake');
const processed = sheets.get('Processed');
const log = sheets.get('Webhook_Log');
assert.deepEqual(intake.rows.slice(1).map(row => row[5]), ['Processed', 'Duplicate skipped', 'Invalid']);
assert.equal(processed.getLastRow(), 2);
assert.deepEqual(delays, [500]);
assert.equal(requests.length, 2);
const key = requests[0].options.headers['Idempotency-Key'];
assert.match(key, /^agency-v1-/);
assert.equal(requests[1].options.headers['Idempotency-Key'], key);
assert.equal(processed.rows[1][3], key);
assert.deepEqual(JSON.parse(requests[0].options.payload), {
  name: 'Sample Lead', email: 'lead@example.com', source: 'Portfolio form', idempotencyKey: key,
});
assert.deepEqual(log.rows[1].slice(2), ['Processed', 200, 2, '']);
assert.match(log.rows[3][5], /valid email is required/);
assert.match(runInContext("validateLead_({name:'', email:'ok@example.com', source:''})", context),
  /name is required, source is required/);
assert.equal(receipts.size, 0);
console.log('PASS setup, validation, normalized deduplication, and 500 → 200 retry');

now = '2026-03-09T03:15:00Z';
intake.appendRow(['New Lead', 'new@example.com', 'Portfolio form']);
responses.push(500, 500, 500);
run('processNewLeads');
assert.deepEqual(delays, [500, 500, 1000]);
assert.equal(requests.length, 5);
assert.deepEqual(log.rows.at(-1).slice(2), ['Webhook failed', 500, 3, 'Webhook returned HTTP 500']);
assert.equal(intake.rows.at(-1)[5], 'Webhook failed');
assert.equal(processed.getLastRow(), 2);
const failedKey = requests.at(-1).options.headers['Idempotency-Key'];
responses.push(204);
run('processNewLeads');
assert.equal(requests.at(-1).options.headers['Idempotency-Key'], failedKey);
assert.equal(intake.rows.at(-1)[5], 'Processed');
assert.equal(processed.getLastRow(), 3);
console.log('PASS persistent failure logging and recovery with the same key');

intake.appendRow(['Later Duplicate', ' Lead@Example.com ', 'Portfolio form']);
run('processNewLeads');
assert.equal(requests.length, 6);
assert.equal(intake.rows.at(-1)[5], 'Duplicate skipped');

const preview = run('sendDailySummary');
assert.match(preview.body, /2026-03-07.*New: 3, Processed: 1, Duplicates skipped: 1, Webhook failures: 0/);
assert.match(preview.body, /2026-03-08.*New: 2, Processed: 1, Duplicates skipped: 1, Webhook failures: 1/);
assert.doesNotMatch(preview.body, /2026-03-09.*New: 2/);
assert.equal(emails.length, 0);
assert.deepEqual(previews, [preview.body]);

// Advancing the local day exposes March 8 as yesterday across the DST change.
now = '2026-03-09T13:00:00Z';
setConfig(3, 'digest@example.com');
setConfig(4, false);
run('sendDailySummary');
assert.equal(emails.length, 1);
const [recipient, subject, body, options] = emails[0];
assert.equal(recipient, 'digest@example.com');
assert.equal(subject, 'Agency Ops lead summary');
assert.match(body, /2026-03-08.*New: 2, Processed: 1, Duplicates skipped: 1, Webhook failures: 1/);
assert.match(body, /2026-03-09.*New: 0, Processed: 0, Duplicates skipped: 0, Webhook failures: 0/);
assert.match(options.htmlBody, /<th>2026-03-08<\/th><td>2<\/td><td>1<\/td><td>1<\/td><td>1<\/td>/);
console.log('PASS daily summary counts, dry-run preview, and HTML/text email');

intake.appendRow(['Interrupted Lead', 'interrupted@example.com', 'Portfolio form']);
responses.push(429, 200);
const appendProcessed = processed.appendRow;
processed.appendRow = () => {
  throw new Error('Simulated sheet write failure');
};
assert.throws(() => run('processNewLeads'), /Simulated sheet write failure/);
assert.equal(locked, false);
assert.equal(receipts.size, 1);
assert.equal(delays.at(-1), 500);
assert.equal(requests.length, 8);
processed.appendRow = appendProcessed;
run('processNewLeads');
assert.equal(receipts.size, 0);
assert.equal(requests.length, 8);
assert.equal(intake.rows.at(-1)[5], 'Processed');
assert.deepEqual(log.rows.at(-1).slice(2), ['Processed', 200, 2, '']);
console.log('PASS 429 retry and interrupted sheet write recovery');
console.log('All assertions passed.');
