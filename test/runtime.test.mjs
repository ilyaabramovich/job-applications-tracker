// Runs the compiled dist/ files in one shared scope, as Apps Script does, with fake Google services.
import assert from 'node:assert/strict';
import { readFileSync, readdirSync } from 'node:fs';
import { test } from 'node:test';
import vm from 'node:vm';

const DIST = new URL('../dist/', import.meta.url);

function load(props = {}, messagesPerThread = (message) => [message]) {
  const queries = [];
  const logs = [];
  const message = {
    getSubject: () => 'Thanks for applying',
    getFrom: () => 'jobs@acme.com',
    getPlainBody: () => '',
    getDate: () => new Date('2026-12-01T10:00:00Z'),
  };
  const thread = {
    getId: () => 't1',
    getPermalink: () => 'https://example.com',
    getLastMessageDate: () => message.getDate(),
  };
  const sheet = { getLastRow: () => 1, getRange: () => ({ setValues() {} }) };
  const context = vm.createContext({
    Date,
    console: {
      log: (text) => logs.push(text),
      warn: (text) => logs.push(`WARN: ${text}`),
      error: (text) => logs.push(`ERROR: ${text}`),
    },
    GmailApp: {
      search: (query) => (queries.push(query), [thread]),
      getMessagesForThreads: (threads) => threads.map(() => messagesPerThread(message)),
    },
    SpreadsheetApp: {
      getActiveSpreadsheet: () => ({ getSheetByName: () => sheet, getSpreadsheetTimeZone: () => 'Asia/Tokyo' }),
    },
    // Only the "yyyy-MM-dd'T'HH:mm:ss" pattern the script uses.
    Utilities: {
      formatDate: (date, timeZone) => {
        assert.equal(timeZone, 'Etc/UTC');
        return date.toISOString().slice(0, 19);
      },
      parseDate: (text, timeZone) => {
        const asUtc = Date.parse(`${text}Z`);
        const zoned = new Date(asUtc).toLocaleString('sv-SE', { timeZone }).replace(' ', 'T');
        return new Date(asUtc - (Date.parse(`${zoned}Z`) - asUtc));
      },
    },
    LockService: { getScriptLock: () => ({ tryLock: () => true, releaseLock() {} }) },
    PropertiesService: {
      getScriptProperties: () => ({
        getProperty: (key) => props[key] ?? null,
        setProperty: (key, value) => (props[key] = value),
      }),
    },
  });
  for (const file of readdirSync(DIST).filter((f) => f.endsWith('.js')).sort()) {
    vm.runInContext(readFileSync(new URL(file, DIST), 'utf8'), context, { filename: file });
  }
  return { context, props, queries, logs };
}

const warnings = (logs) => logs.filter((text) => text.startsWith('WARN'));

for (const bad of ['2026-12-01T00:00:00Z', 'Infinity', '-5']) {
  test(`malformed Last sync time "${bad}" recovers after one full read`, () => {
    const { context, props, queries, logs } = load({ LAST_SYNC_MS: bad });
    context.main();
    context.main();
    assert.equal(props.LAST_SYNC_MS, String(Date.parse('2026-12-01T10:00:00Z')));
    assert.equal(queries[0], 'label:Job-Applications');
    assert.match(queries[1], / after:\d+$/);
    assert.equal(warnings(logs).length, 1);
  });
}

test('LABEL_NAME picks the label; blank falls back to Job-Applications; spaces become dashes', () => {
  for (const [value, query] of [
    [undefined, 'label:Job-Applications'],
    ['  ', 'label:Job-Applications'],
    [' My Job Search ', 'label:My-Job-Search'],
  ]) {
    const { context, queries } = load(value === undefined ? {} : { LABEL_NAME: value });
    context.main();
    assert.equal(queries[0], query);
  }
});

test('header text comes from column names', () => {
  const { toHeaderText } = load().context;
  assert.equal(toHeaderText('THREAD_ID'), 'Thread ID');
  assert.equal(toHeaderText('FIRST_DATE'), 'First Date');
  assert.equal(toHeaderText('STATUS'), 'Status');
});

test('missing Last sync time reads everything without a warning', () => {
  const { context, queries, logs } = load();
  context.main();
  assert.deepEqual(queries, ['label:Job-Applications']);
  assert.equal(warnings(logs).length, 0);
});

test("date cells: serial numbers are read in the spreadsheet's time zone, other values are unchanged", () => {
  const { toCellDate } = load().context;
  // 45000 is 2023-03-15 in Sheets; .5 is noon, in Tokyo (UTC+9).
  assert.equal(toCellDate(45000.5).toISOString(), '2023-03-15T03:00:00.000Z');
  const date = new Date();
  assert.equal(toCellDate(date), date);
  assert.equal(toCellDate(''), '');
  assert.equal(toCellDate('2026-12-01'), '2026-12-01');
});

test('count cells: numbers and numeric text are kept, anything else is 0 with a warning', () => {
  const { context, logs } = load();
  assert.equal(context.toCellNumber(5), 5);
  assert.equal(context.toCellNumber('5'), 5);
  assert.equal(context.toCellNumber(''), 0);
  assert.equal(warnings(logs).length, 0);
  assert.equal(context.toCellNumber('5 msgs'), 0);
  assert.equal(context.toCellNumber(new Date()), 0);
  assert.equal(warnings(logs).length, 2);
});

test('unknown Status falls back to Applied with a warning; blank falls back silently', () => {
  const { context, logs } = load();
  assert.equal(context.parseApplicationStatus('Offer'), 'Offer');
  assert.equal(context.parseApplicationStatus(''), 'Applied');
  assert.equal(context.parseApplicationStatus(undefined), 'Applied');
  assert.equal(warnings(logs).length, 0);
  assert.equal(context.parseApplicationStatus('Ghosted'), 'Applied');
  assert.match(warnings(logs)[0], /Ghosted/);
});

test('a thread Gmail returns no message list for is skipped with a warning', () => {
  const { context, logs } = load({}, () => undefined);
  context.main();
  assert.match(warnings(logs)[0], /t1 has no messages/);
});

test('row indices are grouped into contiguous ranges', () => {
  const group = (indices) => JSON.stringify(load().context.groupContiguousRanges(indices));
  assert.equal(group([]), '[]');
  assert.equal(group([4]), '[[4,4]]');
  assert.equal(group([7, 2, 0, 1, 2, 8, 10]), '[[0,2],[7,8],[10,10]]');
});
