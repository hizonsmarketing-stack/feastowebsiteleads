// Mocked test of Code.gs. Run with: node test/mock-test.js
const fs = require('fs');
const path = require('path');
const assert = require('assert');

let grid = [[]];
const sheet = {
  getName: () => 'Leads',
  getLastColumn: () => grid[0].length,
  getLastRow: () => (grid[0].length ? grid.length : 0),
  getRange: (r, c, nr, nc) => ({
    getValues: () => {
      const o = [];
      for (let i = 0; i < nr; i++) {
        o.push([]);
        for (let j = 0; j < nc; j++) o[i].push((grid[r - 1 + i] || [])[c - 1 + j] ?? '');
      }
      return o;
    },
    setValues: (v) => {
      v.forEach((row, i) => {
        grid[r - 1 + i] = grid[r - 1 + i] || [];
        row.forEach((x, j) => (grid[r - 1 + i][c - 1 + j] = x));
      });
      return { setFontWeight: () => {} };
    },
  }),
  setFrozenRows: () => {},
};
global.SpreadsheetApp = { getActiveSpreadsheet: () => ({ getSheetByName: () => sheet, getUrl: () => 'u' }) };
global.Session = { getScriptTimeZone: () => 'UTC' };
global.LockService = { getScriptLock: () => ({ waitLock() {}, releaseLock() {} }) };
global.Utilities = { formatDate: () => '2026-12-03 10:00:00' };
global.ContentService = {
  MimeType: { JSON: 1 },
  createTextOutput: (s) => ({ setMimeType() { return { getContent: () => s }; } }),
};

eval(
  fs.readFileSync(path.join(__dirname, '..', 'Code.gs'), 'utf8').replace(/^const /gm, 'var ') +
    ';CONFIG.DEDUPE_FIELD="email";'
);

const T = { token: CONFIG.SECRET };
function post(body, type = 'application/json', params = {}) {
  const all = { ...T, ...params };
  const res = doPost({
    parameter: all,
    parameters: Object.fromEntries(Object.entries(all).map(([k, v]) => [k, [v]])),
    postData: { type, contents: body },
  });
  return JSON.parse(res.getContent());
}
const row = (n) => Object.fromEntries(grid[0].map((h, i) => [h, grid[n][i]]));

setup();
assert.deepStrictEqual(grid[0], ['Received At', 'source', 'sub-source', 'name', 'email', 'phone', 'event type', 'message']);

// 1. sub-source in the JSON body; source defaults to Feasto
assert.ok(post(JSON.stringify({ name: 'A', email: 'a@x.com', phone: '+1555', 'sub-source': 'website-instaquote' })).ok);
assert.strictEqual(row(1).source, 'Feasto');
assert.strictEqual(row(1)['sub-source'], 'website-instaquote');
assert.strictEqual(row(1).phone, "'+1555"); // stored as text, shows as +1555

// 2. sub-source in the webhook URL, spelled sub_source; batch with a duplicate
let r = post(JSON.stringify([{ name: 'B', email: 'b@x.com' }, { name: 'A2', email: 'A@x.com' }]),
  'application/json', { sub_source: 'website-general inquiry' });
assert.deepStrictEqual([r.added, r.skipped_duplicates], [1, 1]);
assert.strictEqual(row(2)['sub-source'], 'website-general inquiry');
assert.strictEqual(row(2).source, 'Feasto');

// 3. Form post with "Sub Source" spelling lands in the same column
post('x', 'application/x-www-form-urlencoded', { name: 'D', email: 'd@x.com', 'Sub Source': 'website-instaquote' });
assert.strictEqual(row(3)['sub-source'], 'website-instaquote');

// 4. A lead that sends its own source keeps it; no sub-source leaves the cell blank
post(JSON.stringify({ name: 'E', email: 'e@x.com', source: 'Referral' }));
assert.strictEqual(row(4).source, 'Referral');
assert.strictEqual(row(4)['sub-source'], '');

// 5. Facebook-style field list and nested fields still work
post(JSON.stringify({ field_data: [{ name: 'full_name', values: ['C'] }, { name: 'email', values: ['c@x.com'] }], utm: { source: 'fb' } }));
assert.strictEqual(row(5).full_name, 'C');
assert.strictEqual(row(5)['utm.source'], 'fb');

// 6. No new columns were created for the sub-source spelling variants
assert.strictEqual(grid[0].filter((h) => norm_(h) === 'subsource').length, 1);

// 7. Event type: every spelling lands in the one "event type" column
post(JSON.stringify({ name: 'F', email: 'f@x.com', eventType: 'Wedding' }));
post(JSON.stringify({ name: 'G', email: 'g@x.com', event_type: 'Corporate' }));
post('x', 'application/x-www-form-urlencoded', { name: 'H', email: 'h@x.com', 'Event-Type': 'Birthday' });
assert.deepStrictEqual([row(6), row(7), row(8)].map((r) => r['event type']), ['Wedding', 'Corporate', 'Birthday']);
assert.strictEqual(grid[0].filter((h) => norm_(h) === 'eventtype').length, 1);

// 8. Wrong token is rejected
assert.strictEqual(JSON.parse(doPost({ parameter: { token: 'bad' }, postData: {} }).getContent()).error, 'unauthorized');

console.table(grid);
console.log('All tests passed');
