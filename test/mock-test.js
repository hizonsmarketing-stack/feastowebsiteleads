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
assert.deepStrictEqual(grid[0], [
  'source', 'sub-source', 'received at', 'client name', 'phone', 'email',
  'event type', 'event date', 'event venue', 'guests', 'budget', 'additional message',
]);

// 1. sub-source in the JSON body; source defaults to Feasto; timestamp lands in "received at"
assert.ok(post(JSON.stringify({ name: 'A', email: 'a@x.com', phone: '+1555', 'sub-source': 'website-instaquote' })).ok);
assert.strictEqual(row(1).source, 'Feasto');
assert.strictEqual(row(1)['sub-source'], 'website-instaquote');
assert.strictEqual(row(1)['received at'], '2026-12-03 10:00:00');
assert.strictEqual(row(1)['client name'], 'A'); // "name" goes into "client name"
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

// 5. Facebook-style field list: full_name goes into "client name"
post(JSON.stringify({ field_data: [{ name: 'full_name', values: ['C'] }, { name: 'email', values: ['c@x.com'] }] }));
assert.strictEqual(row(5)['client name'], 'C');

// 6. Exact column names, sent as a website form would
post('x', 'application/x-www-form-urlencoded', {
  'client name': 'F', phone: '555', email: 'f@x.com', 'event type': 'Wedding', 'event date': '2027-06-12',
  'event venue': 'Grand Ballroom', guests: '150', budget: '$10,000', 'additional message': 'Hi',
  'sub-source': 'website-instaquote',
});
assert.deepStrictEqual(grid[6], ['Feasto', 'website-instaquote', '2026-12-03 10:00:00', 'F', '555', 'f@x.com',
  'Wedding', '2027-06-12', 'Grand Ballroom', '150', '$10,000', 'Hi']);

// 7. Alternate names map to the right columns, in any spelling
post(JSON.stringify({
  'Full Name': 'G', mobile: '777', email_address: 'g@x.com', eventType: 'Corporate', date: '2027-01-01',
  venue: 'Hotel X', guest_count: 80, 'Estimated Budget': '5000', message: 'Need a quote', page_url: 'https://site',
}));
const g = row(7);
assert.deepStrictEqual(
  [g['client name'], g.phone, g.email, g['event type'], g['event date'], g['event venue'], g.guests, g.budget, g['additional message']],
  ['G', '777', 'g@x.com', 'Corporate', '2027-01-01', 'Hotel X', 80, '5000', 'Need a quote']);
assert.strictEqual(g.page_url, 'https://site'); // unknown fields still get their own column

// The 12 columns were never duplicated by spelling variants; only page_url was added
assert.strictEqual(grid[0].length, 13);
assert.strictEqual(grid[0][12], 'page_url');

// If a lead sends both "name" and "client name", "client name" wins its column
post(JSON.stringify({ name: 'nick', 'client name': 'H Real', email: 'h@x.com' }));
assert.strictEqual(row(8)['client name'], 'H Real');

// 8. Wrong token is rejected
assert.strictEqual(JSON.parse(doPost({ parameter: { token: 'bad' }, postData: {} }).getContent()).error, 'unauthorized');

grid = [[]]; setup(); testWebhook();
assert.deepStrictEqual(grid[1].slice(0, 12), ['Feasto', 'website-instaquote', '2026-12-03 10:00:00', 'Test Lead', "'+15551234567",
  'test@example.com', 'Wedding', '2027-06-12', 'Grand Ballroom', 150, '$10,000', 'This is a test lead from testWebhook.']);
assert.strictEqual(grid[0].length, 12);

console.table(grid);
console.log('All tests passed');
