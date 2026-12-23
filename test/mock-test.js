// Mocked test of Code.gs. Run with: node test/mock-test.js
const fs = require('fs');
const path = require('path');
const assert = require('assert');

// Minimal fake of the SpreadsheetApp pieces Code.gs uses, with separate tabs.
const sheets = {};
function makeSheet(name) {
  const sh = { name, grid: [[]] };
  const chain = new Proxy({}, { get: () => () => chain }); // formatting calls are no-ops
  const api = {
    getName: () => name,
    getLastColumn: () => sh.grid[0].length,
    getLastRow: () => (sh.grid[0].length ? sh.grid.length : 0),
    getRange: (r, c, nr = 1, nc = 1) => new Proxy({
      getValues: () => {
        const o = [];
        for (let i = 0; i < nr; i++) {
          o.push([]);
          for (let j = 0; j < nc; j++) o[i].push((sh.grid[r - 1 + i] || [])[c - 1 + j] ?? '');
        }
        return o;
      },
      setValues: (v) => {
        v.forEach((row, i) => {
          sh.grid[r - 1 + i] = sh.grid[r - 1 + i] || [];
          row.forEach((x, j) => (sh.grid[r - 1 + i][c - 1 + j] = x));
        });
        return chain;
      },
    }, { get: (t, k) => t[k] || (() => chain) }),
  };
  sh.api = new Proxy(api, { get: (t, k) => t[k] || (() => chain) });
  sheets[name] = sh;
  return sh.api;
}
const ss = {
  getSheetByName: (n) => (sheets[n] ? sheets[n].api : null),
  insertSheet: (n) => makeSheet(n),
  getUrl: () => 'u',
};
global.SpreadsheetApp = { getActiveSpreadsheet: () => ss, CopyPasteType: { PASTE_FORMAT: 'format' } };
const props = {};
global.PropertiesService = {
  getScriptProperties: () => ({ getProperty: (k) => props[k] ?? null, setProperty: (k, v) => (props[k] = v) }),
};
// "grid" is the Leads tab; "settings" is the Settings tab
Object.defineProperty(global, 'grid', { get: () => (sheets.Leads ? sheets.Leads.grid : [[]]) });
Object.defineProperty(global, 'settingsGrid', { get: () => sheets.Settings.grid });
const resetSheets = () => {
  Object.keys(sheets).forEach((k) => delete sheets[k]);
  Object.keys(props).forEach((k) => delete props[k]);
};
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
  'event type', 'event date', 'event venue', 'guests', 'budget', 'additional message', 'assigned to',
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
  'Wedding', '2027-06-12', 'Grand Ballroom', '150', '$10,000', 'Hi', 'Sherilyn']);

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
assert.strictEqual(grid[0].length, 14);
assert.strictEqual(grid[0][13], 'page_url');

// If a lead sends both "name" and "client name", "client name" wins its column
post(JSON.stringify({ name: 'nick', 'client name': 'H Real', email: 'h@x.com' }));
assert.strictEqual(row(8)['client name'], 'H Real');

// 8. Wrong token is rejected
assert.strictEqual(JSON.parse(doPost({ parameter: { token: 'bad' }, postData: {} }).getContent()).error, 'unauthorized');

// ---- Settings tab
resetSheets(); setup();
assert.deepStrictEqual(settingsGrid.slice(0, 4).map((r) => r.slice(0, 3)), [
  ['form sends', 'source', 'sub-source'],
  ['(default)', 'Feasto', ''],
  ['website-general inquiry', 'Feasto', 'website-general inquiry'],
  ['website-instaquote', 'Feasto', 'website-instaquote'],
]);
const setCell = (r, c, v) => (settingsGrid[r][c] = v);
const last = () => row(grid.length - 1);

// Rename the sub-source and source for InstaQuote in the Settings tab; the Wix URL stays the same
setCell(3, 1, 'Feasto Catering'); setCell(3, 2, 'Website - InstaQuote');
post(JSON.stringify({ name: 'S1', email: 's1@x.com' }), 'application/json', { sub_source: 'website-instaquote' });
assert.deepStrictEqual([last().source, last()['sub-source']], ['Feasto Catering', 'Website - InstaQuote']);

// Matching the "form sends" value ignores capitals, spaces and dashes
post(JSON.stringify({ name: 'S2', email: 's2@x.com', 'sub-source': 'Website InstaQuote' }));
assert.strictEqual(last()['sub-source'], 'Website - InstaQuote');

// Changing the (default) source applies to forms with a blank source and to unmatched forms
setCell(1, 1, 'Feasto HQ'); setCell(2, 1, '');
post(JSON.stringify({ name: 'S3', email: 's3@x.com' }), 'application/json', { sub_source: 'website-general inquiry' });
assert.deepStrictEqual([last().source, last()['sub-source']], ['Feasto HQ', 'website-general inquiry']);
post(JSON.stringify({ name: 'S4', email: 's4@x.com' }), 'application/json', { sub_source: 'popup' });
assert.deepStrictEqual([last().source, last()['sub-source']], ['Feasto HQ', 'popup']); // unknown form: kept as sent

// Blank sub-source in Settings keeps what the form sent; (default) sub-source fills leads that send none
setCell(2, 2, '');
post(JSON.stringify({ name: 'S5', email: 's5@x.com' }), 'application/json', { sub_source: 'website-general inquiry' });
assert.strictEqual(last()['sub-source'], 'website-general inquiry');
setCell(1, 2, 'website-unknown');
post(JSON.stringify({ name: 'S6', email: 's6@x.com' }));
assert.strictEqual(last()['sub-source'], 'website-unknown');

// A new form added as a row in Settings
settingsGrid.push(['popup', 'Feasto', 'website-popup']);
post(JSON.stringify({ name: 'S7', email: 's7@x.com' }), 'application/json', { sub_source: 'popup' });
assert.deepStrictEqual([last().source, last()['sub-source']], ['Feasto', 'website-popup']);

// A source the lead sends itself still wins
post(JSON.stringify({ name: 'S8', email: 's8@x.com', source: 'Referral' }), 'application/json', { sub_source: 'popup' });
assert.strictEqual(last().source, 'Referral');

// setup() again never overwrites the edited Settings tab
setup();
assert.strictEqual(settingsGrid[3][2], 'Website - InstaQuote');

// No Settings tab at all: falls back to CONFIG
delete sheets.Settings;
post(JSON.stringify({ name: 'S9', email: 's9@x.com' }), 'application/json', { sub_source: 'website-instaquote' });
assert.deepStrictEqual([last().source, last()['sub-source']], ['Feasto', 'website-instaquote']);

// ---- Round robin and salesperson tabs
resetSheets(); setup();
const tab = (name) => sheets[name].grid;
const tabRows = (name) => tab(name).slice(1).map((r) => Object.fromEntries(tab(name)[0].map((h, i) => [h, r[i]])));
const assigned = () => grid.slice(1).map((r) => r[grid[0].indexOf('assigned to')]);

// setup() creates the salesperson list in Settings (G:H) and a tab per person with the Leads headers
assert.deepStrictEqual(settingsGrid.slice(0, 3).map((r) => r.slice(6, 8)),
  [['salesperson', 'active'], ['Gillian', true], ['Sherilyn', true]]);
assert.deepStrictEqual(tab('Gillian')[0], grid[0]);
assert.deepStrictEqual(tab('Sherilyn')[0], grid[0]);

// Leads alternate, and each copy lands in that person's tab
for (const n of ['R1', 'R2', 'R3', 'R4']) post(JSON.stringify({ name: n, email: n + '@x.com' }));
assert.deepStrictEqual(assigned(), ['Gillian', 'Sherilyn', 'Gillian', 'Sherilyn']);
assert.deepStrictEqual(tabRows('Gillian').map((r) => r['client name']), ['R1', 'R3']);
assert.deepStrictEqual(tabRows('Sherilyn').map((r) => r['client name']), ['R2', 'R4']);
assert.strictEqual(tabRows('Gillian')[0].source, 'Feasto');
assert.strictEqual(tabRows('Gillian')[0]['received at'], '2026-12-03 10:00:00');

// A skipped duplicate doesn't take a turn; a batch keeps rotating
r = post(JSON.stringify([{ name: 'dup', email: 'R1@x.com' }, { name: 'R5', email: 'r5@x.com' }, { name: 'R6', email: 'r6@x.com' }]));
assert.deepStrictEqual([r.added, r.skipped_duplicates, r.assigned_to], [2, 1, ['Gillian', 'Sherilyn']]);

// Untick Sherilyn: everything goes to Gillian
settingsGrid[2][7] = false;
post(JSON.stringify({ name: 'R7', email: 'r7@x.com' }));
post(JSON.stringify({ name: 'R8', email: 'r8@x.com' }));
assert.deepStrictEqual(assigned().slice(-2), ['Gillian', 'Gillian']);

// Re-tick Sherilyn and add a third person; their tab is created with their first lead, in the Leads header style
settingsGrid[2][7] = true;
settingsGrid[3] = settingsGrid[3] || [];
settingsGrid[3][6] = 'Mia'; settingsGrid[3][7] = true;
for (const n of ['R9', 'R10', 'R11']) post(JSON.stringify({ name: n, email: n + '@x.com' }));
assert.deepStrictEqual(assigned().slice(-3), ['Sherilyn', 'Mia', 'Gillian']);
assert.deepStrictEqual(tabRows('Mia').map((r) => r['client name']), ['R10']);
assert.deepStrictEqual(tab('Mia')[0], grid[0]);

// "no" also pauses someone; nobody active leaves "assigned to" blank and writes to no salesperson tab
settingsGrid[1][7] = 'no'; settingsGrid[2][7] = false; settingsGrid[3][7] = false;
const before = tab('Gillian').length;
r = post(JSON.stringify({ name: 'R12', email: 'r12@x.com' }));
assert.deepStrictEqual(r.assigned_to, ['']);
assert.strictEqual(assigned().slice(-1)[0], '');
assert.strictEqual(tab('Gillian').length, before);
settingsGrid[1][7] = true; settingsGrid[2][7] = true;

// A salesperson tab with its columns moved still gets the right values
const gTab = tab('Gillian');
gTab.forEach((row) => { const t = row[3]; row[3] = row[5]; row[5] = t; }); // swap client name and email
post(JSON.stringify({ name: 'R13', email: 'r13@x.com' }));
post(JSON.stringify({ name: 'R14', email: 'r14@x.com' }));
const gl = tabRows('Gillian').slice(-1)[0];
assert.ok(['R13', 'R14'].includes(gl['client name']) && gl.email === gl['client name'].toLowerCase() + '@x.com');

// Running setup() again keeps the edited list
setup();
assert.strictEqual(settingsGrid[3][6], 'Mia');

// An older Settings tab without the salesperson list gets one from setup()
resetSheets(); setup();
settingsGrid.forEach((row) => row.splice(6));
setup();
assert.deepStrictEqual(settingsGrid.slice(0, 3).map((r) => r.slice(6, 8)),
  [['salesperson', 'active'], ['Gillian', true], ['Sherilyn', true]]);

// ---- assignExistingLeads: old leads with no one assigned
resetSheets();
// An older Leads tab: no "assigned to" column yet, a blank gap row, and capitalised headers
makeSheet('Leads');
sheets.Leads.grid = [
  ['source', 'sub-source', 'received at', 'client name', 'phone', 'email'],
  ['Feasto', 'website-instaquote', '2026-12-01 09:00:00', 'Old1', '+15550001', 'o1@x.com'],
  ['', '', '', '', '', ''],
  ['Feasto', 'website-general inquiry', '2026-12-02 09:00:00', 'Old2', '', 'o2@x.com'],
  ['Feasto', 'website-instaquote', '2026-12-03 09:00:00', 'Old3', '', 'o3@x.com'],
];
setup();
assignExistingLeads();
const leadsCol = (h) => grid.slice(1).map((r) => r[grid[0].indexOf(h)]);
assert.strictEqual(grid[0][6], 'assigned to');
assert.deepStrictEqual(leadsCol('assigned to'), ['Gillian', '', 'Sherilyn', 'Gillian']);
assert.deepStrictEqual(tabRows('Gillian').map((r) => [r['client name'], r['received at']]),
  [['Old1', '2026-12-01 09:00:00'], ['Old3', '2026-12-03 09:00:00']]); // original times kept
assert.deepStrictEqual(tabRows('Sherilyn').map((r) => [r['client name'], r['sub-source']]), [['Old2', 'website-general inquiry']]);
assert.strictEqual(tabRows('Gillian')[0].phone, "'+15550001"); // phone kept as text

// The rotation carries on for new leads, and running it again changes nothing
post(JSON.stringify({ name: 'New1', email: 'n1@x.com' }));
assert.strictEqual(leadsCol('assigned to').slice(-1)[0], 'Sherilyn');
const counts = () => [tab('Gillian').length, tab('Sherilyn').length];
const c1 = counts();
assignExistingLeads();
assert.deepStrictEqual(counts(), c1);

// A partly assigned sheet: only the blank ones are dealt out; "Assigned To" in capitals is found
resetSheets();
makeSheet('Leads');
sheets.Leads.grid = [
  ['received at', 'client name', 'email', 'Assigned To'],
  ['2026-12-01 09:00:00', 'P1', 'p1@x.com', 'Sherilyn'],
  ['2026-12-02 09:00:00', 'P2', 'p2@x.com', ''],
];
setup();
assignExistingLeads();
assert.deepStrictEqual(grid.slice(1).map((r) => r[3]), ['Sherilyn', 'Gillian']);
assert.strictEqual(grid[0].length, 4); // no duplicate column
assert.deepStrictEqual(tabRows('Gillian').map((r) => r['client name']), ['P2']);
assert.strictEqual(tab('Sherilyn').length, 1); // P1 was already assigned: not copied again

// Nobody active: nothing is assigned
resetSheets(); makeSheet('Leads');
sheets.Leads.grid = [['client name', 'email'], ['Q1', 'q1@x.com']];
setup();
settingsGrid[1][7] = false; settingsGrid[2][7] = false;
assignExistingLeads();
assert.deepStrictEqual(grid[0], ['client name', 'email']);

resetSheets(); setup(); testWebhook();
assert.deepStrictEqual(grid[1].slice(0, 12), ['Feasto', 'website-instaquote', '2026-12-03 10:00:00', 'Test Lead', "'+15551234567",
  'test@example.com', 'Wedding', '2027-06-12', 'Grand Ballroom', 150, '$10,000', 'This is a test lead from testWebhook.']);
assert.strictEqual(grid[0].length, 13);

console.table(grid);
console.log('All tests passed');
