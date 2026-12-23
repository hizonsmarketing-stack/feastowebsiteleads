/**
 * Lead Webhook -> Google Sheet
 * ------------------------------------------------------------
 * Paste this into Extensions > Apps Script of your Google Sheet,
 * set CONFIG.SECRET, run setup() once, then Deploy > New deployment
 * > Web app (Execute as: Me, Who has access: Anyone).
 *
 * POST leads to:  <WEB_APP_URL>?token=<SECRET>
 * Accepts JSON (single object or array of leads) or form-encoded data.
 * New fields automatically become new columns.
 */

const CONFIG = {
  SHEET_NAME: 'Leads',
  SETTINGS_SHEET_NAME: 'Settings', // tab where you edit source and sub-source per form
  SECRET: 'CHANGE_ME_TO_A_LONG_RANDOM_STRING', // required: shared token
  DEDUPE_FIELD: '',   // e.g. 'email' to skip leads already in the sheet; '' = off
  NOTIFY_EMAIL: '',   // e.g. 'you@example.com' to get an email per lead; '' = off
  // Starting values for the Settings tab (setup() copies them there). After that,
  // edit the Settings tab instead. These are only used if the Settings tab is missing.
  DEFAULT_SOURCE: 'Feasto',
  SUB_SOURCES: ['website-general inquiry', 'website-instaquote'],
  // Starting salespeople for the Settings tab. Leads rotate between them (round robin),
  // and each gets a tab named after them. After setup(), edit the list in the Settings tab.
  SALESPEOPLE: ['Gillian', 'Sherilyn'],
  TIMEZONE: Session.getScriptTimeZone(),

  // Other field names a form may send for each column. Matching ignores capitals,
  // spaces, '-' and '_', so 'guest_count' and 'Guest Count' are the same.
  ALIASES: {
    'client name': ['name', 'full name', 'client', 'customer name', 'your name', 'first and last name'],
    'phone': ['phone number', 'mobile', 'mobile number', 'contact number', 'tel', 'telephone', 'cell'],
    'email': ['email address', 'e-mail', 'mail'],
    'event type': ['type of event', 'occasion', 'event'],
    'event date': ['date', 'date of event', 'event day'],
    'event venue': ['venue', 'location', 'event location', 'venue name', 'address', 'event address'],
    'guests': ['guest count', 'number of guests', 'no of guests', 'guests count', 'pax', 'headcount', 'head count', 'attendees'],
    'budget': ['estimated budget', 'budget range', 'price range'],
    'additional message': ['message', 'comments', 'comment', 'notes', 'note', 'additional info', 'additional information', 'details', 'inquiry', 'enquiry'],
  },
};

const TIMESTAMP_HEADER = 'received at';
const SOURCE_HEADER = 'source';
const SUB_SOURCE_HEADER = 'sub-source';
const SETTINGS_DEFAULT_KEY = '(default)';
const SETTINGS_HEADERS = ['form sends', 'source', 'sub-source'];
const ASSIGNED_HEADER = 'assigned to';
const TEAM_HEADERS = ['salesperson', 'active'];
const TEAM_COLUMN = 7; // the salesperson list starts in column G of the Settings tab
const ROUND_ROBIN_KEY = 'lastAssignedSalesperson';

const DEFAULT_HEADERS = [
  SOURCE_HEADER, SUB_SOURCE_HEADER, TIMESTAMP_HEADER, 'client name', 'phone', 'email',
  'event type', 'event date', 'event venue', 'guests', 'budget', 'additional message',
  ASSIGNED_HEADER,
];

/** Health check: open the URL in a browser to confirm it's live. */
function doGet() {
  return json_({ ok: true, service: 'lead-webhook', sheet: CONFIG.SHEET_NAME });
}

/** Webhook receiver. */
function doPost(e) {
  if (!e || !e.parameter || !CONFIG.SECRET || e.parameter.token !== CONFIG.SECRET) {
    return json_({ ok: false, error: 'unauthorized' });
  }

  let payload;
  try {
    payload = parseBody_(e);
  } catch (err) {
    return json_({ ok: false, error: 'invalid body: ' + err.message });
  }

  const settings = loadSettings_();
  const leads = (Array.isArray(payload) ? payload : [payload])
    .map(function (l) { return flatten_(l); })
    .filter(function (l) { return Object.keys(l).length > 0; })
    .map(canonicalize_)
    .map(function (l) { return applySource_(l, e.parameter, settings); });

  if (leads.length === 0) return json_({ ok: false, error: 'empty payload' });

  const lock = LockService.getScriptLock();
  lock.waitLock(30000); // serialize concurrent webhook hits
  try {
    const result = appendLeads_(leads);
    if (CONFIG.NOTIFY_EMAIL && result.added.length) notify_(result.added);
    return json_({
      ok: true,
      added: result.added.length,
      skipped_duplicates: result.skipped,
      assigned_to: result.added.map(function (l) { return l[findKey_(l, ASSIGNED_HEADER)] || ''; }),
    });
  } catch (err) {
    console.error(err);
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

/** Run once from the editor: creates the sheet/headers and triggers the permission prompt. */
function setup() {
  const sheet = getSheet_();
  if (sheet.getLastColumn() === 0) {
    sheet.getRange(1, 1, 1, DEFAULT_HEADERS.length).setValues([DEFAULT_HEADERS]).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  setupSettings_();
  setupTeam_();
  const team = loadTeam_();
  team.forEach(getSalesTab_);
  console.log('Ready. Sheets: ' + [sheet.getName(), CONFIG.SETTINGS_SHEET_NAME].concat(team).join(', '));
}

/** Adds the salesperson list to the Settings tab (columns G:H) if it isn't there yet. */
function setupTeam_() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.SETTINGS_SHEET_NAME);
  if (!sh || String(sh.getRange(1, TEAM_COLUMN, 1, 1).getValues()[0][0]).trim()) return;
  const people = CONFIG.SALESPEOPLE;
  sh.getRange(1, TEAM_COLUMN, 1, 2).setValues([TEAM_HEADERS]).setFontWeight('bold');
  if (people.length) {
    sh.getRange(2, TEAM_COLUMN, people.length, 1).setValues(people.map(function (p) { return [p]; }));
    const boxes = sh.getRange(2, TEAM_COLUMN + 1, people.length, 1);
    boxes.insertCheckboxes();
    boxes.setValues(people.map(function () { return [true]; }));
  }
  sh.getRange(1, TEAM_COLUMN + 3, 5, 1).setValues([
    ['Salespeople'],
    ['• New leads rotate between the checked salespeople, one at a time (round robin).'],
    ['• Each salesperson gets a tab named after them, with a copy of their leads.'],
    ['• Uncheck "active" to pause someone. Add a name (and tick its box) to add someone.'],
    ['• Run setup again after adding someone to create their tab now, or it appears with their first lead.'],
  ]);
  sh.getRange(1, TEAM_COLUMN + 3).setFontWeight('bold');
  sh.setColumnWidth(TEAM_COLUMN, 160);
}

/**
 * The active salespeople from the Settings tab, in order. A box left unticked (or "no")
 * pauses that person. Falls back to CONFIG.SALESPEOPLE if the list isn't in the Settings tab.
 */
function loadTeam_() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.SETTINGS_SHEET_NAME);
  if (!sh || !String(sh.getRange(1, TEAM_COLUMN, 1, 1).getValues()[0][0]).trim()) {
    return CONFIG.SALESPEOPLE.slice();
  }
  if (sh.getLastRow() < 2) return [];
  const team = [];
  sh.getRange(2, TEAM_COLUMN, sh.getLastRow() - 1, 2).getValues().forEach(function (r) {
    const name = String(r[0]).trim();
    const active = r[1] !== false && !/^(no|n|false|off|0)$/i.test(String(r[1]).trim());
    if (name && active) team.push(name);
  });
  return team;
}

/**
 * Gives each lead the next active salesperson in turn. The last person assigned is saved
 * in the script's properties, so the rotation carries on between leads.
 */
function assignLeads_(leads) {
  const team = loadTeam_();
  if (!team.length || !leads.length) return;
  const props = PropertiesService.getScriptProperties();
  const names = team.map(norm_);
  let last = props.getProperty(ROUND_ROBIN_KEY) || '';
  leads.forEach(function (lead) {
    const next = team[(names.indexOf(norm_(last)) + 1) % team.length];
    lead[findKey_(lead, ASSIGNED_HEADER) || ASSIGNED_HEADER] = next;
    last = next;
  });
  props.setProperty(ROUND_ROBIN_KEY, last);
}

/** The salesperson's tab, created with the Leads tab's headers and header style if missing. */
function getSalesTab_(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (sh) return sh;
  sh = ss.insertSheet(name);
  const leadsSheet = getSheet_();
  const hasHeaders = leadsSheet.getLastColumn() > 0;
  const headers = hasHeaders ? readHeaders_(leadsSheet) : DEFAULT_HEADERS.slice();
  const target = sh.getRange(1, 1, 1, headers.length);
  target.setValues([headers]).setFontWeight('bold');
  sh.setFrozenRows(1);
  if (hasHeaders) {
    leadsSheet.getRange(1, 1, 1, headers.length)
      .copyTo(target, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    for (let c = 1; c <= headers.length; c++) sh.setColumnWidth(c, leadsSheet.getColumnWidth(c));
    sh.setRowHeight(1, leadsSheet.getRowHeight(1));
  }
  return sh;
}

/** Creates the Settings tab with starting values. Never overwrites a Settings tab that exists. */
function setupSettings_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (ss.getSheetByName(CONFIG.SETTINGS_SHEET_NAME)) return;
  const sh = ss.insertSheet(CONFIG.SETTINGS_SHEET_NAME);
  const rows = [SETTINGS_HEADERS, [SETTINGS_DEFAULT_KEY, CONFIG.DEFAULT_SOURCE, '']]
    .concat(CONFIG.SUB_SOURCES.map(function (sub) { return [sub, CONFIG.DEFAULT_SOURCE, sub]; }));
  sh.getRange(1, 1, rows.length, 3).setValues(rows);
  sh.getRange(1, 1, 1, 3).setFontWeight('bold');
  sh.setFrozenRows(1);
  sh.getRange(1, 5, 7, 1).setValues([
    ['How to use this tab'],
    ['• Each row is one form. "form sends" must match the sub_source in that form\'s webhook URL.'],
    ['• "source" and "sub-source" are what get written to the Leads tab. Edit them any time.'],
    ['• Leave "sub-source" blank to save what the form sends, unchanged.'],
    ['• The (default) row is used for leads that match no row, or send no sub-source.'],
    ['• To add a form, add a row and use its "form sends" value as sub_source in the new form\'s URL.'],
    ['• Changes apply to the next lead. No need to redeploy.'],
  ]);
  sh.getRange(1, 5).setFontWeight('bold');
  sh.setColumnWidth(1, 220);
  sh.setColumnWidth(2, 140);
  sh.setColumnWidth(3, 220);
}

/**
 * Run once from the editor to share out leads that are already in the Leads tab with no
 * one assigned. Each gets the next salesperson in turn (continuing the rotation), and a
 * copy goes to that person's tab with its original "received at" time. Leads that already
 * have someone assigned are skipped, so running it again is safe.
 */
function assignExistingLeads() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000); // don't collide with leads arriving at the same moment
  try {
    const sheet = getSheet_();
    if (sheet.getLastRow() < 2 || sheet.getLastColumn() === 0) {
      console.log('No leads in the ' + sheet.getName() + ' tab.');
      return;
    }
    if (!loadTeam_().length) {
      console.log('No active salespeople in the Settings tab, so nothing was assigned.');
      return;
    }

    const headers = readHeaders_(sheet);
    let col = headers.map(norm_).indexOf(norm_(ASSIGNED_HEADER));
    if (col === -1) {
      col = headers.length;
      headers.push(ASSIGNED_HEADER);
      sheet.getRange(1, col + 1, 1, 1).setValues([[ASSIGNED_HEADER]]).setFontWeight('bold');
    }

    const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, headers.length).getValues();
    const pending = [];
    data.forEach(function (row, i) {
      const empty = row.every(function (v) { return blank_(v); });
      if (!empty && blank_(row[col])) {
        const lead = {};
        headers.forEach(function (h, j) { if (String(h).trim()) lead[h] = row[j]; });
        pending.push({ index: i, lead: lead });
      }
    });
    if (!pending.length) {
      console.log('Every lead already has someone assigned. Nothing to do.');
      return;
    }

    assignLeads_(pending.map(function (p) { return p.lead; }));

    // Fill in "assigned to" on the Leads tab
    const column = data.map(function (row) { return [row[col]]; });
    pending.forEach(function (p) { column[p.index] = [p.lead[findKey_(p.lead, ASSIGNED_HEADER)]]; });
    sheet.getRange(2, col + 1, column.length, 1).setValues(column);

    // Copy each lead to its salesperson's tab, keeping its original time
    const now = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyy-MM-dd HH:mm:ss');
    const byPerson = {};
    pending.forEach(function (p) {
      const person = p.lead[findKey_(p.lead, ASSIGNED_HEADER)];
      (byPerson[person] = byPerson[person] || []).push(p.lead);
    });
    Object.keys(byPerson).forEach(function (person) {
      writeRows_(getSalesTab_(person), byPerson[person], now, true);
    });

    console.log('Assigned ' + pending.length + ' existing lead(s): ' + Object.keys(byPerson).map(function (person) {
      return person + ' ' + byPerson[person].length;
    }).join(', ') + '.');
  } finally {
    lock.releaseLock();
  }
}

/** Run from the editor to simulate a lead without deploying. */
function testWebhook() {
  const res = doPost({
    parameter: { token: CONFIG.SECRET },
    parameters: {},
    postData: {
      type: 'application/json',
      contents: JSON.stringify({
        'sub-source': 'website-instaquote', name: 'Test Lead', phone: '+15551234567',
        email: 'test@example.com', 'event type': 'Wedding', 'event date': '2027-06-12',
        venue: 'Grand Ballroom', guests: 150, budget: '$10,000',
        message: 'This is a test lead from testWebhook.',
      }),
    },
  });
  console.log(res.getContent());
}

// ---------------------------------------------------------------- internals

/** Header/field names match ignoring case, spaces, '-' and '_' (event type = event_type = eventType). */
function norm_(name) {
  return String(name).trim().toLowerCase().replace(/[\s_-]+/g, '');
}

function findKey_(obj, name) {
  const target = norm_(name);
  const keys = Object.keys(obj || {});
  for (let i = 0; i < keys.length; i++) if (norm_(keys[i]) === target) return keys[i];
  return null;
}

/**
 * Renames alias fields to their column name (name -> client name, message -> additional message).
 * A field is only renamed when the lead doesn't also send the real column name.
 */
function canonicalize_(lead) {
  const lookup = {};
  Object.keys(CONFIG.ALIASES).forEach(function (col) {
    CONFIG.ALIASES[col].forEach(function (a) { lookup[norm_(a)] = col; });
  });
  const out = {};
  Object.keys(lead).forEach(function (k) {
    const col = lookup[norm_(k)];
    out[col && !findKey_(lead, col) && !findKey_(out, col) ? col : k] = lead[k];
  });
  return out;
}

/**
 * Reads the Settings tab: one row per form, mapping what the form sends as its
 * sub-source to the source and sub-source written to the Leads tab.
 */
function loadSettings_() {
  const settings = { defaultSource: CONFIG.DEFAULT_SOURCE, defaultSub: '', forms: {} };
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.SETTINGS_SHEET_NAME);
  if (!sh || sh.getLastRow() < 2) return settings;
  sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues().forEach(function (r) {
    const key = String(r[0]).trim();
    if (!key) return;
    const source = String(r[1]).trim();
    const sub = String(r[2]).trim();
    if (norm_(key) === norm_(SETTINGS_DEFAULT_KEY)) {
      if (source) settings.defaultSource = source;
      settings.defaultSub = sub;
    } else {
      settings.forms[norm_(key)] = { source: source, sub: sub };
    }
  });
  return settings;
}

function blank_(v) { return v === undefined || v === null || String(v).trim() === ''; }

/**
 * Sets source and sub-source on a lead using the Settings tab.
 * The form's sub-source comes from the lead data or the webhook URL (...&sub_source=...).
 * A source the lead sends itself (in its data or the URL) is kept.
 */
function applySource_(lead, urlParams, settings) {
  settings = settings || loadSettings_();
  const subKey = findKey_(lead, SUB_SOURCE_HEADER);
  const urlSubKey = findKey_(urlParams, SUB_SOURCE_HEADER);
  const incomingSub = !blank_(subKey && lead[subKey]) ? String(lead[subKey]).trim()
    : (urlSubKey && !blank_(urlParams[urlSubKey]) ? String(urlParams[urlSubKey]).trim() : '');
  const form = incomingSub ? settings.forms[norm_(incomingSub)] : null;

  const srcKey = findKey_(lead, SOURCE_HEADER);
  if (blank_(srcKey && lead[srcKey])) {
    const urlSrcKey = findKey_(urlParams, SOURCE_HEADER);
    lead[srcKey || SOURCE_HEADER] = (urlSrcKey && !blank_(urlParams[urlSrcKey]) && urlParams[urlSrcKey]) ||
      (form && form.source) || settings.defaultSource;
  }

  const sub = (form && form.sub) || incomingSub || settings.defaultSub;
  if (sub) lead[subKey || SUB_SOURCE_HEADER] = sub;
  return lead;
}

function parseBody_(e) {
  const pd = e.postData;
  const raw = pd && pd.contents ? String(pd.contents) : '';
  const type = pd && pd.type ? String(pd.type).toLowerCase() : '';
  let data;

  if (raw && (type.indexOf('json') !== -1 || /^\s*[\[{]/.test(raw))) {
    data = JSON.parse(raw);
  } else {
    // form-encoded / query-string: e.parameters holds arrays of values
    data = {};
    const params = e.parameters || {};
    Object.keys(params).forEach(function (k) {
      const v = params[k];
      data[k] = Array.isArray(v) ? v.join(', ') : v;
    });
  }

  if (data && !Array.isArray(data) && typeof data === 'object') delete data.token;
  return data;
}

/**
 * Flattens nested objects to dot keys ({utm:{source:'x'}} -> 'utm.source').
 * Also expands "field list" arrays like [{name:'email', value:'a@b.c'}] or
 * Facebook-style [{name:'email', values:['a@b.c']}] into real columns.
 */
function flatten_(obj, prefix, out) {
  out = out || {};
  if (obj === null || typeof obj !== 'object') {
    if (obj !== undefined && obj !== null && obj !== '') out[prefix || 'value'] = obj;
    return out;
  }
  Object.keys(obj).forEach(function (k) {
    const key = prefix ? prefix + '.' + k : k;
    const v = obj[k];
    if (Array.isArray(v)) {
      if (v.length && v.every(isFieldEntry_)) {
        v.forEach(function (f) {
          const val = f.values !== undefined ? f.values : f.value;
          out[String(f.name || f.label || f.key)] = Array.isArray(val) ? val.join(', ') : val;
        });
      } else if (v.every(function (x) { return x === null || typeof x !== 'object'; })) {
        out[key] = v.join(', ');
      } else {
        out[key] = JSON.stringify(v);
      }
    } else if (v !== null && typeof v === 'object') {
      flatten_(v, key, out);
    } else {
      out[key] = v;
    }
  });
  return out;
}

function isFieldEntry_(x) {
  return x && typeof x === 'object' &&
    (x.name || x.label || x.key) !== undefined &&
    (x.value !== undefined || x.values !== undefined);
}

function appendLeads_(leads) {
  const sheet = getSheet_();
  const result = dedupe_(sheet, leads);
  assignLeads_(result.fresh);

  const now = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyy-MM-dd HH:mm:ss');
  writeRows_(sheet, result.fresh, now);

  // Copy each lead to its salesperson's tab
  const byPerson = {};
  result.fresh.forEach(function (lead) {
    const person = lead[findKey_(lead, ASSIGNED_HEADER)];
    if (!person) return;
    (byPerson[person] = byPerson[person] || []).push(lead);
  });
  Object.keys(byPerson).forEach(function (person) {
    writeRows_(getSalesTab_(person), byPerson[person], now);
  });

  return { added: result.fresh, skipped: result.skipped };
}

/** Drops leads whose CONFIG.DEDUPE_FIELD value is already in the Leads tab (or earlier in the batch). */
function dedupe_(sheet, leads) {
  if (!CONFIG.DEDUPE_FIELD) return { fresh: leads, skipped: 0 };
  const seen = new Set();
  if (sheet.getLastRow() > 1 && sheet.getLastColumn() > 0) {
    const col = readHeaders_(sheet).map(norm_).indexOf(norm_(CONFIG.DEDUPE_FIELD));
    if (col !== -1) {
      sheet.getRange(2, col + 1, sheet.getLastRow() - 1, 1).getValues()
        .forEach(function (r) { seen.add(String(r[0]).trim().toLowerCase()); });
    }
  }
  const fresh = [];
  let skipped = 0;
  leads.forEach(function (lead) {
    const k = findKey_(lead, CONFIG.DEDUPE_FIELD);
    const v = k ? String(lead[k]).trim().toLowerCase() : '';
    if (v && seen.has(v)) { skipped++; return; }
    if (v) seen.add(v);
    fresh.push(lead);
  });
  return { fresh: fresh, skipped: skipped };
}

/**
 * Appends leads to a tab, matching fields to that tab's own headers (so columns can be
 * moved). Fields with no column get a new column at the right. An empty tab starts
 * with DEFAULT_HEADERS.
 */
function writeRows_(sheet, leads, now, keepTimestamp) {
  if (!leads.length) return;
  const headers = sheet.getLastColumn() > 0 ? readHeaders_(sheet) : DEFAULT_HEADERS.slice();
  if (!findKey_(arrayToKeys_(headers), TIMESTAMP_HEADER)) headers.unshift(TIMESTAMP_HEADER);

  const lower = headers.map(norm_);
  leads.forEach(function (lead) {
    Object.keys(lead).forEach(function (k) {
      if (lower.indexOf(norm_(k)) === -1) {
        headers.push(k);
        lower.push(norm_(k));
      }
    });
  });
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
  sheet.setFrozenRows(1);

  const tsNorm = norm_(TIMESTAMP_HEADER);
  const rows = leads.map(function (lead) {
    const byLower = {};
    Object.keys(lead).forEach(function (k) { byLower[norm_(k)] = lead[k]; });
    return lower.map(function (h) {
      if (h === tsNorm && !(keepTimestamp && !blank_(byLower[h]))) return now;
      return safe_(byLower[h]);
    });
  });
  sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, headers.length).setValues(rows);
}

function readHeaders_(sheet) {
  return sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(String);
}

/** Blocks spreadsheet formula injection from public form input. */
function safe_(v) {
  if (v === undefined || v === null) return '';
  if (typeof v === 'number' || typeof v === 'boolean' || v instanceof Date) return v;
  const s = String(v);
  return /^[=+\-@\t\r]/.test(s) ? "'" + s : s;
}

function arrayToKeys_(arr) {
  const o = {};
  arr.forEach(function (k) { o[k] = true; });
  return o;
}

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(CONFIG.SHEET_NAME) || ss.insertSheet(CONFIG.SHEET_NAME);
}

function notify_(leads) {
  const body = leads.map(function (l) {
    return Object.keys(l).map(function (k) { return k + ': ' + l[k]; }).join('\n');
  }).join('\n\n---\n\n');
  MailApp.sendEmail(CONFIG.NOTIFY_EMAIL,
    'New lead' + (leads.length > 1 ? 's (' + leads.length + ')' : ''),
    body + '\n\nSheet: ' + SpreadsheetApp.getActiveSpreadsheet().getUrl());
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
