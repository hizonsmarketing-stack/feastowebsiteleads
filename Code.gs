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

const DEFAULT_HEADERS = [
  SOURCE_HEADER, SUB_SOURCE_HEADER, TIMESTAMP_HEADER, 'client name', 'phone', 'email',
  'event type', 'event date', 'event venue', 'guests', 'budget', 'additional message',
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
    return json_({ ok: true, added: result.added.length, skipped_duplicates: result.skipped });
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
  console.log('Ready. Sheets: ' + sheet.getName() + ', ' + CONFIG.SETTINGS_SHEET_NAME);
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
  let headers = sheet.getLastColumn() > 0
    ? sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(String)
    : [];
  if (!findKey_(arrayToKeys_(headers), TIMESTAMP_HEADER)) headers.unshift(TIMESTAMP_HEADER);

  // Add any new fields as new columns (case-insensitive match on existing ones)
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

  // Optional dedupe
  let seen = null;
  const dedupeCol = CONFIG.DEDUPE_FIELD ? lower.indexOf(norm_(CONFIG.DEDUPE_FIELD)) : -1;
  if (dedupeCol !== -1 && sheet.getLastRow() > 1) {
    seen = new Set(sheet.getRange(2, dedupeCol + 1, sheet.getLastRow() - 1, 1).getValues()
      .map(function (r) { return String(r[0]).trim().toLowerCase(); }));
  }

  const tsNorm = norm_(TIMESTAMP_HEADER);
  const now = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyy-MM-dd HH:mm:ss');
  const rows = [];
  const added = [];
  let skipped = 0;

  leads.forEach(function (lead) {
    const byLower = {};
    Object.keys(lead).forEach(function (k) { byLower[norm_(k)] = lead[k]; });

    if (seen && dedupeCol !== -1) {
      const key = String(byLower[lower[dedupeCol]] || '').trim().toLowerCase();
      if (key && seen.has(key)) { skipped++; return; }
      if (key) seen.add(key);
    }

    rows.push(lower.map(function (h, i) {
      if (h === tsNorm) return now;
      return safe_(byLower[h]);
    }));
    added.push(lead);
  });

  if (rows.length) {
    sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, headers.length).setValues(rows);
  }
  return { added: added, skipped: skipped };
}

/** Blocks spreadsheet formula injection from public form input. */
function safe_(v) {
  if (v === undefined || v === null) return '';
  if (typeof v === 'number' || typeof v === 'boolean') return v;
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
