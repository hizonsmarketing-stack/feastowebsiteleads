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
  SECRET: 'CHANGE_ME_TO_A_LONG_RANDOM_STRING', // required: shared token
  DEDUPE_FIELD: '',   // e.g. 'email' to skip leads already in the sheet; '' = off
  NOTIFY_EMAIL: '',   // e.g. 'you@example.com' to get an email per lead; '' = off
  TIMEZONE: Session.getScriptTimeZone(),
};

const TIMESTAMP_HEADER = 'Received At';
const DEFAULT_HEADERS = [TIMESTAMP_HEADER, 'name', 'email', 'phone', 'source', 'message'];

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

  const leads = (Array.isArray(payload) ? payload : [payload])
    .map(function (l) { return flatten_(l); })
    .filter(function (l) { return Object.keys(l).length > 0; });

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
  console.log('Ready. Sheet: ' + sheet.getName());
}

/** Run from the editor to simulate a lead without deploying. */
function testWebhook() {
  const res = doPost({
    parameter: { token: CONFIG.SECRET },
    parameters: {},
    postData: {
      type: 'application/json',
      contents: JSON.stringify({
        name: 'Test Lead', email: 'test@example.com', phone: '+15551234567',
        source: 'manual test', utm: { campaign: 'demo' },
      }),
    },
  });
  console.log(res.getContent());
}

// ---------------------------------------------------------------- internals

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
  if (headers.indexOf(TIMESTAMP_HEADER) === -1) headers.unshift(TIMESTAMP_HEADER);

  // Add any new fields as new columns (case-insensitive match on existing ones)
  const lower = headers.map(function (h) { return h.trim().toLowerCase(); });
  leads.forEach(function (lead) {
    Object.keys(lead).forEach(function (k) {
      if (lower.indexOf(k.trim().toLowerCase()) === -1) {
        headers.push(k);
        lower.push(k.trim().toLowerCase());
      }
    });
  });
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
  sheet.setFrozenRows(1);

  // Optional dedupe
  let seen = null;
  const dedupeCol = CONFIG.DEDUPE_FIELD ? lower.indexOf(CONFIG.DEDUPE_FIELD.toLowerCase()) : -1;
  if (dedupeCol !== -1 && sheet.getLastRow() > 1) {
    seen = new Set(sheet.getRange(2, dedupeCol + 1, sheet.getLastRow() - 1, 1).getValues()
      .map(function (r) { return String(r[0]).trim().toLowerCase(); }));
  }

  const now = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyy-MM-dd HH:mm:ss');
  const rows = [];
  const added = [];
  let skipped = 0;

  leads.forEach(function (lead) {
    const byLower = {};
    Object.keys(lead).forEach(function (k) { byLower[k.trim().toLowerCase()] = lead[k]; });

    if (seen && dedupeCol !== -1) {
      const key = String(byLower[lower[dedupeCol]] || '').trim().toLowerCase();
      if (key && seen.has(key)) { skipped++; return; }
      if (key) seen.add(key);
    }

    rows.push(lower.map(function (h, i) {
      if (i === 0 && headers[0] === TIMESTAMP_HEADER) return now;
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
