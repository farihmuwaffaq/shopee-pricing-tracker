// Authentication behaviour tests for the ingestion webhook (mocked Apps Script env, no network).
// Run: node tests/test-ingestion-security.js
const fs = require('fs');
const path = require('path');
const vm = require('vm');

const root = path.join(__dirname, '..');
const file = path.join(root, 'NPD Snapshot Daily.js');
const src = fs.readFileSync(file, 'utf8');

function assert(cond, msg) { if (!cond) { console.error('FAIL: ' + msg); process.exit(1); } }

// --- Static checks: no hardcoded key literals remain ---
assert(!src.includes('SECRET_INGESTION_KEY_2026'), 'hardcoded SECRET_INGESTION_KEY_2026 still present');
assert(!src.includes('SKINTIFIC_INGEST_2026'), 'hardcoded SKINTIFIC_INGEST_2026 still present');
assert(/PropertiesService\.getScriptProperties\(\)\.getProperty\('INGESTION_API_KEY'\)/.test(src), 'INGESTION_API_KEY not read from Script Properties');

// --- Behaviour checks: run the script in a mocked Apps Script sandbox ---
function loadScript(scriptProperties) {
  const sandbox = {
    console,
    Logger: { log() {} },
    PropertiesService: { getScriptProperties: () => ({ getProperty: (k) => scriptProperties[k] || null, setProperty() {} }) },
    ContentService: {
      MimeType: { JSON: 'application/json' },
      createTextOutput: (text) => ({ _text: text, setMimeType() { return this; }, getContent() { return this._text; } }),
    },
    Utilities: { formatDate: () => '2026-01-01 00:00:00', formatString: (f, v) => String(v) },
    SpreadsheetApp: { getActiveSpreadsheet: () => { throw new Error('not available in test'); } },
    Session: { getActiveUser: () => ({ getEmail: () => '' }) },
  };
  vm.createContext(sandbox);
  vm.runInContext(src, sandbox, { filename: file });
  return sandbox;
}

function post(sandbox, payload) {
  const e = { postData: { contents: JSON.stringify(payload) } };
  const out = sandbox.doPost(e);
  return JSON.parse(out.getContent());
}

// Case 1: key not configured -> fail closed, even with empty key
{
  const sb = loadScript({});
  const r = post(sb, { apiKey: '', action: 'batchUpdateShopeePrices', data: [] });
  assert(r.status === 'error' && /not configured/i.test(r.message), 'missing configuration must fail closed');
}
// Case 2: key not configured -> previously shipped placeholder value must NOT work
{
  const sb = loadScript({});
  const r = post(sb, { apiKey: 'SECRET_INGESTION_KEY_2026', action: 'batchUpdateShopeePrices', data: [] });
  assert(r.status === 'error' && /not configured/i.test(r.message), 'old hardcoded placeholder must not authenticate');
}
// Case 3: configured, wrong key -> unauthorized
{
  const sb = loadScript({ INGESTION_API_KEY: 'test-configured-key' });
  const r = post(sb, { apiKey: 'wrong', action: 'batchUpdateShopeePrices', data: [] });
  assert(r.status === 'error' && /Unauthorized: Invalid API Key/.test(r.message), 'wrong key must be rejected');
}
// Case 4: configured, missing key -> unauthorized
{
  const sb = loadScript({ INGESTION_API_KEY: 'test-configured-key' });
  const r = post(sb, { action: 'batchUpdateShopeePrices', data: [] });
  assert(r.status === 'error' && /Unauthorized: Invalid API Key/.test(r.message), 'missing key must be rejected');
}
// Case 5: configured, correct key, unknown action -> passes auth and reaches action handler
{
  const sb = loadScript({ INGESTION_API_KEY: 'test-configured-key' });
  const r = post(sb, { apiKey: 'test-configured-key', action: 'noSuchAction' });
  assert(r.status === 'error' && /Unknown action/.test(r.message), 'correct key should pass auth (unknown action handled after auth)');
}
// Case 6: empty body -> error envelope, no crash
{
  const sb = loadScript({ INGESTION_API_KEY: 'test-configured-key' });
  const out = sb.doPost({});
  assert(JSON.parse(out.getContent()).status === 'error', 'empty body must return error envelope');
}

console.log('PASS: 6 ingestion authentication behaviour cases + 3 static checks');
