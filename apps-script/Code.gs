// Halinka 2.0: serwer zapisów. Odpowiedzi trafiają do arkusza "Odpowiedzi",
// decyzje prowadzącego do arkusza "Plan".
// USTAW SWÓJ PIN (potrzebny do zapisu decyzji i usuwania wpisów):
const ORG_PIN = 'zmien-mnie';

const SHEET = 'Odpowiedzi';
const PLAN = 'Plan';
const HEAD = ['klucz', 'imię', 'zaktualizowano', 'nocleg', 'alkohol', 'uwagi', 'dane (nie ruszać)'];

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function state_() { return { ok: true, rows: getAll_(), plan: getPlan_() }; }

function doGet() {
  try { return json_(state_()); }
  catch (e) { return json_({ ok: false, error: String(e) }); }
}

function doPost(e) {
  try {
    const req = JSON.parse(e.postData.contents);
    const d = req.data || {};
    if (req.action === 'save') save_(d);
    else if (req.action === 'plan') { pin_(d.pin); setPlan_(d.plan || {}); }
    else if (req.action === 'del') { pin_(d.pin); del_(String(d.key || '')); }
    else throw new Error('unknown action');
    return json_(state_());
  } catch (err) { return json_({ ok: false, error: String(err && err.message || err) }); }
}

function pin_(p) { if (String(p || '') !== ORG_PIN || ORG_PIN === 'zmien-mnie') throw new Error('bad pin'); }

function sheet_(name, head) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.appendRow(head); sh.setFrozenRows(1); }
  return sh;
}

function getAll_() {
  const sh = sheet_(SHEET, HEAD);
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, HEAD.length).getValues()
    .map(r => { try { return JSON.parse(r[6]); } catch (e) { return null; } })
    .filter(Boolean);
}

function getPlan_() {
  const sh = sheet_(PLAN, ['dane (nie ruszać)']);
  if (sh.getLastRow() < 2) return {};
  try { return JSON.parse(sh.getRange(2, 1).getValue()) || {}; } catch (e) { return {}; }
}

function setPlan_(p) {
  const clean = {
    date: /^\d{1,3}-\d{1,3}$/.test(p.date || '') ? p.date : '',
    stay: ['domek', 'hotel'].indexOf(p.stay) >= 0 ? p.stay : '',
    place: String(p.place || '').slice(0, 80),
    acts: (Array.isArray(p.acts) ? p.acts : []).map(String).slice(0, 20),
    expected: (Array.isArray(p.expected) ? p.expected : []).map(x => String(x).slice(0, 40)).slice(0, 60),
    updated: Date.now()
  };
  sheet_(PLAN, ['dane (nie ruszać)']).getRange(2, 1).setValue(JSON.stringify(clean));
}

function clean_(x) {
  const ok = { best: 1, ok: 1, no: 1 };
  const days = {};
  Object.keys(x.days || {}).forEach(k => { const d = +k; if (d >= 1 && d <= 90 && ok[x.days[k]]) days[d] = x.days[k]; });
  const acts = {};
  Object.keys(x.acts || {}).slice(0, 30).forEach(k => { if (x.acts[k] === 'yes' || x.acts[k] === 'no') acts[String(k).slice(0, 20)] = x.acts[k]; });
  return {
    name: String(x.name || '').trim().slice(0, 40),
    days: days, acts: acts,
    stay: ['domek', 'hotel'].indexOf(x.stay) >= 0 ? x.stay : '',
    len: ['2', '3', '23'].indexOf(x.len) >= 0 ? x.len : '',
    drinks: (Array.isArray(x.drinks) ? x.drinks : []).map(String).slice(0, 10),
    other: String(x.other || '').slice(0, 500),
    updated: Date.now()
  };
}
const key_ = n => String(n || '').trim().toLowerCase().replace(/\s+/g, ' ');

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try { return fn(); } finally { lock.releaseLock(); }
}

function save_(x) {
  const r = clean_(x);
  if (!r.name) throw new Error('Brak imienia');
  const key = key_(r.name);
  withLock_(() => {
    const sh = sheet_(SHEET, HEAD);
    const row = [key, r.name, new Date(), r.stay, r.drinks.join(', '), r.other, JSON.stringify(r)];
    const n = sh.getLastRow() - 1;
    const keys = n > 0 ? sh.getRange(2, 1, n, 1).getValues().map(v => v[0]) : [];
    const i = keys.indexOf(key);
    if (i >= 0) sh.getRange(i + 2, 1, 1, row.length).setValues([row]);
    else sh.appendRow(row);
  });
}

function del_(key) {
  withLock_(() => {
    const sh = sheet_(SHEET, HEAD);
    const n = sh.getLastRow() - 1;
    if (n < 1) return;
    const keys = sh.getRange(2, 1, n, 1).getValues().map(v => v[0]);
    const i = keys.indexOf(key_(key));
    if (i >= 0) sh.deleteRow(i + 2);
  });
}
