/**
 * RSVP backend — Google Apps Script web app.
 * Reads/writes the "Lista de Invitados" spreadsheet.
 *
 * SETUP (one time, ~5 min):
 *  1. Open the guest-list spreadsheet → Extensions → Apps Script.
 *  2. Paste this whole file into Code.gs (replace the default content).
 *  3. Set GUESTS_SHEET below to the exact name of the tab that holds the list.
 *  4. Label each household in the "Familia" column (e.g. "Murcia-Espitia").
 *     People sharing a Familia label get ONE shared code; blank = own code.
 *  5. Run assignCodes() once (Run ▶ button; authorize when asked).
 *     It adds the "Codigo" column if missing and fills empty codes.
 *  6. Deploy → New deployment → type: Web app →
 *     Execute as: Me · Who has access: Anyone → Deploy.
 *  7. Copy the web app URL into RSVP_ENDPOINT in index.html.
 *
 * TO UPDATE an already-deployed script: Deploy → **Manage deployments** →
 * pencil icon → Version: **New version** → Deploy. Do NOT use "New deployment":
 * that mints a NEW url and RSVP_ENDPOINT in index.html would stop working.
 *
 * TO RE-ISSUE CODES: assignCodes() never overwrites a code that is already
 * there, so re-running it after regrouping households changes nothing. Clear
 * the whole "Codigo" column first, then run assignCodes() again.
 *
 * SPEED: lookups are served from a snapshot of the guest list, never from the
 * workbook (opening it takes up to 30 s). Run installTrigger() ONCE so the
 * snapshot refreshes itself every 30 minutes. After editing the guest list,
 * run refreshGuestSnapshot() to make the edits visible right away.
 *
 * EDITING THE GUEST LIST while RSVPs are live (codes already sent, answers in):
 *  - ADD someone: new row (bottom is simplest); fill Nombre, Grupo, Niño?,
 *    Familia; leave Codigo EMPTY. Joining an existing household => type its
 *    Familia label exactly as the others have it, and assignCodes() gives them
 *    that household's existing code. New household => any new label.
 *  - REMOVE someone: delete their row. Nothing else moves; "Respuestas RSVP"
 *    keeps whatever they had answered. Exception: rows 1-10 also carry the
 *    stats block (columns J-N) - clear that guest's cells instead of deleting
 *    the row.
 *  - Then run assignCodes(): it fills ONLY empty codes, never touches existing
 *    ones, and refreshes the snapshot. If you only deleted, run
 *    clearGuestCache() instead.
 *  - Never clear an existing Codigo cell - that code is already on WhatsApp.
 *  - Moving someone between households: change Familia AND paste the target
 *    household's code into Codigo by hand (assignCodes never overwrites).
 *  - If a household already answered, tell them to enter the code again and
 *    resubmit; the new person appears with their own menu choice.
 *
 * Invitations go out by hand over WhatsApp, so the RSVP form asks for a
 * REQUIRED email. That address receives the confirmation + .ics and is written
 * back into the "Correo" column; a pre-filled "Correo" is used as a fallback.
 *
 * Each RSVP submission appends rows to a "Respuestas RSVP" tab (audit log)
 * and updates the "Va o no" column in the guest list.
 */

const CONFIG = {
  GUESTS_SHEET: 'Final',
  RESPONSES_SHEET: 'Respuestas RSVP',
  COL_NAME: 'Nombre',
  COL_FAMILY: 'Grupo',      // big group (Lopez, Mila, …) — informational only
  COL_ATTENDING: 'Va o no',
  COL_HOUSEHOLD: 'Familia', // household/invitation unit — one shared code
  COL_CODE: 'Codigo',
  COL_EMAIL: 'Correo',      // where the confirmation email goes (never sent to the browser)
};

// ---------- helpers ----------

function sheet_() {
  const s = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.GUESTS_SHEET);
  if (!s) throw new Error('Sheet not found: ' + CONFIG.GUESTS_SHEET + ' — fix CONFIG.GUESTS_SHEET');
  return s;
}

// Finds the header row (the row containing "Nombre") and returns
// {row, cols: {name, family, attending, household, code, email}} with 1-based indexes (0 = missing).
function headers_(sheet) {
  const scan = sheet.getRange(1, 1, Math.min(5, sheet.getLastRow()), sheet.getLastColumn()).getValues();
  for (let r = 0; r < scan.length; r++) {
    const idx = {};
    scan[r].forEach((v, c) => { idx[String(v).trim().toLowerCase()] = c + 1; });
    if (idx[CONFIG.COL_NAME.toLowerCase()]) {
      return {
        row: r + 1,
        cols: {
          name: idx[CONFIG.COL_NAME.toLowerCase()] || 0,
          family: idx[CONFIG.COL_FAMILY.toLowerCase()] || 0,
          attending: idx[CONFIG.COL_ATTENDING.toLowerCase()] || 0,
          household: idx[CONFIG.COL_HOUSEHOLD.toLowerCase()] || 0,
          code: idx[CONFIG.COL_CODE.toLowerCase()] || 0,
          email: idx[CONFIG.COL_EMAIL.toLowerCase()] || 0,
        },
      };
    }
  }
  throw new Error('Header row with "' + CONFIG.COL_NAME + '" not found in first 5 rows');
}

const CODE_ALPHABET = 'ABCDEFGHJKMNPQRSTUVWXYZ23456789'; // no 0/O/1/I/L

function newCode_(taken) {
  while (true) {
    let c = '';
    for (let i = 0; i < 6; i++) c += CODE_ALPHABET[Math.floor(Math.random() * CODE_ALPHABET.length)];
    if (!taken.has(c)) { taken.add(c); return c; }
  }
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// ---------- run once from the editor ----------

function assignCodes() {
  const sheet = sheet_();
  let h = headers_(sheet);
  // Add missing Hogar / Codigo header cells at the end of the header row.
  let lastCol = sheet.getLastColumn();
  if (!h.cols.household) sheet.getRange(h.row, ++lastCol).setValue(CONFIG.COL_HOUSEHOLD);
  if (!h.cols.code) sheet.getRange(h.row, ++lastCol).setValue(CONFIG.COL_CODE);
  h = headers_(sheet);

  const nRows = sheet.getLastRow() - h.row;
  if (nRows < 1) return;
  const names = sheet.getRange(h.row + 1, h.cols.name, nRows, 1).getValues();
  const households = sheet.getRange(h.row + 1, h.cols.household, nRows, 1).getValues();
  const codes = sheet.getRange(h.row + 1, h.cols.code, nRows, 1).getValues();

  const taken = new Set(codes.map(r => String(r[0]).trim()).filter(Boolean));
  const byHousehold = {}; // existing or new code per household label
  codes.forEach((r, i) => {
    const hh = String(households[i][0]).trim();
    if (hh && String(r[0]).trim()) byHousehold[hh] = String(r[0]).trim();
  });

  let assigned = 0;
  codes.forEach((r, i) => {
    if (String(r[0]).trim() || !String(names[i][0]).trim()) return; // has code / empty row
    const hh = String(households[i][0]).trim();
    if (hh) {
      if (!byHousehold[hh]) byHousehold[hh] = newCode_(taken);
      r[0] = byHousehold[hh];
    } else {
      r[0] = newCode_(taken);
    }
    assigned++;
  });
  sheet.getRange(h.row + 1, h.cols.code, nRows, 1).setValues(codes);
  refreshGuestSnapshot();
  Logger.log('Assigned ' + assigned + ' codes');
}

// Columns of the "Respuestas RSVP" audit log. The header is reconciled on every
// submission (see responsesSheet_) — appendRow is positional, so a stale header
// left over from an older schema would silently mislabel every new row.
const RESP_HEADER = ['Timestamp', 'Codigo', 'Nombre', 'Asiste', 'Menú', 'Restricciones',
  'Niños (edades)', 'Cuidado niños', 'Acompañantes', 'Correo', 'Notas', 'Idioma'];

function responsesSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let resp = ss.getSheetByName(CONFIG.RESPONSES_SHEET);
  if (!resp) {
    resp = ss.insertSheet(CONFIG.RESPONSES_SHEET);
    resp.appendRow(RESP_HEADER);
    return resp;
  }
  if (resp.getLastRow() === 0) { resp.appendRow(RESP_HEADER); return resp; }
  const width = Math.max(resp.getLastColumn(), RESP_HEADER.length);
  const current = resp.getRange(1, 1, 1, width).getValues()[0];
  if (current.slice(0, RESP_HEADER.length).join('|') !== RESP_HEADER.join('|')) {
    // Older rows keep their original layout; park them under a dated tab so the
    // live log stays readable, then start clean with the current header.
    const base = CONFIG.RESPONSES_SHEET + ' (anterior ' +
      Utilities.formatDate(new Date(), 'America/Bogota', 'yyyy-MM-dd') + ')';
    let name = base, i = 2;
    while (ss.getSheetByName(name)) name = base + ' ' + i++;
    resp.setName(name);
    resp = ss.insertSheet(CONFIG.RESPONSES_SHEET);
    resp.appendRow(RESP_HEADER);
  }
  return resp;
}

// ---------- web app ----------

// ---------- guest table: cache → durable snapshot → sheet ----------
//
// Opening the workbook is the slow, erratic part of a request: ~1.5 s when
// Google has the document warm, 25-30 s when it doesn't. CacheService alone
// did not fix it because Google evicts cache entries at will. So lookups never
// open the workbook: they read a snapshot kept in script properties (durable),
// which the time-driven trigger installed by installTrigger() refreshes in the
// background. CacheService sits in front as a faster first stop.
const GUEST_CACHE_KEY = 'guests_v1';
const GUEST_CACHE_SECS = 600;
const SNAP_PREFIX = 'guests:';
const SNAP_CHUNK = 8000; // PropertiesService caps one value at 9 KB
const SNAP_RECHECK_MS = 2 * 60 * 1000;      // unknown code: re-read the sheet at most this often
const SNAP_MAX_AGE_MS = 6 * 60 * 60 * 1000; // no trigger installed: still self-refresh this often

function readGuestTableFromSheet_() {
  const sheet = sheet_();
  const h = headers_(sheet);
  if (!h.cols.code) return [];
  const nRows = sheet.getLastRow() - h.row;
  if (nRows < 1) return [];
  const lastCol = Math.max(h.cols.name, h.cols.family, h.cols.code, h.cols.email);
  const data = sheet.getRange(h.row + 1, 1, nRows, lastCol).getValues();
  const table = [];
  data.forEach((row, i) => {
    const code = String(row[h.cols.code - 1]).trim().toUpperCase();
    if (!code) return;
    table.push({
      row: h.row + 1 + i,
      code: code,
      name: String(row[h.cols.name - 1]).trim(),
      family: h.cols.family ? String(row[h.cols.family - 1]).trim() : '',
      email: h.cols.email ? String(row[h.cols.email - 1]).trim() : '',
    });
  });
  return table;
}

function storeSnapshot_(table) {
  const json = JSON.stringify(table);
  const props = PropertiesService.getScriptProperties();
  const set = {};
  let n = 0;
  for (let i = 0; i < json.length; i += SNAP_CHUNK) set[SNAP_PREFIX + (n++)] = json.slice(i, i + SNAP_CHUNK);
  set[SNAP_PREFIX + 'n'] = String(n);
  set[SNAP_PREFIX + 'at'] = new Date().toISOString();
  props.setProperties(set); // overwrite in place first, then drop chunks a smaller table no longer needs
  Object.keys(props.getProperties()).forEach(k => {
    const idx = k.startsWith(SNAP_PREFIX) ? k.slice(SNAP_PREFIX.length) : '';
    if (/^\d+$/.test(idx) && Number(idx) >= n) props.deleteProperty(k);
  });
  try { CacheService.getScriptCache().put(GUEST_CACHE_KEY, json, GUEST_CACHE_SECS); } catch (err) { /* best effort */ }
}

function readSnapshot_() {
  const all = PropertiesService.getScriptProperties().getProperties();
  const n = Number(all[SNAP_PREFIX + 'n'] || 0);
  if (!n) return null;
  let json = '';
  for (let i = 0; i < n; i++) {
    if (all[SNAP_PREFIX + i] == null) return null;
    json += all[SNAP_PREFIX + i];
  }
  try { return JSON.parse(json); } catch (err) { return null; }
}

function snapshotAgeMs_() {
  const at = PropertiesService.getScriptProperties().getProperty(SNAP_PREFIX + 'at');
  const t = at ? Date.parse(at) : NaN;
  return isNaN(t) ? Infinity : Date.now() - t;
}

// Re-reads the sheet and rewrites the snapshot. Run it from the editor after
// editing the guest list; the trigger also runs it every 30 minutes.
function refreshGuestSnapshot() { storeSnapshot_(readGuestTableFromSheet_()); }
function clearGuestCache() { refreshGuestSnapshot(); }

// Run ONCE from the editor. Idempotent: replaces any earlier copy of the trigger.
function installTrigger() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'refreshGuestSnapshot')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('refreshGuestSnapshot').timeBased().everyMinutes(30).create();
  refreshGuestSnapshot();
}

// {table, src}: src names the store that answered (cache | snapshot | sheet).
function guestTable_(fresh) {
  if (!fresh) {
    try {
      const hit = CacheService.getScriptCache().get(GUEST_CACHE_KEY);
      if (hit) return { table: JSON.parse(hit), src: 'cache' };
    } catch (err) { /* fall through */ }
    const snap = readSnapshot_();
    if (snap && snapshotAgeMs_() < SNAP_MAX_AGE_MS) {
      try { CacheService.getScriptCache().put(GUEST_CACHE_KEY, JSON.stringify(snap), GUEST_CACHE_SECS); } catch (err) { /* best effort */ }
      return { table: snap, src: 'snapshot' };
    }
  }
  const table = readGuestTableFromSheet_();
  storeSnapshot_(table);
  return { table: table, src: 'sheet' };
}

function guestsForCode_(code, fresh) {
  return guestTable_(fresh).table
    .filter(g => g.code === code)
    .map(g => ({ row: g.row, name: g.name, family: g.family, email: g.email }));
}

// ?diag=1 reports which stores are populated and how long each takes.
// Timings and booleans only, no guest data, and it never opens the workbook.
function diag_() {
  const out = {};
  let t = Date.now();
  let hit = null;
  try { hit = CacheService.getScriptCache().get(GUEST_CACHE_KEY); } catch (err) { /* report as miss */ }
  out.cache = { ms: Date.now() - t, hit: !!hit };
  t = Date.now();
  const snap = readSnapshot_();
  out.snapshot = { ms: Date.now() - t, rows: snap ? snap.length : 0,
    at: PropertiesService.getScriptProperties().getProperty(SNAP_PREFIX + 'at') || null };
  out.snapshot.ageMin = Math.round(snapshotAgeMs_() / 60000);
  try { out.trigger = ScriptApp.getProjectTriggers().some(tr => tr.getHandlerFunction() === 'refreshGuestSnapshot'); }
  catch (err) { out.trigger = null; } // scope not granted yet
  return out;
}

function doGet(e) {
  if (e.parameter.ping) return json_({ ok: true, ping: 'pong' });
  if (e.parameter.diag) return json_(diag_());
  const t0 = Date.now();
  const code = String(e.parameter.code || '').trim().toUpperCase();
  if (!code) return json_({ ok: false, error: 'missing_code' });
  let gt = guestTable_(false);
  let guests = gt.table.filter(g => g.code === code);
  // A code missing from the snapshot may simply be newer than it (a guest
  // added minutes ago), so confirm against the sheet before saying no - but
  // at most once per SNAP_RECHECK_MS, or a run of typos would hammer the sheet.
  if (!guests.length && snapshotAgeMs_() > SNAP_RECHECK_MS) {
    gt = guestTable_(true); guests = gt.table.filter(g => g.code === code);
  }
  if (!guests.length) return json_({ ok: false, error: 'unknown_code', src: gt.src, ms: Date.now() - t0 });
  return json_({ ok: true, code: code, guests: guests.map(g => ({ name: g.name, family: g.family })),
    src: gt.src, ms: Date.now() - t0 });
}

function doPost(e) {
  let body;
  try { body = JSON.parse(e.postData.contents); }
  catch (err) { return json_({ ok: false, error: 'bad_json' }); }

  const code = String(body.code || '').trim().toUpperCase();
  let guests = guestsForCode_(code);
  if (!guests.length) return json_({ ok: false, error: 'unknown_code' });

  const sheet = sheet_();
  const h = headers_(sheet);
  // Cached row numbers drift if rows were inserted or deleted since the cache
  // was filled; confirm each still holds the expected name before writing.
  const nameCol = sheet.getRange(h.row + 1, h.cols.name, Math.max(1, sheet.getLastRow() - h.row), 1).getValues();
  const nameAt = r => String((nameCol[r - h.row - 1] || [''])[0]).trim();
  if (guests.some(g => nameAt(g.row) !== g.name)) {
    guests = guestsForCode_(code, true);
    if (!guests.length) return json_({ ok: false, error: 'unknown_code' });
  }

  const resp = responsesSheet_();
  const now = new Date();
  (body.responses || []).forEach(r => {
    const guest = guests.find(g => g.name === r.name);
    if (!guest) return; // only accept names that belong to this code
    resp.appendRow([now, code, guest.name, r.attending ? 'Sí' : 'No', r.meal || '',
      body.dietary || '', body.kids || '', body.childcare ? 'Sí' : 'No',
      String(body.buddy || ''), body.email || '', body.notes || '', body.lang || '']);
    if (h.cols.attending) {
      sheet.getRange(guest.row, h.cols.attending).setValue(r.attending ? 'Sí' : 'No');
    }
    if (h.cols.email && isEmail_(body.email)) {
      sheet.getRange(guest.row, h.cols.email).setValue(String(body.email).trim());
    }
  });
  try { sendConfirmation_(body, guests); } catch (err) { /* email failure must not break the RSVP */ }
  return json_({ ok: true });
}

// ---------- confirmation email ----------

const SITE_URL = 'https://juan43ramirez.github.io/pao_y_juank/';
const MAPS_URL = 'https://maps.google.com/?q=Cielo+Alto+Centro+de+Eventos+Medellin';

function isEmail_(s) { return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(String(s || '').trim()); }

// The sheet stores the Spanish menu value; translate it for English emails.
const MEAL_EN = { 'Carne': 'Meat', 'Pescado': 'Fish', 'Vegetariano': 'Vegetarian' };

function icsInvite_() {
  // Ceremony 16:30 America/Bogota (UTC-5) = 21:30Z; party ends 02:00 = 07:00Z next day.
  const stamp = Utilities.formatDate(new Date(), 'UTC', "yyyyMMdd'T'HHmmss'Z'");
  return ['BEGIN:VCALENDAR', 'VERSION:2.0', 'PRODID:-//Pao y Juank//Boda//ES', 'BEGIN:VEVENT',
    'UID:boda-pao-juank-20261213', 'DTSTAMP:' + stamp,
    'DTSTART:20261213T213000Z', 'DTEND:20261214T070000Z',
    'SUMMARY:Boda Paola & Juan Camilo',
    'LOCATION:Centro de Eventos Cielo Alto\\, Carrera 9E #16A Sur-104\\, Medellín',
    'DESCRIPTION:' + SITE_URL, 'END:VEVENT', 'END:VCALENDAR'].join('\r\n');
}

function sendConfirmation_(body, guests) {
  // Prefer what they just typed; fall back to the "Correo" column for anyone
  // whose address we already had. No address anywhere = no confirmation.
  const to = isEmail_(body.email) ? String(body.email).trim()
           : (guests.map(function (g) { return String(g.email || '').trim(); }).filter(isEmail_)[0] || '');
  if (!to) return;
  const es = String(body.lang || 'es') !== 'en';
  const t = (a, b) => es ? a : b;

  const names = (body.responses || [])
    .filter(r => guests.some(g => g.name === r.name))
    .map(function (r) {
      const meal = es ? r.meal : (MEAL_EN[r.meal] || r.meal);
      return '  • ' + r.name + ' — ' +
        (r.attending ? t('Sí', 'Yes') + (meal ? ' (' + meal + ')' : '') : 'No');
    });

  const lines = [
    t('¡Recibimos su confirmación! Esto fue lo que nos llegó:',
      'We got your RSVP! Here is what you sent us:'), '', names.join('\n')];
  if (body.dietary) lines.push('', t('Alergias / restricciones: ', 'Allergies / restrictions: ') + body.dietary);
  if (body.kids) lines.push('', t('Niños: ', 'Children: ') + body.kids +
    (body.childcare ? t(' (usarán el cuidado infantil)', ' (will use the childcare)') : ''));
  lines.push('',
    t('Si algo cambia, ingresen su código (' + body.code + ') de nuevo en la página y reenvíen el formulario, o escríbannos al WhatsApp +57 300 4122523.',
      'If anything changes, enter your code (' + body.code + ') again on the site and resubmit, or message us on WhatsApp +57 300 4122523.'), '',
    '🗓 ' + t('Adjuntamos la invitación para su calendario.', 'Calendar invite attached.'),
    '📍 Centro de Eventos Cielo Alto — ' + MAPS_URL);
  lines.push('', t('Con cariño,', 'With love,'), 'Paola & Juan Camilo', SITE_URL);

  MailApp.sendEmail(to,
    t('¡Recibimos su confirmación! · Paola & Juan Camilo — 13 Dic 2026',
      'RSVP received! · Paola & Juan Camilo — Dec 13, 2026'),
    lines.join('\n'),
    { name: 'Paola & Juan Camilo',
      attachments: [Utilities.newBlob(icsInvite_(), 'text/calendar', 'boda-paola-juan.ics')] });
}
