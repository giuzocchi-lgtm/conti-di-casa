/**
 * Conti di Casa — backend Google Apps Script
 * Drive (foto/PDF), Sheets (elenco fatture), Calendar (allarmi), Claude API (lettura documenti).
 *
 * Proprietà dello script (Impostazioni progetto > Proprietà script):
 *   ANTHROPIC_API_KEY  chiave della Claude Console (obbligatoria)
 *   APP_TOKEN          codice di accesso dell'app, scelto da te (obbligatorio)
 *   MODEL              facoltativo, default claude-sonnet-5-5
 * Le altre proprietà (cartella, foglio, calendario) le crea setup().
 */

const DEFAULT_MODEL = 'claude-sonnet-5-5';
const ROOT_NAME = 'Conti di Casa';
const SHEET_NAME = 'Fatture';
const CAL_NAME = 'Conti di Casa';
const COLS = ['id','cred','iban','amt','due','ref','no','orig','kind','txt','st','fee','hist','docs','eventId','created','updated','paidAt'];
const JSON_COLS = ['hist','docs'];
const P = PropertiesService.getScriptProperties();

/* ---------- da eseguire una volta a mano ---------- */
function setup() {
  let root;
  if (P.getProperty('ROOT_ID')) root = DriveApp.getFolderById(P.getProperty('ROOT_ID'));
  else { root = DriveApp.createFolder(ROOT_NAME); P.setProperty('ROOT_ID', root.getId()); }
  inbox_(root);

  if (!P.getProperty('SHEET_ID')) {
    const ss = SpreadsheetApp.create('Conti di Casa — Fatture');
    const sh = ss.getSheets()[0];
    sh.setName(SHEET_NAME);
    sh.getRange(1, 1, 1, COLS.length).setValues([COLS]).setFontWeight('bold');
    sh.getRange(1, 1, sh.getMaxRows(), COLS.length).setNumberFormat('@'); // tutto testo: IBAN e riferimenti restano esatti
    sh.setFrozenRows(1);
    DriveApp.getFileById(ss.getId()).moveTo(root);
    P.setProperty('SHEET_ID', ss.getId());
  }
  if (!P.getProperty('CAL_ID')) {
    const cal = CalendarApp.getCalendarsByName(CAL_NAME)[0] || CalendarApp.createCalendar(CAL_NAME, { color: CalendarApp.Color.ORANGE });
    P.setProperty('CAL_ID', cal.getId());
  }
  // prova di autorizzazione per le chiamate esterne
  UrlFetchApp.fetch('https://api.anthropic.com', { muteHttpExceptions: true });
  Logger.log('OK. Cartella: ' + root.getUrl());
  Logger.log('Foglio: ' + SpreadsheetApp.openById(P.getProperty('SHEET_ID')).getUrl());
  const miss = ['ANTHROPIC_API_KEY','APP_TOKEN'].filter(k => !P.getProperty(k));
  Logger.log(miss.length ? 'Mancano ancora le proprietà: ' + miss.join(', ') : 'Proprietà complete.');
}

/* ---------- web app ---------- */
function doGet() { return json_({ ok: true, app: 'Conti di Casa' }); }

function doPost(e) {
  try {
    const req = JSON.parse(e.postData.contents);
    const tok = P.getProperty('APP_TOKEN');
    if (!tok || req.token !== tok) return json_({ ok: false, error: 'Codice di accesso errato' });
    const fn = { list: list_, save: save_, read: read_, photo: photo_ }[req.action];
    if (!fn) return json_({ ok: false, error: 'Azione sconosciuta' });
    return json_(Object.assign({ ok: true }, fn(req)));
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/* ---------- foglio ---------- */
function sheet_() { return SpreadsheetApp.openById(P.getProperty('SHEET_ID')).getSheetByName(SHEET_NAME); }
function rowToObj_(r) {
  const o = {};
  COLS.forEach((c, i) => {
    let v = r[i];
    if (JSON_COLS.includes(c)) { try { v = v ? JSON.parse(v) : []; } catch (e) { v = []; } }
    else if (v instanceof Date) v = Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    o[c] = v;
  });
  o.id = String(o.id); o.amt = Number(o.amt) || 0; if (o.fee) o.fee = Number(o.fee);
  return o;
}
function list_() {
  const sh = sheet_();
  const n = sh.getLastRow() - 1;
  if (n < 1) return { bills: [] };
  return { bills: sh.getRange(2, 1, n, COLS.length).getValues().filter(r => r[0] !== '').map(rowToObj_) };
}
function save_(req) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const out = (req.bills || [req.bill]).map(saveOne_);
    return { bills: out };
  } finally { lock.releaseLock(); }
}
function saveOne_(b) {
  const sh = sheet_();
  const ids = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().map(r => String(r[0])) : [];
  const idx = ids.indexOf(String(b.id));
  const old = idx >= 0 ? rowToObj_(sh.getRange(idx + 2, 1, 1, COLS.length).getValues()[0]) : null;
  const now = new Date().toISOString();
  b.created = old ? old.created : now; b.updated = now;
  b.eventId = syncEvent_(b, old);
  fileDocs_(b);
  const row = COLS.map(c => JSON_COLS.includes(c) ? JSON.stringify(b[c] || []) : (b[c] == null ? '' : b[c]));
  if (idx >= 0) sh.getRange(idx + 2, 1, 1, COLS.length).setValues([row]);
  else { const r = sh.getLastRow() + 1; sh.getRange(r, 1, 1, COLS.length).setNumberFormat('@').setValues([row]); }
  return b;
}

/* ---------- calendario: un evento per fattura aperta ---------- */
function syncEvent_(b, old) {
  const cal = CalendarApp.getCalendarById(P.getProperty('CAL_ID'));
  const evId = (old && old.eventId) || b.eventId || '';
  let ev = null;
  if (evId) { try { ev = cal.getEventById(evId); } catch (e) { ev = null; } }
  if (b.st !== 'open') { if (ev) ev.deleteEvent(); return ''; }
  const [y, m, d] = String(b.due).split('-').map(Number);
  const start = new Date(y, m - 1, d, 8, 0), end = new Date(y, m - 1, d, 8, 30);
  const title = 'Pagare ' + b.cred + ' — CHF ' + Number(b.amt).toFixed(2) + (b.kind === 'rem' ? ' (RICHIAMO)' : '');
  const desc = ['N. ' + (b.no || '-'), 'IBAN ' + (b.iban || '-'), 'Rif. ' + (b.ref || '-'), b.txt || ''].join('\n');
  if (ev) { ev.setTitle(title); ev.setTime(start, end); ev.setDescription(desc); }
  else ev = cal.createEvent(title, start, end, { description: desc });
  ev.removeAllReminders();
  ev.addPopupReminder(3 * 24 * 60); // 3 giorni prima
  ev.addPopupReminder(60);          // il giorno stesso alle 7:00
  return ev.getId();
}

/* ---------- Drive: foto in arrivo -> cartella del fornitore ---------- */
function inbox_(root) {
  const it = root.getFoldersByName('_In arrivo');
  return it.hasNext() ? it.next() : root.createFolder('_In arrivo');
}
function supplierFolder_(name) {
  const root = DriveApp.getFolderById(P.getProperty('ROOT_ID'));
  const clean = String(name || 'Senza fornitore').replace(/[\\/:*?"<>|]/g, ' ').trim().slice(0, 80) || 'Senza fornitore';
  const it = root.getFoldersByName(clean);
  return it.hasNext() ? it.next() : root.createFolder(clean);
}
function fileDocs_(b) {
  (b.docs || []).forEach(d => {
    if (d.filed) return;
    try {
      const f = DriveApp.getFileById(d.id);
      f.moveTo(supplierFolder_(b.cred));
      const ext = (f.getName().match(/\.\w+$/) || ['.jpg'])[0];
      f.setName([b.due || '', b.cred, d.label || 'Documento', b.no || ''].filter(Boolean).join(' - ') + ext);
      d.filed = true;
    } catch (e) { /* file non trovato: resta il riferimento */ }
  });
}
function photo_(req) {
  const f = DriveApp.getFileById(req.id);
  const blob = f.getBlob();
  return { mime: blob.getContentType(), data: Utilities.base64Encode(blob.getBytes()), url: f.getUrl() };
}

/* ---------- lettura con Claude ---------- */
function read_(req) {
  const mime = req.mime === 'application/pdf' ? 'application/pdf' : 'image/jpeg';
  const bytes = Utilities.base64Decode(req.data);
  const root = DriveApp.getFolderById(P.getProperty('ROOT_ID'));
  const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH-mm-ss');
  const file = inbox_(root).createFile(Utilities.newBlob(bytes, mime, stamp + (mime === 'application/pdf' ? '.pdf' : '.jpg')));
  const doc = { id: file.getId(), url: file.getUrl(), at: stamp.slice(0, 10), mime: mime };

  const key = P.getProperty('ANTHROPIC_API_KEY');
  if (!key) return { doc: doc, fields: null, error: 'Chiave Claude mancante' };
  const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const prompt = 'Oggi è ' + today + '. Sei un lettore di fatture svizzere. Il documento allegato è da pagare (fattura, richiamo/sollecito/Mahnung/rappel, piano di pagamento o altro), in italiano, tedesco o francese.\n' +
    'Leggi tutto il testo e rispondi SOLO con un oggetto JSON, senza altro testo, con queste chiavi (stringa vuota se manca):\n' +
    '{"fornitore":"nome di chi emette","iban":"IBAN o QR-IBAN senza spazi","importo":"totale da pagare, numero con punto decimale","valuta":"CHF/EUR",' +
    '"scadenza":"AAAA-MM-GG; se c\'è solo \'pagabile entro N giorni\' calcolala dalla data documento","data_documento":"AAAA-MM-GG",' +
    '"numero_fattura":"numero di questo documento","riferimento":"numero di riferimento QR/RF/ESR senza spazi","tipo":"fattura | richiamo | piano_pagamento | altro",' +
    '"fattura_originale":"se è un richiamo: numero della fattura originale","spese_sollecito":"numero o vuoto","descrizione":"per cosa è, massimo 8 parole","testo":"frasi chiave, massimo 30 parole",' +
    '"rate":"se piano di pagamento: elenco [{\\"scadenza\\":\\"AAAA-MM-GG\\",\\"importo\\":\\"...\\"}], altrimenti []"}';
  const part = mime === 'application/pdf'
    ? { type: 'document', source: { type: 'base64', media_type: mime, data: req.data } }
    : { type: 'image', source: { type: 'base64', media_type: mime, data: req.data } };
  const res = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
    method: 'post', muteHttpExceptions: true, contentType: 'application/json',
    headers: { 'x-api-key': key, 'anthropic-version': '2023-06-01' },
    payload: JSON.stringify({ model: P.getProperty('MODEL') || DEFAULT_MODEL, max_tokens: 1500, messages: [{ role: 'user', content: [part, { type: 'text', text: prompt }] }] })
  });
  if (res.getResponseCode() !== 200) return { doc: doc, fields: null, error: 'Claude ha risposto ' + res.getResponseCode() + ': ' + res.getContentText().slice(0, 200) };
  const text = (JSON.parse(res.getContentText()).content || []).filter(c => c.type === 'text').map(c => c.text).join('');
  const m = text.match(/\{[\s\S]*\}/);
  let fields = null;
  try { fields = m ? JSON.parse(m[0]) : null; } catch (e) { fields = null; }
  return { doc: doc, fields: fields, error: fields ? '' : 'Risposta non leggibile' };
}
