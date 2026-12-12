/**
 * Conti di Casa — backend Google Apps Script
 * Drive (foto/PDF), Sheets (elenco fatture), Calendar (allarmi), Claude API (lettura documenti).
 *
 * Proprietà dello script (Impostazioni progetto > Proprietà script):
 *   ANTHROPIC_API_KEY  chiave della Claude Console (obbligatoria)
 *   APP_TOKEN          codice di accesso dell'app, scelto da te (obbligatorio)
 *   MODEL              facoltativo, default claude-sonnet-5-5
 *   FAM_CAL_NAME       facoltativo: nome di un calendario Google già esistente da usare come
 *                      calendario di famiglia (default: crea "Famiglia")
 * Le altre proprietà (cartella, foglio, calendario) le crea setup().
 */

const DEFAULT_MODEL = 'claude-sonnet-5-5';
const ROOT_NAME = 'Conti di Casa';
const SHEET_NAME = 'Fatture';
const CAL_NAME = 'Conti di Casa';
const COLS = ['id','cred','iban','amt','due','ref','no','orig','kind','txt','st','fee','hist','docs','eventId','created','updated','paidAt','who'];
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
    const fn = { list: list_, save: save_, read: read_, photo: photo_, analyze: analyze_, advice: advice_, calList: calList_, calSave: calSave_, calDel: calDel_ }[req.action];
    if (!fn) return json_({ ok: false, error: 'Azione sconosciuta' });
    return json_(Object.assign({ ok: true }, fn(req)));
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/* ---------- foglio ---------- */
function sheet_() {
  const sh = SpreadsheetApp.openById(P.getProperty('SHEET_ID')).getSheetByName(SHEET_NAME);
  // colonne nuove (es. 'who'): aggiunge l'intestazione mancante
  if (sh.getLastColumn() < COLS.length) sh.getRange(1, 1, 1, COLS.length).setValues([COLS]).setFontWeight('bold');
  return sh;
}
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
  const title = (b.whoName ? b.whoName + ': ' : '') + 'Pagare ' + b.cred + ' — CHF ' + Number(b.amt).toFixed(2) + (b.kind === 'rem' ? ' (RICHIAMO)' : '');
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
  const doc = storeDoc_(bytes, mime, '');
  const r = askClaude_(req.data, mime);
  return { doc: doc, fields: r.fields, error: r.error };
}

function storeDoc_(bytes, mime, hint) {
  const root = DriveApp.getFolderById(P.getProperty('ROOT_ID'));
  const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH-mm-ss');
  const ext = mime === 'application/pdf' ? '.pdf' : mime === 'image/png' ? '.png' : '.jpg';
  const file = inbox_(root).createFile(Utilities.newBlob(bytes, mime, stamp + (hint ? ' ' + hint : '') + ext));
  return { id: file.getId(), url: file.getUrl(), at: stamp.slice(0, 10), mime: mime };
}

function askClaude_(b64, mime) {
  const key = P.getProperty('ANTHROPIC_API_KEY');
  if (!key) return { fields: null, error: 'Chiave Claude mancante' };
  const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const prompt = 'Oggi è ' + today + '. Sei un lettore di fatture svizzere. Il documento allegato è da pagare (fattura, richiamo/sollecito/Mahnung/rappel, piano di pagamento o altro), in italiano, tedesco o francese.\n' +
    'Leggi tutto il testo e rispondi SOLO con un oggetto JSON, senza altro testo, con queste chiavi (stringa vuota se manca):\n' +
    '{"fornitore":"nome di chi emette","iban":"IBAN o QR-IBAN senza spazi","importo":"totale da pagare, numero con punto decimale","valuta":"CHF/EUR",' +
    '"scadenza":"AAAA-MM-GG; se c\'è solo \'pagabile entro N giorni\' calcolala dalla data documento","data_documento":"AAAA-MM-GG",' +
    '"numero_fattura":"numero di questo documento","riferimento":"numero di riferimento QR/RF/ESR senza spazi","tipo":"fattura | richiamo | piano_pagamento | altro",' +
    '"fattura_originale":"se è un richiamo: numero della fattura originale","spese_sollecito":"numero o vuoto","descrizione":"per cosa è, massimo 8 parole","testo":"frasi chiave, massimo 30 parole",' +
    '"rate":"se piano di pagamento: elenco [{\\"scadenza\\":\\"AAAA-MM-GG\\",\\"importo\\":\\"...\\"}], altrimenti []"}';
  const part = mime === 'application/pdf'
    ? { type: 'document', source: { type: 'base64', media_type: mime, data: b64 } }
    : { type: 'image', source: { type: 'base64', media_type: mime, data: b64 } };
  const res = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
    method: 'post', muteHttpExceptions: true, contentType: 'application/json',
    headers: { 'x-api-key': key, 'anthropic-version': '2023-06-01' },
    payload: JSON.stringify({ model: P.getProperty('MODEL') || DEFAULT_MODEL, max_tokens: 1500, messages: [{ role: 'user', content: [part, { type: 'text', text: prompt }] }] })
  });
  if (res.getResponseCode() !== 200) return { fields: null, error: 'Claude ha risposto ' + res.getResponseCode() + ': ' + res.getContentText().slice(0, 200) };
  const text = (JSON.parse(res.getContentText()).content || []).filter(c => c.type === 'text').map(c => c.text).join('');
  const m = text.match(/\{[\s\S]*\}/);
  let fields = null;
  try { fields = m ? JSON.parse(m[0]) : null; } catch (e) { fields = null; }
  return { fields: fields, error: fields ? '' : 'Risposta non leggibile' };
}

/* ---------- import automatico da Gmail ----------
   Prende le mail con PDF/immagini:
   - dai mittenti nella proprietà GMAIL_FROM (es. "sunrise.ch, css.ch, ail.ch")
   - oppure con l'etichetta "Conti di Casa/Da importare" messa da te a mano.
   Dopo l'import la mail riceve l'etichetta "Conti di Casa/Importata".
   Le fatture arrivano nell'app con kind='mail': l'app controlla doppioni e richiami alla prossima apertura. */
const LBL_TODO = 'Conti di Casa/Da importare';
const LBL_DONE = 'Conti di Casa/Importata';

function setupMail() {
  GmailApp.getUserLabelByName('Conti di Casa') || GmailApp.createLabel('Conti di Casa');
  GmailApp.getUserLabelByName(LBL_TODO) || GmailApp.createLabel(LBL_TODO);
  GmailApp.getUserLabelByName(LBL_DONE) || GmailApp.createLabel(LBL_DONE);
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'importMail').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('importMail').timeBased().everyHours(1).create();
  if (!P.getProperty('GMAIL_FROM')) P.setProperty('GMAIL_FROM', 'sunrise.ch');
  Logger.log('Import Gmail attivo ogni ora. Mittenti: ' + P.getProperty('GMAIL_FROM'));
  importMail();
}

function importMail() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return;
  try {
    const from = String(P.getProperty('GMAIL_FROM') || '').split(/[,;\s]+/).filter(Boolean);
    const parts = from.map(f => 'from:' + f);
    parts.push('label:conti-di-casa-da-importare');
    const q = 'has:attachment newer_than:60d -label:conti-di-casa-importata (' + parts.join(' OR ') + ')';
    const done = GmailApp.getUserLabelByName(LBL_DONE) || GmailApp.createLabel(LBL_DONE);
    const todo = GmailApp.getUserLabelByName(LBL_TODO);
    let n = 0;
    GmailApp.search(q, 0, 10).forEach(th => {
      th.getMessages().forEach(msg => {
        msg.getAttachments({ includeInlineImages: false }).forEach((att, i) => {
          const mime = att.getContentType();
          if (!/^(application\/pdf|image\/(jpeg|png))$/.test(mime) || att.getSize() > 9e6) return;
          const bytes = att.getBytes();
          const doc = storeDoc_(bytes, mime, 'mail');
          const r = askClaude_(Utilities.base64Encode(bytes), mime);
          const f = r.fields || {};
          if (r.fields && f.tipo === 'altro' && !Number(String(f.importo || '').replace(/[^0-9.]/g, ''))) return; // allegato che non è da pagare
          const sender = msg.getFrom().replace(/<.*>/, '').replace(/"/g, '').trim();
          const amt = Number(String(f.importo || '').replace(/[^0-9.,]/g, '').replace(/,(\d{2})$/, '.$1').replace(/,/g, '')) || 0;
          const due = /^\d{4}-\d{2}-\d{2}$/.test(f.scadenza || '') ? f.scadenza
            : Utilities.formatDate(new Date(Date.now() + 30 * 864e5), Session.getScriptTimeZone(), 'yyyy-MM-dd');
          const label = f.tipo === 'richiamo' ? 'Richiamo' : f.tipo === 'piano_pagamento' ? 'Piano pagamento' : 'Fattura';
          saveOne_({
            id: 'm' + msg.getId() + '-' + i, cred: f.fornitore || sender, iban: String(f.iban || '').replace(/\s/g, ''),
            amt: amt, due: due, ref: String(f.riferimento || '').replace(/\s/g, ''), no: f.numero_fattura || '', orig: f.fattura_originale || '',
            kind: 'mail', st: 'open', fee: '', hist: [],
            txt: [f.tipo === 'richiamo' ? 'Richiamo' : '', f.descrizione, f.testo, f.spese_sollecito ? 'spese di sollecito ' + f.spese_sollecito : '',
                  r.fields ? '' : 'NON LETTA: ' + r.error, f.scadenza ? '' : 'scadenza non trovata (+30 giorni)', 'Da mail: ' + msg.getSubject()].filter(Boolean).join(' · '),
            docs: [Object.assign(doc, { label: label })]
          });
          n++;
        });
      });
      th.addLabel(done);
      if (todo) th.removeLabel(todo);
    });
    if (n) Logger.log('Importati ' + n + ' documenti da Gmail');
  } finally { lock.releaseLock(); }
}

/* ---------- chiamata generica a Claude ---------- */
function callClaude_(content, maxTokens, system, history) {
  const key = P.getProperty('ANTHROPIC_API_KEY');
  if (!key) throw new Error('Chiave Claude mancante');
  const res = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
    method: 'post', muteHttpExceptions: true, contentType: 'application/json',
    headers: { 'x-api-key': key, 'anthropic-version': '2023-06-01' },
    payload: JSON.stringify(Object.assign({ model: P.getProperty('MODEL') || DEFAULT_MODEL, max_tokens: maxTokens || 2000, messages: (history || []).concat([{ role: 'user', content: content }]) }, system ? { system: system } : {}))
  });
  if (res.getResponseCode() !== 200) throw new Error('Claude ha risposto ' + res.getResponseCode() + ': ' + res.getContentText().slice(0, 200));
  return (JSON.parse(res.getContentText()).content || []).filter(c => c.type === 'text').map(c => c.text).join('');
}
function folder_(name) {
  const root = DriveApp.getFolderById(P.getProperty('ROOT_ID'));
  const it = root.getFoldersByName(name);
  return it.hasNext() ? it.next() : root.createFolder(name);
}

/* ---------- estratti conto: pagamenti fissi + proposta di budget ---------- */
function analyze_(req) {
  const dest = folder_('Estratti conto');
  const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const parts = [];
  (req.files || []).slice(0, 12).forEach(f => {
    const name = stamp + ' ' + (req.whoName || '') + ' ' + String(f.name || 'estratto').replace(/[\\/:*?"<>|]/g, ' ');
    if (f.mime === 'application/pdf') {
      dest.createFile(Utilities.newBlob(Utilities.base64Decode(f.data), f.mime, name));
      parts.push({ type: 'document', source: { type: 'base64', media_type: 'application/pdf', data: f.data } });
    } else {
      const txt = String(f.text || '').slice(0, 180000);
      dest.createFile(name, txt, MimeType.PLAIN_TEXT);
      parts.push({ type: 'text', text: 'FILE ' + f.name + ':\n' + txt });
    }
  });
  if (!parts.length) throw new Error('Nessun file');
  const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  parts.push({ type: 'text', text: 'Oggi è ' + today + '. Questi sono estratti conto bancari svizzeri (CSV o PDF) di una persona di una famiglia. ' +
    'Analizza i movimenti e rispondi SOLO con un oggetto JSON compatto, senza altro testo:\n' +
    '{"periodo":"dal ... al ...","mesi":numero di mesi coperti,' +
    '"entrate":[{"nome":"es. Stipendio ETAVIS","media_mensile":numero}],' +
    '"fissi":[{"fornitore":"nome breve","importo":numero (ultimo importo),"ogni_mesi":1|2|3|6|12,"giorno":giorno del mese,"ultimo":"AAAA-MM-GG","addebito_automatico":true se ordine permanente/LSV/eBill automatico,"categoria":"una di: Casa / affitto, Cassa malati, Energia e acqua, Telefono e internet, Auto e leasing, Assicurazioni, Tasse, Serafe e abbonamenti, Spesa e casa, Altro"}],' +
    '"categorie":[{"nome":"stessa lista","media_mensile":numero}],' +
    '"note":"3-5 osservazioni utili in italiano, frasi brevi (es. spese in aumento, abbonamenti doppi, mesi critici)"}\n' +
    'Pagamenti fissi = stesso beneficiario che ritorna con importo simile a intervalli regolari (almeno 2 volte). Escludi i giroconti tra conti propri. Importi positivi in CHF, arrotondati a 2 decimali. Massimo 25 fissi.' });
  const text = callClaude_(parts, 3500);
  const m = text.match(/\{[\s\S]*\}/);
  let result = null;
  try { result = m ? JSON.parse(m[0]) : null; } catch (e) { result = null; }
  if (!result) throw new Error('Risposta non leggibile, riprova con meno mesi');
  return { result: result };
}

/* ---------- chat del budget ----------
   req.summary = situazione attuale (dall'app), req.history = messaggi precedenti [{role,content}], req.question = nuova domanda */
function advice_(req) {
  const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const system = 'Oggi è ' + today + '. Sei il consulente di budget della famiglia di Giuly e Iza, in Svizzera (CHF). Ognuno paga le sue fatture con il proprio stipendio; "Comune" = spese di entrambi. ' +
    'Sei pratico, diretto, concreto, con cifre. Rispondi in italiano, breve (massimo 200 parole salvo richiesta), con **grassetto** e punti elenco. ' +
    'Ricordi tutta la conversazione precedente. Non inventare dati che non ci sono: se mancano, chiedili. Non sei un consulente finanziario autorizzato: niente consigli su investimenti specifici.\n\n' +
    'Quando proponi di CAMBIARE il budget o di creare/modificare un obiettivo di risparmio, aggiungi in fondo alla risposta un blocco:\n' +
    '```json\n{"azioni":[{"tipo":"budget","categoria":"nome categoria","importo":numero al mese,"chi":"Giuly|Iza|Comune"},' +
    '{"tipo":"obiettivo","nome":"es. Vacanze estate","importo":totale da risparmiare,"entro":"AAAA-MM-GG","chi":"Giuly|Iza|Comune","gia_risparmiato":numero}]}\n```\n' +
    'Solo azioni coerenti con quello che la famiglia ha chiesto; la famiglia le conferma con un tocco. Per un obiettivo indica anche nel testo quanto mettere da parte al mese.\n\n' +
    'SITUAZIONE ATTUALE (dati dell\'app):\n' + JSON.stringify(req.summary).slice(0, 60000);
  const history = (req.history || []).slice(-24).map(m => ({ role: m.role === 'assistant' ? 'assistant' : 'user', content: String(m.content || '').slice(0, 4000) }))
    .filter((m, i, a) => m.content && (i === 0 ? m.role === 'user' : true));
  const q = String(req.question || 'Fai il punto della situazione del mese e dammi i consigli principali.').slice(0, 2000);
  return { text: callClaude_(q, 1500, system, history) };
}

/* ---------- calendario di famiglia (Giuly + Iza) ----------
 * Un calendario Google condiviso ("Famiglia"): l'app legge e scrive gli eventi,
 * e gli stessi eventi si vedono in Google Calendar sui telefoni di tutti e due.
 * Per chi è l'evento: tag privato 'who' (id persona, vuoto = tutti) + colore dell'evento.
 */
const FAM_NAME = 'Famiglia';
function famCal_() {
  const id = P.getProperty('FAM_CAL_ID');
  let cal = id ? CalendarApp.getCalendarById(id) : null;
  if (!cal) {
    const name = P.getProperty('FAM_CAL_NAME') || FAM_NAME;
    cal = CalendarApp.getCalendarsByName(name)[0] || CalendarApp.createCalendar(name, { color: CalendarApp.Color.GREEN });
    P.setProperty('FAM_CAL_ID', cal.getId());
  }
  return cal;
}
/** Da eseguire una volta a mano (facoltativo: lo fa anche l'app al primo uso). */
function setupFamiglia() {
  const cal = famCal_();
  Logger.log('Calendario di famiglia: "' + cal.getName() + '" (' + cal.getId() + ')');
  Logger.log('Condividilo con tua moglie da Google Calendar: Impostazioni del calendario > Condividi con persone specifiche > "Apportare modifiche agli eventi".');
}
function dt_(s, t) {
  const [y, m, d] = String(s).split('-').map(Number);
  const [h, mi] = String(t || '0:0').split(':').map(Number);
  return new Date(y, m - 1, d, h || 0, mi || 0);
}
function calList_(req) {
  const cal = famCal_(), tz = Session.getScriptTimeZone();
  const f = (d, x) => Utilities.formatDate(d, tz, x);
  const evs = cal.getEvents(dt_(req.from), dt_(req.to)).map(ev => {
    const all = ev.isAllDayEvent();
    const s = all ? ev.getAllDayStartDate() : ev.getStartTime();
    let e = all ? ev.getAllDayEndDate() : ev.getEndTime();
    if (all) e = new Date(e.getTime() - 12 * 3600 * 1000); // fine esclusiva -> ultimo giorno
    return {
      id: ev.getId(), title: ev.getTitle(), all: all,
      sd: f(s, 'yyyy-MM-dd'), st: all ? '' : f(s, 'HH:mm'),
      ed: f(e, 'yyyy-MM-dd'), et: all ? '' : f(e, 'HH:mm'),
      loc: ev.getLocation() || '', notes: ev.getDescription() || '',
      who: ev.getTag('who') || '', rec: ev.isRecurringEvent(),
      rem: (ev.getPopupReminders() || [])[0] ?? -1
    };
  });
  return { events: evs, cal: cal.getName() };
}
function calSave_(req) {
  const e = req.ev || {};
  if (!e.title || !e.sd) throw new Error('Titolo e data obbligatori');
  const cal = famCal_();
  const all = !e.st;
  const start = dt_(e.sd, e.st);
  let end = all ? dt_(e.ed && e.ed >= e.sd ? e.ed : e.sd) : dt_(e.ed || e.sd, e.et || '');
  if (all) end = new Date(end.getFullYear(), end.getMonth(), end.getDate() + 1); // fine esclusiva
  else if (!e.et || end <= start) end = new Date(start.getTime() + 60 * 60000);  // default 1 ora
  const opts = { description: e.notes || '', location: e.loc || '' };
  let ev;
  if (e.id) {
    if (e.rec) {
      ev = cal.getEventSeriesById(e.id);
      if (!ev) throw new Error('Evento non trovato (forse cancellato in Google Calendar)');
    } else {
      ev = cal.getEventById(e.id);
      if (!ev) throw new Error('Evento non trovato (forse cancellato in Google Calendar)');
      if (all) ev.setAllDayDates(start, end); else ev.setTime(start, end);
    }
    ev.setTitle(e.title); ev.setDescription(opts.description); ev.setLocation(opts.location);
  } else if (e.rep) {
    const r = CalendarApp.newRecurrence();
    const rule = e.rep === 'W' ? r.addWeeklyRule() : e.rep === 'M' ? r.addMonthlyRule() : r.addYearlyRule();
    if (e.until) rule.until(dt_(e.until, '23:59'));
    ev = all ? cal.createAllDayEventSeries(e.title, start, r, opts) : cal.createEventSeries(e.title, start, end, r, opts);
  } else {
    ev = all ? cal.createAllDayEvent(e.title, start, end, opts) : cal.createEvent(e.title, start, end, opts);
  }
  ev.setTag('who', e.who || '');
  if (e.color) ev.setColor(String(e.color));
  ev.removeAllReminders();
  if (Number(e.rem) >= 0) ev.addPopupReminder(Number(e.rem));
  return { id: ev.getId() };
}
function calDel_(req) {
  const cal = famCal_();
  if (req.rec) { const s = cal.getEventSeriesById(req.id); if (s) s.deleteEventSeries(); }
  else { const ev = cal.getEventById(req.id); if (ev) ev.deleteEvent(); }
  return {};
}
