/**
 * Conti di Casa — backend Google Apps Script
 * Drive (foto/PDF), Sheets (elenco fatture), Calendar (allarmi), Claude API (lettura documenti).
 *
 * Proprietà dello script (Impostazioni progetto > Proprietà script):
 *   ANTHROPIC_API_KEY  chiave della Claude Console (obbligatoria)
 *   APP_TOKEN          codice di accesso dell'app, scelto da te (obbligatorio)
 *   MODEL              facoltativo, default claude-sonnet-5-5
 *   FS_URL / FS_USER / FS_PASS   facoltativi: accesso API FusionSolar (Northbound), riserva per l'energia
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
    // Home Assistant manda i dati energia con un codice suo (ENERGY_TOKEN), che vale solo per questo
    if (req.action === 'energyPush' && P.getProperty('ENERGY_TOKEN') && req.token === P.getProperty('ENERGY_TOKEN')) return json_(Object.assign({ ok: true }, energyPush_(req)));
    if (!tok || req.token !== tok) return json_({ ok: false, error: 'Codice di accesso errato' });
    const fn = { docRead: docRead_, list: list_, save: save_, read: read_, discard: discard_, photo: photo_, analyze: analyze_, advice: advice_, calList: calList_, calSave: calSave_, calDel: calDel_, energy: energy_, energyPush: energyPush_, energyRefresh: energyRefresh_ }[req.action];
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
  if (b.kind === 'docu') { b.eventId = syncDocEvents_(b, old); fileHomeDocs_(b); }
  else { b.eventId = syncEvent_(b, old); fileDocs_(b); }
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
  // foto: legge le immagini singole ad alta risoluzione, non il PDF salvato
  const r = askClaude_(req.data, mime, (req.imgs || []).slice(0, 8), req.known);
  return { doc: doc, fields: r.fields, error: r.error };
}

/* foto annullata o doppia: nel cestino, ma solo se è ancora in "_In arrivo" e nessuna fattura la usa */
function discard_(req) {
  const id = String(req.id || '');
  if (!id) return { done: false };
  const inbox = inbox_(DriveApp.getFolderById(P.getProperty('ROOT_ID'))).getId();
  const nuovi = homeDocFolder_('_Nuovi').getId();
  const f = DriveApp.getFileById(id), ps = f.getParents();
  let ok = false;
  while (ps.hasNext()) { const p = ps.next().getId(); if (p === inbox || p === nuovi) ok = true; }
  if (!ok || list_().bills.some(b => (b.docs || []).some(d => d.id === id))) return { done: false };
  f.setTrashed(true);
  return { done: true };
}

function storeDoc_(bytes, mime, hint) {
  const root = DriveApp.getFolderById(P.getProperty('ROOT_ID'));
  const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH-mm-ss');
  const ext = mime === 'application/pdf' ? '.pdf' : mime === 'image/png' ? '.png' : '.jpg';
  const file = inbox_(root).createFile(Utilities.newBlob(bytes, mime, stamp + (hint ? ' ' + hint : '') + ext));
  return { id: file.getId(), url: file.getUrl(), at: stamp.slice(0, 10), mime: mime };
}

/* se Claude è occupato (429/5xx) riprova due volte invece di lasciare la fattura non letta */
function claudeFetch_(opt) {
  let res;
  for (let i = 0; i < 3; i++) {
    res = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', opt);
    const c = res.getResponseCode();
    if (c !== 429 && c < 500) break;
    if (i < 2) Utilities.sleep(2000 * (i + 1));
  }
  return res;
}

/* campi per i documenti che non sono fatture (assicurazioni, terzo pilastro…) e regola sui parametri */
function docKeys_(known) {
  return { keys: '"titolo":"nome breve e chiaro del contratto o documento, es. \'Assicurazione auto AXA\', \'Terzo pilastro Swiss Life\'","categoria":"una di: ' + DOC_CATS.join(', ') + '",' +
    '"persona":"nome della persona a cui si riferisce, se scritto","numero_polizza":"numero di polizza, contratto o conto previdenza","valido_dal":"AAAA-MM-GG da quando valgono i parametri scritti",' +
    '"parametri":"elenco [{\\"nome\\":\\"...\\",\\"valore\\":\\"...\\"}] dei dati che definiscono il contratto, massimo 15: premio, franchigia, coperture, somme assicurate, saldo, versamento annuo, beneficiari. Mai dati di pagamento. [] se non ce ne sono"',
    known: Array.isArray(known) && known.length ? 'Schede già esistenti (f fornitore, p polizza, n nomi dei parametri): ' + JSON.stringify(known).slice(0, 6000) + '. Se il documento riguarda una di queste, usa esattamente gli stessi nomi dei parametri.\n' : '' };
}

function askClaude_(b64, mime, imgs, known) {
  const dk = docKeys_(known);
  const key = P.getProperty('ANTHROPIC_API_KEY');
  if (!key) return { fields: null, error: 'Chiave Claude mancante' };
  const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const prompt = 'Oggi è ' + today + '. Sei un lettore di fatture svizzere. Il documento allegato può essere da pagare (fattura, richiamo/sollecito/Mahnung/rappel, piano di pagamento) oppure solo informativo (polizza, modifica di assicurazione, ricapitolazione del terzo pilastro, estratto, attestato, comunicazione), in italiano, tedesco o francese.\n' +
    'La foto può essere storta, ruotata, in ombra o su più pagine: guarda tutto, anche la polizza QR in fondo. ' +
    '"fornitore" è chi riceve i soldi, mai il cliente a cui è indirizzata. "tipo" è richiamo solo se il documento stesso è un richiamo: una fattura normale che cita eventuali spese di sollecito resta fattura. ' +
    '"tipo" è documento se il foglio non chiede un pagamento, anche se contiene importi, premi o saldi. ' +
    'Se un dato non si legge bene lascia vuoto, non indovinare.\n' +
    (imgs && imgs.length ? 'Le immagini sono lo stesso documento: pagine in ordine, oppure la pagina intera seguita dagli ingrandimenti della metà alta e della metà bassa.\n' : '') +
    'Procedi in due passi. PASSO 1: trascrivi in breve, esattamente come scritti, intestazione di chi emette, titolo del documento, date, numeri (fattura, cliente, fattura precedente), righe dei totali e delle spese, termine di pagamento, dati della polizza QR. ' +
    'Se il documento chiede di pagare una fattura precedente, cerca il numero e la data di quella. Ricontrolla che importo, IBAN e scadenza coincidano nelle varie parti del foglio.\n' +
    dk.known + 'PASSO 2: chiudi con un oggetto JSON con queste chiavi (stringa vuota se manca), e niente dopo:\n' +
    '{"fornitore":"nome di chi emette","iban":"IBAN o QR-IBAN senza spazi","importo":"totale da pagare, numero con punto decimale","valuta":"CHF/EUR",' +
    '"scadenza":"AAAA-MM-GG; se c\'è solo \'pagabile entro N giorni\' calcolala dalla data documento; per un documento non da pagare: fine validità o vuoto","data_documento":"AAAA-MM-GG",' +
    '"numero_fattura":"numero di questo documento","riferimento":"numero di riferimento QR/RF/ESR senza spazi","tipo":"fattura | richiamo | piano_pagamento | documento | altro",' +
    '"fattura_originale":"se è un richiamo: numero della fattura originale","spese_sollecito":"numero o vuoto","descrizione":"per cosa è, massimo 8 parole","testo":"frasi chiave, massimo 30 parole",' +
    '"rate":"se piano di pagamento: elenco [{\\"scadenza\\":\\"AAAA-MM-GG\\",\\"importo\\":\\"...\\"}], altrimenti []",' + dk.keys + '}';
  const parts = imgs && imgs.length
    ? imgs.map(d => ({ type: 'image', source: { type: 'base64', media_type: 'image/jpeg', data: d } }))
    : [mime === 'application/pdf'
      ? { type: 'document', source: { type: 'base64', media_type: mime, data: b64 } }
      : { type: 'image', source: { type: 'base64', media_type: mime, data: b64 } }];
  const res = claudeFetch_({
    method: 'post', muteHttpExceptions: true, contentType: 'application/json',
    headers: { 'x-api-key': key, 'anthropic-version': '2023-06-01' },
    payload: JSON.stringify({ model: P.getProperty('MODEL') || DEFAULT_MODEL, max_tokens: 4000, messages: [{ role: 'user', content: parts.concat([{ type: 'text', text: prompt }]) }] })
  });
  if (res.getResponseCode() !== 200) return { fields: null, error: 'Claude ha risposto ' + res.getResponseCode() + ': ' + res.getContentText().slice(0, 200) };
  const text = (JSON.parse(res.getContentText()).content || []).filter(c => c.type === 'text').map(c => c.text).join('');
  const m = text.match(/\{\s*"fornitore"[\s\S]*\}/) || text.match(/\{[\s\S]*\}/);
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
          if (r.fields && f.tipo === 'documento') { // non è da pagare: va tra i documenti di casa
            const pp = {};
            (Array.isArray(f.parametri) ? f.parametri : []).forEach(x => { if (x && x.nome && x.valore) pp[String(x.nome)] = String(x.valore); });
            const oggi = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
            const okd = v => /^\d{4}-\d{2}-\d{2}$/.test(v || '') ? v : '';
            saveOne_({ id: 'm' + msg.getId() + '-' + i, kind: 'docu', st: 'doc', cred: f.titolo || msg.getSubject(), amt: 0, due: okd(f.scadenza), who: '', hist: [],
              txt: JSON.stringify({ cat: DOC_CATS.includes(f.categoria) ? f.categoria : 'Altro', note: f.descrizione || '', avviso: 30, wallet: false, forn: f.fornitore || '', pol: f.numero_polizza || '',
                ver: Object.keys(pp).length ? [{ dal: okd(f.valido_dal) || okd(f.data_documento) || oggi, at: oggi, doc: doc.id, p: pp }] : [] }),
              docs: [Object.assign(doc, { label: 'Documento' })] });
            n++;
            return;
          }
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
      who: ev.getTag('who') || '', cat: ev.getTag('cat') || '', rec: ev.isRecurringEvent(),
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
  ev.setTag('cat', e.cat || '');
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

/* ---------- Energia: fotovoltaico di casa ----------
 * Il telefono non si collega mai a casa. Due fonti, entrambe verso Google:
 *  1. Home Assistant (a casa) manda i dati ogni 5 minuti con action 'energyPush' e il codice ENERGY_TOKEN.
 *  2. Riserva: Google legge da solo FusionSolar (cloud Huawei) ogni ora con l'account API (Northbound).
 * L'app chiede 'energy' e riceve il dato più fresco, con ora e fonte.
 * Convenzioni: kW istantanei; grid > 0 = prelievo dalla rete, < 0 = immissione; kWh per i totali del giorno.
 */
const EN_SHEET = 'Energia';
const num_ = v => (v === '' || v == null || isNaN(Number(v))) ? null : Math.round(Number(v) * 1000) / 1000;

function setupEnergia() {
  if (!P.getProperty('ENERGY_TOKEN')) P.setProperty('ENERGY_TOKEN', Utilities.getUuid().replace(/-/g, ''));
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'fsPull').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('fsPull').timeBased().everyHours(1).create();
  enSheet_();
  Logger.log('Codice per Home Assistant (ENERGY_TOKEN): ' + P.getProperty('ENERGY_TOKEN'));
  Logger.log('URL da usare in Home Assistant: quello della web app (Gestisci deployment).');
  if (P.getProperty('FS_USER')) { fsPull(); Logger.log('FusionSolar: ' + (P.getProperty('ENERGY_FS') || 'nessun dato (vedi FS_ERR: ' + P.getProperty('FS_ERR') + ')')); }
  else Logger.log('FusionSolar non configurato: aggiungi FS_USER, FS_PASS (e FS_URL se diverso da https://eu5.fusionsolar.huawei.com).');
}
function enSheet_() {
  const ss = SpreadsheetApp.openById(P.getProperty('SHEET_ID'));
  let sh = ss.getSheetByName(EN_SHEET);
  if (!sh) { sh = ss.insertSheet(EN_SHEET); sh.appendRow(['ora', 'fonte', 'produzione kW', 'consumo kW', 'rete kW', 'wallbox kW', 'prodotti oggi kWh']); sh.setFrozenRows(1); }
  return sh;
}
function enStore_(key, d) {
  d.at = new Date().toISOString();
  P.setProperty(key, JSON.stringify(d));
  const last = Number(P.getProperty('EN_ROW_AT') || 0);
  if (Date.now() - last >= 14 * 60000) { // storico: una riga ogni ~15 minuti
    enSheet_().appendRow([new Date(), d.src, d.pv, d.load, d.grid, d.wb, d.pvDay]);
    P.setProperty('EN_ROW_AT', String(Date.now()));
  }
  return d;
}
function energyPush_(req) {
  const v = req.data || {};
  const d = { src: 'ha', pv: num_(v.pv), load: num_(v.load), grid: num_(v.grid), wb: num_(v.wb), pvDay: num_(v.pvDay), gridInDay: num_(v.gridInDay), gridOutDay: num_(v.gridOutDay), batt: num_(v.batt) };
  if (d.load == null && d.pv != null && d.grid != null) d.load = num_(d.pv + d.grid);
  enStore_('ENERGY_HA', d);
  return { stored: true };
}
function energy_() {
  const get = k => { try { return JSON.parse(P.getProperty(k) || 'null'); } catch (e) { return null; } };
  const ha = get('ENERGY_HA'), fs = get('ENERGY_FS');
  const age = d => d ? (Date.now() - new Date(d.at).getTime()) / 60000 : 1e9;
  let now = null;
  if (ha && age(ha) <= 20) now = ha;                 // Home Assistant fresco: è il dato migliore
  else if (ha || fs) now = age(ha) <= age(fs) ? ha : fs;
  // storico ultime 24 ore
  let hist = [];
  try {
    const sh = SpreadsheetApp.openById(P.getProperty('SHEET_ID')).getSheetByName(EN_SHEET);
    if (sh && sh.getLastRow() > 1) {
      const n = Math.min(120, sh.getLastRow() - 1), from = Date.now() - 24 * 3600e3;
      hist = sh.getRange(sh.getLastRow() - n + 1, 1, n, 7).getValues()
        .filter(r => r[0] instanceof Date && r[0].getTime() >= from)
        .map(r => ({ t: r[0].toISOString(), pv: num_(r[2]), load: num_(r[3]), grid: num_(r[4]) }));
    }
  } catch (e) {}
  return { now: now, ha: ha ? ha.at : '', fs: fs ? fs.at : '', fsOn: !!P.getProperty('FS_USER'), haOn: !!P.getProperty('ENERGY_TOKEN'), fsErr: P.getProperty('FS_ERR') || '', hist: hist };
}
function energyRefresh_() { fsPull(); return energy_(); }

/* FusionSolar Northbound API (limiti: pochi accessi all'ora, per questo solo ogni ora) */
function fsCall_(path, body, retry) {
  const base = (P.getProperty('FS_URL') || 'https://eu5.fusionsolar.huawei.com').replace(/\/$/, '');
  let tok = CacheService.getScriptCache().get('FS_TOK');
  if (!tok) tok = fsLogin_(base);
  const r = UrlFetchApp.fetch(base + path, { method: 'post', contentType: 'application/json', payload: JSON.stringify(body || {}), headers: { 'XSRF-TOKEN': tok }, muteHttpExceptions: true });
  const j = JSON.parse(r.getContentText() || '{}');
  if (j.failCode === 305 && !retry) { CacheService.getScriptCache().remove('FS_TOK'); return fsCall_(path, body, true); }
  if (!j.success) throw new Error('FusionSolar ' + path + ': ' + (j.message || j.failCode || r.getResponseCode()));
  return j.data;
}
function fsLogin_(base) {
  const r = UrlFetchApp.fetch(base + '/thirdData/login', { method: 'post', contentType: 'application/json', payload: JSON.stringify({ userName: P.getProperty('FS_USER'), systemCode: P.getProperty('FS_PASS') }), muteHttpExceptions: true });
  const j = JSON.parse(r.getContentText() || '{}');
  if (!j.success) throw new Error('Login FusionSolar non riuscito: ' + (j.message || j.failCode || r.getResponseCode()));
  const h = r.getAllHeaders();
  let tok = h['xsrf-token'] || h['XSRF-TOKEN'] || '';
  if (!tok) { const c = [].concat(h['Set-Cookie'] || h['set-cookie'] || []).join(';'); const m = c.match(/XSRF-TOKEN=([^;]+)/i); tok = m ? m[1] : ''; }
  if (!tok) throw new Error('FusionSolar: token mancante dopo il login');
  CacheService.getScriptCache().put('FS_TOK', tok, 25 * 60);
  return tok;
}
function fsPull() {
  if (!P.getProperty('FS_USER')) return;
  try {
    let st = P.getProperty('FS_STATION');
    if (!st) {
      let d;
      try { d = fsCall_('/thirdData/stations', { pageNo: 1 }); st = d && d.list && d.list[0] && d.list[0].plantCode; } catch (e) {}
      if (!st) { d = fsCall_('/thirdData/getStationList', {}); st = d && d[0] && d[0].stationCode; }
      if (!st) throw new Error('nessun impianto visibile con questo account API');
      P.setProperty('FS_STATION', st);
    }
    let devs = JSON.parse(P.getProperty('FS_DEVS') || 'null');
    if (!devs) {
      const list = fsCall_('/thirdData/getDevList', { stationCodes: st }) || [];
      const inv = list.find(x => x.devTypeId === 1 || x.devTypeId === 38), met = list.find(x => x.devTypeId === 17 || x.devTypeId === 47);
      devs = { inv: inv ? [inv.id, inv.devTypeId] : null, met: met ? [met.id, met.devTypeId] : null };
      P.setProperty('FS_DEVS', JSON.stringify(devs));
    }
    const d = { src: 'fs', pv: null, load: null, grid: null, wb: null, pvDay: null };
    const sk = fsCall_('/thirdData/getStationRealKpi', { stationCodes: st });
    if (sk && sk[0] && sk[0].dataItemMap) d.pvDay = num_(sk[0].dataItemMap.day_power);
    if (devs.inv) { const k = fsCall_('/thirdData/getDevRealKpi', { devIds: String(devs.inv[0]), devTypeId: devs.inv[1] }); if (k && k[0]) d.pv = num_(k[0].dataItemMap.active_power); }
    if (devs.met) { const k = fsCall_('/thirdData/getDevRealKpi', { devIds: String(devs.met[0]), devTypeId: devs.met[1] }); if (k && k[0]) d.grid = num_(-Number(k[0].dataItemMap.active_power)); } // contatore Huawei: + = immissione
    if (d.pv != null && d.grid != null) d.load = num_(d.pv + d.grid);
    enStore_('ENERGY_FS', d);
    P.deleteProperty('FS_ERR');
  } catch (e) {
    P.setProperty('FS_ERR', new Date().toISOString().slice(0, 16) + ' ' + String(e.message || e));
  }
}


/* ---------- Documenti di casa (ricette, abbonamenti, passaporti, garanzie…) ----------
   Riga nel foglio con kind 'docu', st 'doc' (attivo) o 'del' (archiviato).
   cred = titolo, due = scadenza, who = persona, txt = JSON {cat, note, avviso (giorni prima)}.
   PDF su Drive in "Documenti di casa/<categoria>". Con una scadenza: nel calendario Famiglia
   un evento il giorno della scadenza e uno "Da rinnovare" N giorni prima. */
const HOME_DOCS = 'Documenti di casa';
const DOC_CATS = ['Identità','Salute','Abbonamenti','Auto','Casa','Assicurazioni','Previdenza','Scuola e figli','Garanzie','Lavoro','Altro'];

function homeDocFolder_(cat, forn) {
  const base = folder_(HOME_DOCS);
  const name = String(cat || 'Altro').replace(/[\\/:*?"<>|]/g, ' ').trim() || 'Altro';
  const it = base.getFoldersByName(name);
  const cf = it.hasNext() ? it.next() : base.createFolder(name);
  const fn = String(forn || '').replace(/[\\/:*?"<>|]/g, ' ').trim().slice(0, 80);
  if (!fn) return cf;
  const fi = cf.getFoldersByName(fn);
  return fi.hasNext() ? fi.next() : cf.createFolder(fn); // tipo / fornitore
}
function docMeta_(b) { try { return JSON.parse(b.txt || '{}') || {}; } catch (e) { return {}; } }

function docRead_(req) {
  const mime = req.mime === 'application/pdf' ? 'application/pdf' : 'image/jpeg';
  const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH-mm-ss');
  const file = homeDocFolder_('_Nuovi').createFile(Utilities.newBlob(Utilities.base64Decode(req.data), mime, stamp + (mime === 'application/pdf' ? '.pdf' : '.jpg')));
  const doc = { id: file.getId(), url: file.getUrl(), at: stamp.slice(0, 10), mime: mime };
  if (req.noRead) return { doc: doc, fields: null };
  const today = stamp.slice(0, 10);
  const dk = docKeys_(req.known);
  const prompt = 'Oggi è ' + today + '. ' + dk.known + 'Il documento allegato è un documento di una famiglia svizzera (ricetta medica, abbonamento, passaporto o carta d\'identità, patente, polizza, garanzia, certificato, contratto, pagella…), in italiano, tedesco, francese o inglese.\n' +
    'Rispondi SOLO con un oggetto JSON, senza altro testo (stringa vuota se manca):\n' +
    '{"titolo":"nome breve e chiaro, es. \'Passaporto Giuly\', \'Abbonamento Arcobaleno\', \'Ricetta Dr. Rossi\'",' +
    '"categoria":"una di: ' + DOC_CATS.join(', ') + '","persona":"nome della persona a cui si riferisce, se scritto",' +
    '"scadenza":"AAAA-MM-GG: data di scadenza o di fine validità; per una ricetta senza scadenza scritta lascia vuoto",' +
    '"avviso_giorni":"quanti giorni prima conviene essere avvisati: passaporto/identità 180, patente 90, abbonamento 14, ricetta 7, garanzia 30, altro 30",' +
    '"note":"cosa contiene, massimo 25 parole (numeri utili come n. documento o n. abbonamento)",' +
    '"fornitore":"chi emette il documento","data_documento":"AAAA-MM-GG",' + dk.keys.slice(dk.keys.indexOf('"numero_polizza"')) + '}';
  const part = mime === 'application/pdf'
    ? { type: 'document', source: { type: 'base64', media_type: mime, data: req.data } }
    : { type: 'image', source: { type: 'base64', media_type: mime, data: req.data } };
  try {
    const text = callClaude_([part, { type: 'text', text: prompt }], 2500);
    const m = text.match(/\{[\s\S]*\}/);
    return { doc: doc, fields: m ? JSON.parse(m[0]) : null, error: m ? '' : 'Risposta non leggibile' };
  } catch (e) { return { doc: doc, fields: null, error: String(e.message || e) }; }
}

function fileHomeDocs_(b) {
  const meta = docMeta_(b);
  (b.docs || []).forEach((d, i) => {
    try {
      const f = DriveApp.getFileById(d.id);
      const folder = homeDocFolder_(meta.cat, meta.forn);
      const parents = f.getParents();
      if (!parents.hasNext() || parents.next().getId() !== folder.getId()) f.moveTo(folder);
      const ext = (f.getName().match(/\.\w+$/) || ['.pdf'])[0];
      f.setName([b.cred, (meta.ver || []).length && d.at ? 'del ' + d.at : (b.due ? 'scad. ' + b.due : ''), (b.docs.length > 1 && !(meta.ver || []).length ? String(i + 1) : '')].filter(Boolean).join(' - ') + ext);
      d.filed = true;
    } catch (e) { /* file non trovato: resta il riferimento */ }
  });
}

/* eventId = "idScadenza|idAvviso" */
function syncDocEvents_(b, old) {
  const cal = famCal_();
  const ids = String((old && old.eventId) || b.eventId || '').split('|');
  ids.forEach(id => { if (!id) return; try { const ev = cal.getEventById(id); if (ev) ev.deleteEvent(); } catch (e) {} });
  if (b.st !== 'doc' || !/^\d{4}-\d{2}-\d{2}$/.test(String(b.due || ''))) return '';
  const meta = docMeta_(b), who = b.whoName ? ' (' + b.whoName + ')' : '';
  const day = dt_(b.due), desc = [meta.note || '', (b.docs && b.docs[0] && b.docs[0].url) || ''].filter(Boolean).join('\n');
  const evS = cal.createAllDayEvent('Scade: ' + b.cred + who, day, { description: desc });
  evS.removeAllReminders(); evS.addPopupReminder(15 * 60); // il giorno prima alle 9
  evS.setTag('cat', 'Documenti'); evS.setTag('who', b.who || '');
  const n = Number(meta.avviso) || 0;
  let evA = null;
  if (n > 0) {
    const a = new Date(day.getTime() - n * 864e5);
    if (a > new Date()) {
      evA = cal.createAllDayEvent('Da rinnovare: ' + b.cred + who + ' — scade il ' + Utilities.formatDate(day, Session.getScriptTimeZone(), 'dd.MM.yyyy'), a, { description: desc });
      evA.removeAllReminders(); evA.addPopupReminder(15 * 60);
      evA.setTag('cat', 'Documenti'); evA.setTag('who', b.who || '');
    }
  }
  return evS.getId() + '|' + (evA ? evA.getId() : '');
}
