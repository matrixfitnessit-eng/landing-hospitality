/** Eseguire setup() una volta dall'editor, poi distribuire come Web App. */
const HEADERS = ['Data UTC', 'ID richiesta', 'Nome e cognome', 'Struttura', 'Telefono', 'Email', 'CAP', 'Messaggio', 'Consenso ricontatto', 'Consenso newsletter', 'Versione modulo', 'URL informativa'];
const FORM_VERSION = 'hospitality-2026-12-10';
const PRIVACY_URL = 'https://www.iubenda.com/privacy-policy/94408855/legal';

function setup() {
  const book = SpreadsheetApp.getActiveSpreadsheet();
  if (!book) throw new Error('Apri Apps Script da Estensioni nel Google Foglio esistente.');
  const props = PropertiesService.getScriptProperties();
  let sheet = book.getSheetByName('Richieste');
  if (!sheet) sheet = book.insertSheet('Richieste');
  if (sheet.getLastRow() === 0) sheet.appendRow(HEADERS);
  else if (JSON.stringify(sheet.getRange(1,1,1,HEADERS.length).getValues()[0]) !== JSON.stringify(HEADERS)) {
    throw new Error('Il tab Richieste ha intestazioni diverse. Nessun dato sovrascritto: rinominalo prima di eseguire setup.');
  }
  sheet.setFrozenRows(1);
  props.setProperty('SPREADSHEET_ID', book.getId());
  if (!props.getProperty('SERVER_SECRET')) props.setProperty('SERVER_SECRET', Utilities.getUuid() + Utilities.getUuid());
  console.log('Configurato il file esistente. Copia SERVER_SECRET da Impostazioni progetto > Proprietà script nelle variabili Vercel.');
}

function doGet() {
  return page_('Modulo attivo', 'Invia la richiesta dalla landing Matrix Hospitality.');
}

function doPost(e) {
  let lock;
  try {
    if (!e || !e.postData || e.postData.length > 24000 ||
        !/^application\/x-www-form-urlencoded(?:;|$)/i.test(e.postData.type)) {
      return page_('Richiesta non valida', 'Torna alla landing e controlla i campi.');
    }
    const p = e.parameter || {};
    const secret = PropertiesService.getScriptProperties().getProperty('SERVER_SECRET');
    if (!secret || p.server_secret !== secret) return page_('Non autorizzato', 'Richiesta non autorizzata.');
    const allowed = ['full_name','organization','phone','email','postal_code','message','contact_consent','newsletter_consent','request_id','website','server_secret'];
    if (Object.keys(e.parameters || {}).some(k => !allowed.includes(k) || e.parameters[k].length !== 1)) {
      return page_('Richiesta non valida', 'Torna alla landing e controlla i campi.');
    }
    const values = {};
    const limits = {full_name:120, organization:180, phone:40, email:254, postal_code:20, message:3000};
    for (const key of Object.keys(limits)) {
      values[key] = String(p[key] || '').trim();
      if (values[key].length > limits[key] || (key !== 'message' && !values[key]) || /[\u0000-\u0008\u000b\u000c\u000e-\u001f]/.test(values[key])) {
        return page_('Controlla i dati', 'Completa i campi obbligatori e rispetta la lunghezza massima.');
      }
    }
    if (p.website || p.contact_consent !== 'yes' ||
        (p.newsletter_consent && p.newsletter_consent !== 'yes') ||
        !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(values.email) ||
        !/^[0-9a-f]{8}-[0-9a-f]{4}-4[0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/i.test(p.request_id || '')) {
      return page_('Controlla i dati', 'Richiesta non accettata. Torna alla landing e controlla i campi e il consenso al ricontatto.');
    }
    const id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
    if (!id) throw new Error('SETUP_REQUIRED');
    lock = LockService.getScriptLock();
    if (!lock.tryLock(10000)) throw new Error('BUSY');
    const sheet = SpreadsheetApp.openById(id).getSheetByName('Richieste');
    if (!sheet || JSON.stringify(sheet.getRange(1,1,1,HEADERS.length).getValues()[0]) !== JSON.stringify(HEADERS)) throw new Error('SCHEMA');
    if (sheet.getLastRow() > 1 && sheet.getRange(2,2,sheet.getLastRow()-1,1).createTextFinder(p.request_id).matchEntireCell(true).findNext()) {
      return page_('Richiesta già ricevuta', 'La richiesta con questo identificativo è già presente. Grazie!');
    }
    // Testo esplicito: preserva zeri iniziali e + e impedisce formule in Sheets.
    const safe = value => value ? "'" + value : '';
    sheet.appendRow([new Date().toISOString(), p.request_id, ...Object.keys(limits).map(k => safe(values[k])), 'Sì', p.newsletter_consent === 'yes' ? 'Sì' : 'No', FORM_VERSION, PRIVACY_URL]);
    SpreadsheetApp.flush();
    return page_('Richiesta ricevuta', 'Grazie! La tua richiesta è stata salvata.');
  } catch (error) {
    // Non registrare dati personali né dettagli della richiesta nei log.
    return page_('Esito non confermato', 'Non possiamo confermare il salvataggio. Riprova senza modificare i campi. Se il problema persiste, contatta Matrix ai recapiti della landing.');
  } finally {
    if (lock && lock.hasLock()) lock.releaseLock();
  }
}

function page_(title, message) {
  const ok = title === 'Richiesta ricevuta' || title === 'Richiesta già ricevuta';
  const code = ok ? 'saved' : (title === 'Controlla i dati' || title === 'Richiesta non valida' ? 'validation' : 'error');
  return ContentService.createTextOutput(JSON.stringify({ok, code, message})).setMimeType(ContentService.MimeType.JSON);
}
