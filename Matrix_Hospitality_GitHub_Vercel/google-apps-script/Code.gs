/** Eseguire setup() una volta dall'editor, poi distribuire come Web App. */
const HEADERS = ['Data UTC', 'ID richiesta', 'Nome e cognome', 'Struttura', 'Telefono', 'Email', 'CAP', 'Messaggio', 'Consenso ricontatto', 'Consenso newsletter', 'Versione modulo', 'URL informativa'];
const FORM_VERSION = 'hospitality-2026-12-10';
const PRIVACY_URL = 'https://www.iubenda.com/privacy-policy/94408855/legal';

function setup() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('SPREADSHEET_ID')) {
    console.log('Foglio già configurato: https://docs.google.com/spreadsheets/d/' + props.getProperty('SPREADSHEET_ID'));
    return;
  }
  const book = SpreadsheetApp.create('Matrix Hospitality – Richieste');
  const sheet = book.getSheets()[0];
  sheet.setName('Richieste');
  sheet.appendRow(HEADERS);
  sheet.setFrozenRows(1);
  props.setProperty('SPREADSHEET_ID', book.getId());
  console.log(book.getUrl());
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
    const allowed = ['full_name','organization','phone','email','postal_code','message','contact_consent','newsletter_consent','request_id','website'];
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
    return page_('Richiesta ricevuta', 'Grazie! La tua richiesta è stata salvata. Puoi chiudere questa scheda e tornare alla landing.');
  } catch (error) {
    // Non registrare dati personali né dettagli della richiesta nei log.
    return page_('Esito non confermato', 'Non possiamo confermare il salvataggio. Torna alla scheda originale e riprova senza modificare i campi. Se il problema persiste, contatta Matrix ai recapiti della landing.');
  } finally {
    if (lock && lock.hasLock()) lock.releaseLock();
  }
}

function page_(title, message) {
  // Solo testi interni costanti: nessun dato dell'utente viene inserito nell'HTML.
  return HtmlService.createHtmlOutput('<!doctype html><html lang="it"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>Matrix Hospitality</title></head><body style="margin:0;background:#f2eee8;color:#222321;font:16px/1.7 Arial,sans-serif"><main style="max-width:640px;margin:12vh auto;padding:32px"><h1 style="font-family:Georgia,serif;font-weight:400">' + title + '</h1><p>' + message + '</p></main></body></html>');
}
