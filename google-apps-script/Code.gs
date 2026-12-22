/**
 * Backend del secondo biglietto (Google Fogli + notifica email).
 *
 * COME SI INSTALLA (5 minuti, tutto dal proprio account Google):
 * 1. Apri https://sheets.new e crea un foglio Google vuoto.
 *    Dagli il nome che preferisci (per esempio "Biglietti Geolier").
 * 2. Nel foglio: menu "Estensioni" -> "Apps Script".
 * 3. Cancella il codice presente, incolla tutto questo file e salva.
 * 4. In alto a destra premi "Distribuisci" -> "Nuova distribuzione".
 * 5. Tipo: "Applicazione web".
 *    - Esegui come: "Me" (il tuo account)
 *    - Chi ha accesso: "Chiunque"
 *    Premi "Distribuisci" e autorizza le autorizzazioni richieste
 *    (Fogli Google e invio email).
 * 6. Copia l'URL dell'applicazione web (finisce con /exec) e incollalo
 *    in index.html nella costante SHEETS_URL.
 *
 * Cosa fa:
 * - Ogni invio del secondo biglietto aggiunge una riga al foglio "Biglietti".
 * - Ogni invio manda anche una email di notifica al proprietario dello script.
 */

// Opzionale: se vuoto usa il foglio a cui lo script e' collegato.
const SPREADSHEET_ID = '';
const NOME_FOGLIO = 'Biglietti';
// Opzionale: se vuoto la notifica va all'email del proprietario dello script.
const NOTIFY_EMAIL = '';

function doPost(e) {
  try {
    const dati = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const nome = pulisci(dati.nome).slice(0, 60);
    const cognome = pulisci(dati.cognome).slice(0, 60);
    const dataNascita = pulisci(dati.dataNascita).slice(0, 10);

    if (nome.length < 2 || cognome.length < 2) {
      return risposta({ ok: false, errore: 'Nome o cognome non validi.' });
    }
    if (!dataValida(dataNascita)) {
      return risposta({ ok: false, errore: 'Data di nascita non valida.' });
    }

    const ss = SPREADSHEET_ID
      ? SpreadsheetApp.openById(SPREADSHEET_ID)
      : SpreadsheetApp.getActiveSpreadsheet();
    if (!ss) return risposta({ ok: false, errore: 'Foglio non trovato.' });

    let sh = ss.getSheetByName(NOME_FOGLIO);
    if (!sh) {
      sh = ss.insertSheet(NOME_FOGLIO);
      sh.appendRow(['Data e ora invio', 'Nome', 'Cognome', 'Data di nascita']);
      sh.getRange(1, 1, 1, 4).setFontWeight('bold');
      sh.setFrozenRows(1);
    } else if (sh.getLastRow() === 0) {
      sh.appendRow(['Data e ora invio', 'Nome', 'Cognome', 'Data di nascita']);
      sh.getRange(1, 1, 1, 4).setFontWeight('bold');
      sh.setFrozenRows(1);
    }

    const adesso = new Date();
    const dataIt = dataNascita.split('-').reverse().join('/');
    sh.appendRow([adesso, nome, cognome, dataIt]);

    // Notifica email al proprietario.
    const destinatario = NOTIFY_EMAIL || Session.getEffectiveUser().getEmail();
    if (destinatario) {
      MailApp.sendEmail({
        to: destinatario,
        subject: 'Nuovo secondo biglietto compilato: ' + nome + ' ' + cognome,
        body: 'Ana ha compilato il secondo biglietto.\n\n' +
          'Nome: ' + nome + '\n' +
          'Cognome: ' + cognome + '\n' +
          'Data di nascita: ' + dataIt + '\n' +
          'Inviato il: ' + Utilities.formatDate(adesso, Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm') + '\n\n' +
          'Apri il foglio: ' + ss.getUrl()
      });
    }

    return risposta({ ok: true });
  } catch (err) {
    return risposta({ ok: false, errore: String(err) });
  }
}

function doGet() {
  return risposta({ ok: true, stato: 'Backend secondo biglietto attivo.' });
}

function risposta(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function pulisci(v) {
  return String(v == null ? '' : v).replace(/[<>]/g, '').replace(/\s+/g, ' ').trim();
}

function dataValida(iso) {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(iso);
  if (!m) return false;
  const y = Number(m[1]), mo = Number(m[2]), d = Number(m[3]);
  if (y < 1900) return false;
  const dt = new Date(y, mo - 1, d);
  if (dt.getFullYear() !== y || dt.getMonth() !== mo - 1 || dt.getDate() !== d) return false;
  return dt.getTime() <= Date.now();
}
