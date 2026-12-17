/**
 * HemsFarmacia – invio automatico delle richieste farmaci
 * Incolla tutto questo testo in un nuovo progetto su https://script.google.com
 * Cambia la CHIAVE qui sotto con una parola segreta tua e scrivi la stessa
 * nell'app: Strumenti → Impostazioni → Invio automatico delle email.
 */
const CHIAVE = 'cambia-questa-chiave';

function doPost(e) {
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.chiave !== CHIAVE) return risposta({ ok: false, errore: 'chiave errata' });
    if (!d.a || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(d.a)) return risposta({ ok: false, errore: 'indirizzo email non valido' });
    if (d.prova) {
      MailApp.sendEmail({ to: d.a, subject: 'HemsFarmacia – prova di invio', body: 'Prova riuscita: le richieste farmaci di HemsFarmacia partiranno da questo account.', name: 'HemsFarmacia – Grifo 1' });
      return risposta({ ok: true, rimaste: MailApp.getRemainingDailyQuota() });
    }
    const pdf = Utilities.newBlob(Utilities.base64Decode(d.pdf), 'application/pdf', d.nome || 'Richiesta farmaci.pdf');
    MailApp.sendEmail({ to: d.a, subject: d.oggetto || 'RICHIESTA FARMACI - GRIFO 1', body: d.testo || '', attachments: [pdf], name: 'HemsFarmacia – Grifo 1' });
    return risposta({ ok: true, rimaste: MailApp.getRemainingDailyQuota() });
  } catch (err) {
    return risposta({ ok: false, errore: String(err && err.message || err) });
  }
}

/** Esegui questa funzione una volta dall'editor per dare il permesso di inviare email. */
function autorizza() {
  Logger.log('Email ancora inviabili oggi: ' + MailApp.getRemainingDailyQuota());
}

function risposta(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
