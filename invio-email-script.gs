/**
 * HemsFarmacia – invio automatico delle richieste farmaci e dati condivisi tra telefoni
 * Incolla tutto questo testo in un progetto su https://script.google.com
 * Cambia la CHIAVE qui sotto con una parola segreta tua e scrivi la stessa
 * nell'app: Strumenti → Impostazioni → Collegamento Google.
 * I dati condivisi finiscono nel foglio Google «HemsFarmacia – dati condivisi»,
 * creato da solo nel tuo Drive al primo collegamento. Non modificarlo a mano.
 */
const CHIAVE = 'cambia-questa-chiave';

function doPost(e) {
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.chiave !== CHIAVE) return risposta({ ok: false, errore: 'chiave errata' });
    if (d.azione === 'sync') return risposta(sincronizza(d));
    if (d.azione === 'stato') return risposta(stato());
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

/* ---------- dati condivisi ---------- */
function foglio() {
  const p = PropertiesService.getScriptProperties();
  const id = p.getProperty('FOGLIO');
  let ss = null;
  if (id) { try { ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; } }
  if (!ss) {
    ss = SpreadsheetApp.create('HemsFarmacia – dati condivisi');
    p.setProperty('FOGLIO', ss.getId());
    const sh = ss.getSheets()[0];
    sh.setName('dati');
    sh.getRange('A:F').setNumberFormat('@');
    sh.getRange(1, 1, 1, 6).setValues([['raccolta', 'id', 'modificato', 'revisione', 'eliminato', 'dati']]);
    sh.setFrozenRows(1);
  }
  return ss.getSheetByName('dati');
}

function leggi(sh) {
  const n = sh.getLastRow();
  return n > 1 ? sh.getRange(2, 1, n - 1, 6).getValues() : [];
}

function stato() {
  const sh = foglio(), vals = leggi(sh);
  const rev = +(PropertiesService.getScriptProperties().getProperty('REV') || 0);
  return { ok: true, righe: vals.filter(function (r) { return String(r[4]) !== '1'; }).length, rev: rev, foglio: sh.getParent().getUrl() };
}

function sincronizza(d) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sh = foglio(), vals = leggi(sh), idx = {};
    vals.forEach(function (r, i) { idx[r[0] + '|' + r[1]] = i; });
    const p = PropertiesService.getScriptProperties();
    let rev = +(p.getProperty('REV') || 0), cambiate = false;
    const vecchie = {};
    (d.modifiche || []).forEach(function (m) {
      if (!m || !m.col || !m.id) return;
      const k = m.col + '|' + m.id, i = idx[k], u = +m.u || 0;
      if (i != null && +vals[i][2] > u) { vecchie[i] = true; return; }
      rev++;
      const json = m.doc == null ? '' : JSON.stringify(m.doc);
      if (json.length > 49000) throw new Error('record troppo grande: ' + m.id);
      const row = [String(m.col), String(m.id), String(u), String(rev), m.doc == null ? '1' : '0', json];
      if (i != null) vals[i] = row; else { idx[k] = vals.length; vals.push(row); }
      cambiate = true;
    });
    if (cambiate) { sh.getRange(2, 1, vals.length, 6).setValues(vals); p.setProperty('REV', String(rev)); }
    const da = +d.rev || 0;
    const righe = [];
    vals.forEach(function (r, i) {
      if (+r[3] > da || vecchie[i]) righe.push({ col: String(r[0]), id: String(r[1]), u: +r[2], doc: String(r[4]) === '1' ? null : JSON.parse(r[5]) });
    });
    return { ok: true, rev: rev, righe: righe };
  } finally {
    lock.releaseLock();
  }
}

/** Esegui questa funzione una volta dall'editor per dare i permessi (email e fogli Google). */
function autorizza() {
  Logger.log('Email ancora inviabili oggi: ' + MailApp.getRemainingDailyQuota());
  Logger.log('Foglio dati: ' + foglio().getParent().getUrl());
}

function risposta(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
