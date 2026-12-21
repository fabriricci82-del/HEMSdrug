/**
 * HemsFarmacia – invio automatico delle richieste farmaci e dati condivisi tra telefoni
 * Versione 2: tre mezzi (Grifo 1, Grifo 2, Drago), ognuno con il suo foglio di dati.
 * Versione 3: backup automatico il 1° di ogni mese, in PDF (più file di ripristino), all'email preferita di ogni mezzo.
 * Incolla tutto questo testo in un progetto su https://script.google.com
 * Cambia la CHIAVE qui sotto con una parola segreta tua e scrivi la stessa
 * nell'app: Strumenti → Impostazioni → Collegamento Google.
 * I dati condivisi finiscono nel foglio Google «HemsFarmacia – dati condivisi»,
 * creato da solo nel tuo Drive al primo collegamento. Non modificarlo a mano.
 */
const CHIAVE = 'cambia-questa-chiave';
const MEZZI = { grifo1: 'Grifo 1', grifo2: 'Grifo 2', drago: 'Drago' };
const VERSIONE = 3;

function doPost(e) {
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.chiave !== CHIAVE) return risposta({ ok: false, errore: 'chiave errata' });
    const mezzo = MEZZI[d.mezzo] ? d.mezzo : 'grifo1';
    const nome = 'HemsFarmacia – ' + MEZZI[mezzo];
    if (d.azione === 'sync') return risposta(sincronizza(d, mezzo));
    if (d.azione === 'stato') return risposta(stato(mezzo));
    if (d.azione === 'backup') return risposta(inviaBackup(mezzo, false));
    if (d.azione === 'backupStato') return risposta(statoNotifica(mezzo));
    if (d.azione === 'backupAttiva') return risposta(impostaNotifica(mezzo, !!d.on));
    if (!d.a || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(d.a)) return risposta({ ok: false, errore: 'indirizzo email non valido' });
    if (d.prova) {
      MailApp.sendEmail({ to: d.a, subject: 'HemsFarmacia – prova di invio', body: 'Prova riuscita: le richieste farmaci di HemsFarmacia partiranno da questo account.', name: nome });
      return risposta({ ok: true, rimaste: MailApp.getRemainingDailyQuota() });
    }
    const pdf = Utilities.newBlob(Utilities.base64Decode(d.pdf), 'application/pdf', d.nome || 'Richiesta farmaci.pdf');
    MailApp.sendEmail({ to: d.a, subject: d.oggetto || ('RICHIESTA FARMACI - ' + MEZZI[mezzo].toUpperCase()), body: d.testo || '', attachments: [pdf], name: nome });
    return risposta({ ok: true, rimaste: MailApp.getRemainingDailyQuota() });
  } catch (err) {
    return risposta({ ok: false, errore: String(err && err.message || err) });
  }
}

/* ---------- dati condivisi ---------- */
function chiavi(mezzo) {
  const s = mezzo === 'grifo1' ? '' : '_' + mezzo;
  return { foglio: 'FOGLIO' + s, rev: 'REV' + s };
}

function foglio(mezzo) {
  mezzo = mezzo || 'grifo1';
  const p = PropertiesService.getScriptProperties();
  const id = p.getProperty(chiavi(mezzo).foglio);
  let ss = null;
  if (id) { try { ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; } }
  if (!ss) {
    ss = SpreadsheetApp.create('HemsFarmacia – dati condivisi – ' + MEZZI[mezzo]);
    p.setProperty(chiavi(mezzo).foglio, ss.getId());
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

function stato(mezzo) {
  const sh = foglio(mezzo), vals = leggi(sh);
  const rev = +(PropertiesService.getScriptProperties().getProperty(chiavi(mezzo).rev) || 0);
  return { ok: true, versione: VERSIONE, mezzo: mezzo, righe: vals.filter(function (r) { return String(r[4]) !== '1'; }).length, rev: rev, foglio: sh.getParent().getUrl() };
}

function sincronizza(d, mezzo) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sh = foglio(mezzo), vals = leggi(sh), idx = {}, K = chiavi(mezzo);
    vals.forEach(function (r, i) { idx[r[0] + '|' + r[1]] = i; });
    const p = PropertiesService.getScriptProperties();
    let rev = +(p.getProperty(K.rev) || 0), cambiate = false;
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
    if (cambiate) { sh.getRange(2, 1, vals.length, 6).setValues(vals); p.setProperty(K.rev, String(rev)); }
    const da = +d.rev || 0;
    const righe = [];
    vals.forEach(function (r, i) {
      if (+r[3] > da || vecchie[i]) righe.push({ col: String(r[0]), id: String(r[1]), u: +r[2], doc: String(r[4]) === '1' ? null : JSON.parse(r[5]) });
    });
    return { ok: true, versione: VERSIONE, mezzo: mezzo, rev: rev, righe: righe };
  } finally {
    lock.releaseLock();
  }
}

/** Esegui questa funzione una volta dall'editor per dare i permessi (email e fogli Google). */
function autorizza() {
  Logger.log('Email ancora inviabili oggi: ' + MailApp.getRemainingDailyQuota());
  Object.keys(MEZZI).forEach(function (m) { Logger.log('Foglio dati ' + MEZZI[m] + ': ' + foglio(m).getParent().getUrl()); });
  Logger.log('Notifiche mensili attive: ' + ScriptApp.getProjectTriggers().length);
  // Il backup mensile NON si attiva da qui: si attiva dall'app (Strumenti → Backup → pulsante giallo).
}

function statoNotifica(mezzo) {
  const on = PropertiesService.getScriptProperties().getProperty('BACKUP_' + mezzo) === '1';
  const C = datiMezzo(mezzo).config || {};
  return { ok: true, versione: VERSIONE, attivo: on, a: C.email || (C.mails || [])[0] || '' };
}

function impostaNotifica(mezzo, on) {
  const p = PropertiesService.getScriptProperties();
  if (on) p.setProperty('BACKUP_' + mezzo, '1'); else p.deleteProperty('BACKUP_' + mezzo);
  const qualcuno = Object.keys(MEZZI).some(function (m) { return p.getProperty('BACKUP_' + m) === '1'; });
  const ci = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'backupMensile'; });
  if (qualcuno && !ci) attivaBackupMensile();
  if (!qualcuno && ci) disattivaBackupMensile();
  return statoNotifica(mezzo);
}

/* ---------- backup mensile ---------- */
/** Timer mensile (il 1° del mese, verso le 7): lo crea e lo toglie l'app con il pulsante giallo. */
function attivaBackupMensile() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'backupMensile') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('backupMensile').timeBased().onMonthDay(1).atHour(7).inTimezone('Europe/Rome').create();
  Logger.log('Backup mensile attivo: il 1° di ogni mese verso le 7.');
}

function disattivaBackupMensile() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'backupMensile') ScriptApp.deleteTrigger(t); });
  Logger.log('Backup mensile disattivato.');
}

/** Lanciata dal timer: un backup per ogni mezzo con la notifica mensile attivata dall'app. */
function backupMensile() {
  const p = PropertiesService.getScriptProperties();
  Object.keys(MEZZI).forEach(function (m) {
    if (!p.getProperty(chiavi(m).foglio) || p.getProperty('BACKUP_' + m) !== '1') return;
    try { const r = inviaBackup(m, true); Logger.log(MEZZI[m] + ': ' + JSON.stringify(r)); }
    catch (e) { Logger.log(MEZZI[m] + ': errore ' + e); }
  });
}

/** Prova manuale dall'editor: manda subito il backup di tutti i mezzi. */
function provaBackup() {
  Object.keys(MEZZI).forEach(function (m) { Logger.log(MEZZI[m] + ': ' + JSON.stringify(inviaBackup(m, false))); });
}

function datiMezzo(mezzo) {
  const D = { farmaci: [], movimenti: [], richieste: [], ordini: [], inventari: [], config: null };
  leggi(foglio(mezzo)).forEach(function (r) {
    if (String(r[4]) === '1' || !r[5]) return;
    let o; try { o = JSON.parse(r[5]); } catch (e) { return; }
    o.id = String(r[1]);
    if (r[0] === 'config') { if (r[1] === 'base') D.config = o; } else if (D[r[0]]) D[r[0]].push(o);
  });
  return D;
}

function inviaBackup(mezzo, mensile) {
  const D = datiMezzo(mezzo), C = D.config || {}, nome = MEZZI[mezzo];
  if (!D.farmaci.length) return { ok: false, errore: 'nessun dato condiviso per ' + nome };
  const a = C.email || (C.mails || [])[0] || Session.getEffectiveUser().getEmail();
  if (!a) return { ok: false, errore: 'nessuna email preferita per ' + nome };
  const ora = new Date();
  let da, a2;
  if (mensile) { da = new Date(ora.getFullYear(), ora.getMonth() - 1, 1); a2 = new Date(ora.getFullYear(), ora.getMonth(), 1); }
  else { da = new Date(ora.getFullYear(), ora.getMonth(), 1); a2 = ora; }
  const mese = Utilities.formatDate(da, 'Europe/Rome', 'MMMM yyyy');
  const html = paginaBackup(D, nome, da, a2, ora);
  const pdf = Utilities.newBlob(html, 'text/html', 'backup.html').getAs('application/pdf').setName('Backup HemsFarmacia ' + nome + ' ' + Utilities.formatDate(ora, 'Europe/Rome', 'yyyy-MM-dd') + '.pdf');
  const conf = {}; Object.keys(C).forEach(function (k) { if (k !== 'gas' && k !== 'gkey' && k !== 'id') conf[k] = C[k]; });
  const pul = function (l) { return l.map(function (o) { return o; }); };
  const json = Utilities.newBlob(JSON.stringify({ app: 'HemsFarmacia', v: 1, creato: ora.toISOString(), F: pul(D.farmaci), M: pul(D.movimenti), R: pul(D.richieste), O: pul(D.ordini), I: pul(D.inventari), C: conf }), 'application/json',
    'HemsFarmacia ' + nome + ' backup ' + Utilities.formatDate(ora, 'Europe/Rome', 'yyyy-MM-dd') + '.json');
  MailApp.sendEmail({
    to: a, name: 'HemsFarmacia – ' + nome,
    subject: 'Backup HemsFarmacia – ' + nome + ' – ' + mese,  // es. «Backup HemsFarmacia – Grifo 1 – dicembre 2026»
    body: 'Backup ' + (mensile ? 'mensile' : 'manuale') + ' di HemsFarmacia, mezzo ' + nome + ', ' + (C.base || '') + '.\n\n' +
      'In allegato:\n- il PDF con giacenze, lotti, scadenze, movimenti e richieste del periodo;\n' +
      '- il file .json per ripristinare i dati (app → Strumenti → Backup → Importa backup).\n\n' +
      'Messaggio automatico, non rispondere.',
    attachments: [pdf, json]
  });
  return { ok: true, versione: VERSIONE, a: a };
}

function paginaBackup(D, nome, da, a2, ora) {
  const tz = 'Europe/Rome';
  const e = function (x) { return String(x == null ? '' : x).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); };
  const fd = function (iso) { if (!iso) return '—'; const p = String(iso).split('-'); return p.length === 3 ? p[2] + '/' + p[1] + '/' + p[0] : e(iso); };
  const ft = function (t) { return Utilities.formatDate(new Date(+t), tz, 'dd/MM/yyyy HH:mm'); };
  const oggi = Utilities.formatDate(ora, tz, 'yyyy-MM-dd');
  const tra = function (iso) { return iso ? Math.round((new Date(iso + 'T12:00:00') - new Date(oggi + 'T12:00:00')) / 864e5) : null; };
  const C = D.config || {}, g = Math.max(30, +C.giorni || 30);
  const area = function (f) { return f.area === 'magazzino' ? 'magazzino' : 'zaino'; };
  const lotti = function (f) { return (f.lotti || []).filter(function (l) { return +l.q > 0; }); };
  const tot = function (f) { return lotti(f).filter(function (l) { return !l.bl && !(l.s && tra(l.s) < 0); }).reduce(function (s, l) { return s + (+l.q); }, 0); };
  const F = D.farmaci.slice().sort(function (x, y) { return (+x.ordine || 0) - (+y.ordine || 0); });
  let scad = 0, vic = 0, sotto = 0;
  F.forEach(function (f) { lotti(f).forEach(function (l) { const n = tra(l.s); if (n != null && n < 0) scad++; else if (n != null && n <= g) vic++; }); if (!f.daInv && +f.min > 0 && tot(f) < +f.min) sotto++; });
  const tab = function (ar) {
    let h = '<table><tr><th>Articolo</th><th>Ubicazione</th><th>Lotto</th><th>Scadenza</th><th class="n">Pz</th><th class="n">Min</th></tr>';
    F.filter(function (f) { return area(f) === ar; }).forEach(function (f) {
      const L = lotti(f), low = !f.daInv && +f.min > 0 && tot(f) < +f.min;
      const nm = e(f.nome) + (f.stup ? ' <b>(STUP)</b>' : '') + (low ? ' <span class="r">sotto scorta</span>' : '') + (f.daInv ? ' <span class="m">da inventariare</span>' : '');
      if (!L.length) { h += '<tr><td>' + nm + '</td><td>' + e(f.ubic) + '</td><td>—</td><td>—</td><td class="n">0</td><td class="n">' + e(f.min) + '</td></tr>'; return; }
      L.forEach(function (l, i) {
        const n = tra(l.s), cl = n != null && n < 0 ? ' class="r"' : n != null && n <= g ? ' class="a"' : '';
        h += '<tr><td>' + (i ? '' : nm) + '</td><td>' + (i ? '' : e(f.ubic)) + '</td><td>' + e(l.l || '—') + (l.bl ? ' (bloccato)' : '') + '</td><td' + cl + '>' + fd(l.s) + '</td><td class="n">' + e(l.q) + '</td><td class="n">' + (i ? '' : e(f.min)) + '</td></tr>';
      });
    });
    return h + '</table>';
  };
  const lab = { carico: 'Carico', scarico: 'Scarico', eliminazione: 'Smaltito', rettifica: 'Rettifica', trasferimento: 'Ripristino zaino', annullamento: 'Annullamento' };
  const M = D.movimenti.filter(function (m) { return +m.t >= +da && +m.t < +a2; }).sort(function (x, y) { return x.t - y.t; });
  const stupIds = {}; F.forEach(function (f) { if (f.stup) stupIds[f.id] = 1; });
  const mov = function (list) {
    if (!list.length) return '<p class="m">Nessun movimento nel periodo.</p>';
    let h = '<table><tr><th>Data</th><th>Operazione</th><th>Articolo</th><th>Lotto</th><th class="n">Q.tà</th><th>Operatore</th></tr>';
    list.forEach(function (m) { h += '<tr><td>' + ft(m.t) + '</td><td>' + e(lab[m.tipo] || m.tipo) + (m.ann ? ' (annullato)' : '') + '</td><td>' + e(m.nome) + '</td><td>' + e(m.lotto || '') + '</td><td class="n">' + e(m.qta) + '</td><td>' + e(m.op || '') + (m.te ? ' / ' + e(m.te) : '') + '</td></tr>'; });
    return h + '</table>';
  };
  const O = D.ordini.filter(function (o) { return +o.t >= +da && +o.t < +a2; });
  let ord = O.length ? '' : '<p class="m">Nessuna richiesta nel periodo.</p>';
  O.forEach(function (o) { ord += '<p><b>n. ' + e(o.num) + '</b> del ' + ft(o.t) + (o.op ? ' · ' + e(o.op) : '') + ': ' + (o.righe || []).map(function (r) { return e(r.nome) + ' × ' + e(r.qta); }).join(', ') + '</p>'; });
  const per = Utilities.formatDate(da, tz, 'dd/MM/yyyy') + ' – ' + Utilities.formatDate(new Date(+a2 - 1), tz, 'dd/MM/yyyy');
  return '<html><head><meta charset="utf-8"><style>' +
    'body{font-family:Arial,Helvetica,sans-serif;font-size:9.5pt;color:#14161b}h1{font-size:18pt;margin:0;color:#c8102e}h2{font-size:12.5pt;margin:16px 0 6px;border-bottom:2px solid #c8102e;padding-bottom:2px}' +
    'table{width:100%;border-collapse:collapse}th,td{border-bottom:1px solid #ddd;padding:3px 4px;text-align:left;vertical-align:top}th{background:#f2f3f6;font-size:8.5pt}.n{text-align:right}.r{color:#c8102e;font-weight:bold}.a{color:#a35400;font-weight:bold}.m{color:#666}' +
    '.k td{border:0;font-size:11pt}</style></head><body>' +
    '<h1>BACKUP HEMSFARMACIA – ' + e(nome.toUpperCase()) + '</h1><p>' + e(C.base || '') + ' · creato il ' + Utilities.formatDate(ora, tz, 'dd/MM/yyyy HH:mm') + ' · movimenti e richieste dal ' + per + '</p>' +
    '<table class="k"><tr><td><b>' + F.length + '</b> articoli</td><td><b class="r">' + scad + '</b> lotti scaduti</td><td><b class="a">' + vic + '</b> lotti in scadenza entro ' + g + ' giorni</td><td><b class="r">' + sotto + '</b> articoli sotto scorta</td></tr></table>' +
    '<h2>Zaino</h2>' + tab('zaino') + '<h2>Magazzino</h2>' + tab('magazzino') +
    '<h2>Registro stupefacenti del periodo</h2>' + mov(M.filter(function (m) { return stupIds[m.fid] || stupIds[m.mfid]; })) +
    '<h2>Movimenti del periodo</h2>' + mov(M) + '<h2>Richieste farmacia del periodo</h2>' + ord +
    '<p class="m" style="margin-top:18px">Il registro ufficiale degli stupefacenti resta quello previsto dalla normativa. Per ripristinare i dati usare il file .json allegato.</p></body></html>';
}

function risposta(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
