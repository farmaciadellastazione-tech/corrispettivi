// Google Apps Script — Corrispettivi (solo scrittura nel foglio)
// L'analisi AI avviene nel browser — nessuna configurazione necessaria qui

const MONTH_NAMES = ['GENNAIO','FEBBRAIO','MARZO','APRILE','MAGGIO','GIUGNO',
                     'LUGLIO','AGOSTO','SETTEMBRE','OTTOBRE','NOVEMBRE','DICEMBRE'];
const DAY_NAMES   = ['dom','lun','mar','mer','gio','ven','sab'];
const FOGLI          = { 2026: '1sXz2Mh3jTeTElGy0UAIw8UgO9RSuHaV5QOXNPJVMjo4',
                         2027: '1LVCiUbH5LGW2-Lkov2nGTuEf20kYMnEPjVKgfBEzw9s' };
const RECIPIENT_EMAIL = 'antonella.nordi@studioassociatobc.com';
const COL_HEADERS     = ['Data','ASL','Farmaco','Parafarmaco','Varie','Servizi 0%','Servizi IVAti','Shopper','DPI','Fatture','Scont. annullati','Totale','Note'];

function doPost(e) {
  try {
    const req = JSON.parse(e.postData.contents);
    if (req.action === 'sendReport')   return out(sendMonthReport(req.year, req.month));
    if (req.action === 'writeFattura') return out(writeFattura(req));
    if (req.action === 'writeDistributore') return out(writeDistributore(req));
    return out(writeToSheet(req.fields, req.date, req.note || ''));
  } catch(err) {
    return out({ error: err.message });
  }
}

function out(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
         .setMimeType(ContentService.MimeType.JSON);
}

function findDateRow(sheet, label, date) {
  const rows = sheet.getRange(1, 1, sheet.getLastRow(), 1).getValues();
  for (let i = 0; i < rows.length; i++) {
    const val = rows[i][0];
    if (val instanceof Date) {
      if (val.getDate() === date.getDate() && val.getMonth() === date.getMonth()) return i + 1;
    } else if (String(val).trim() === label) {
      return i + 1;
    }
  }
  return -1;
}

// Restituisce la label "gio 12/06" per una cella di colonna A, sia che contenga
// un oggetto Date (riga mai passata da writeToSheet, es. solo fattura) sia testo.
// Torna null se la cella non è una riga-data valida (es. intestazioni, righe vuote).
function rowLabel(val) {
  if (val instanceof Date) return formatLabel(val);
  const s = String(val).trim();
  return /^[a-z]{3}\s\d{2}\/\d{2}$/.test(s) ? s : null;
}

// Colonna N "Distributore" (dal 2027): incasso del distributore automatico, che lo
// trasmette da solo e non passa dalla cassa. Sta dopo le Note per non spostare le
// altre colonne. I fogli senza questa intestazione (2026) funzionano come prima.
const COL_DISTR = 14, TITOLO_DISTR = 'Distributore';
function haDistributore(sheet) {
  if (sheet.getMaxColumns && sheet.getMaxColumns() < COL_DISTR) return false;
  return sheet.getRange(1, COL_DISTR, Math.min(sheet.getLastRow(), 10), 1).getValues()
              .some(r => String(r[0]).trim() === TITOLO_DISTR);
}
function formulaTotale(row, conDistributore) {
  return '=SUM(B' + row + ':J' + row + ')-K' + row + (conDistributore ? '+N' + row : '');
}

function writeToSheet(fields, dateStr, note) {
  const date      = new Date(dateStr + 'T12:00:00');
  const year      = date.getFullYear();
  const ssId      = FOGLI[year];
  if (!ssId) throw new Error('Foglio ' + year + ' non configurato nella costante FOGLI');

  const ss        = SpreadsheetApp.openById(ssId);
  const monthName = MONTH_NAMES[date.getMonth()];
  const sheet     = ss.getSheetByName(monthName);
  if (!sheet) throw new Error('Tab "' + monthName + '" non trovato');

  const label     = formatLabel(date);
  const targetRow = findDateRow(sheet, label, date);
  if (targetRow < 0) throw new Error('Data "' + label + '" non trovata nel tab ' + monthName);

  // Se lo scontrino non è mai stato registrato per questo giorno (colonne B–I e K
  // tutte vuote), preserva un'eventuale fattura già inserita a mano ("fattura
  // attiva") sommandola invece di sovrascriverla. Non si guarda la colonna A:
  // la data può essere sia un oggetto Date sia già un'etichetta testuale.
  //
  // Quando lo scontrino viene sovrascritto, in colonna J si sostituisce solo la
  // quota che veniva dallo scontrino precedente (salvata in una nota nascosta
  // della cella, "da scontrino: 40"): le fatture registrate a mano restano.
  // Righe scritte prima di questa nota: vale la regola vecchia (si sovrascrive).
  const rowVals      = sheet.getRange(targetRow, 1, 1, 11).getValues()[0];
  const isFirstEntry = [1,2,3,4,5,6,7,8,10].every(i => !(parseFloat(rowVals[i]) || 0));
  const fattCell     = sheet.getRange(targetRow, 10);
  const cellFatt     = parseFloat(rowVals[9]) || 0;
  const prevQuota    = quotaScontrino(fattCell);
  const newQuota     = parseFloat(fields.fatture) || 0;
  let existingFatt;
  if (isFirstEntry)            existingFatt = cellFatt;
  else if (prevQuota !== null) existingFatt = cellFatt - prevQuota;
  else                         existingFatt = 0;
  const fatture      = Math.round((existingFatt + newQuota) * 100) / 100;

  const conDistr = haDistributore(sheet);
  const distr    = conDistr ? parseFloat(sheet.getRange(targetRow, COL_DISTR).getValue()) || 0 : 0;

  const F     = fields;
  const total = [F.asl, F.farmaco, F.parafarmaco, F.varie, F.servizi0, F.serviziIva, F.shopper, F.dpi]
                .reduce((s, v) => s + (parseFloat(v) || 0), 0) + fatture - (parseFloat(F.scontrini) || 0) + distr;

  // La colonna A (data) non si riscrive: Google Fogli in italiano legge
  // "mar 27/10" come 27 marzo 2010 e corrompe tutti i martedì.
  sheet.getRange(targetRow, 2, 1, 10).setValues([[
    n(F.asl), n(F.farmaco), n(F.parafarmaco), n(F.varie),
    n(F.servizi0), n(F.serviziIva), n(F.shopper), n(F.dpi), n(fatture), n(F.scontrini)
  ]]);
  sheet.getRange(targetRow, 12).setFormula(formulaTotale(targetRow, conDistr));
  try { fattCell.setNote(NOTA_QUOTA + newQuota); } catch (e) { /* nota non essenziale */ }

  // Colonna M: non cancellare i n. di fattura già annotati; la nota dello
  // scontrino si aggiunge solo se non vuota e non già presente.
  const notaCell     = sheet.getRange(targetRow, 13);
  const existingNote = String(notaCell.getValue() || '').trim();
  const nota         = String(note || '').trim();
  if (nota && existingNote.split(' · ').indexOf(nota) < 0) {
    notaCell.setValue(existingNote ? existingNote + ' · ' + nota : nota);
  }

  return { date: label, tab: monthName, total: total };
}

// Nota nascosta sulla cella Fatture (J): quanto di quell'importo viene dallo
// scontrino. Torna null se la nota non c'è (righe scritte prima di questa correzione).
const NOTA_QUOTA = 'da scontrino: ';
function quotaScontrino(cell) {
  let t = '';
  try { t = String(cell.getNote() || ''); } catch (e) { return null; }
  const m = t.match(/da scontrino:\s*(-?[\d.]+)/);
  return m ? parseFloat(m[1]) : null;
}

function n(x) { const v = parseFloat(x); return v ? v : ''; }

function sendMonthReport(year, month) {
  const ssId = FOGLI[year];
  if (!ssId) throw new Error('Foglio ' + year + ' non configurato nella costante FOGLI');
  const ss        = SpreadsheetApp.openById(ssId);
  const monthName = MONTH_NAMES[month - 1];
  const sheet     = ss.getSheetByName(monthName);
  if (!sheet) throw new Error('Tab "' + monthName + '" non trovato');
  const lastRow = sheet.getLastRow();
  if (lastRow < 1) throw new Error('Nessun dato nel tab ' + monthName);
  const headers = haDistributore(sheet) ? COL_HEADERS.concat(TITOLO_DISTR) : COL_HEADERS;
  const data = sheet.getRange(1, 1, lastRow, headers.length).getValues();
  const rows = [];
  data.forEach(r => {
    const label = rowLabel(r[0]);
    if (label !== null) rows.push([label, ...r.slice(1)]);
  });
  if (rows.length === 0) throw new Error('Nessuna riga con dati trovata per ' + monthName + ' ' + year);

  // CSV con BOM per Excel
  const csvLines = [headers.join(';')];
  rows.forEach(r => csvLines.push(r.map(v => String(v).replace(/;/g, ',')).join(';')));
  const csv = '﻿' + csvLines.join('\r\n');

  // Tabella HTML
  let tbl = '<table border="1" cellpadding="6" cellspacing="0" style="border-collapse:collapse;font-family:sans-serif;font-size:13px">';
  tbl += '<thead><tr>' + headers.map(h => `<th style="background:#4f8ef7;color:#fff;padding:6px 10px;text-align:left">${h}</th>`).join('') + '</tr></thead><tbody>';
  rows.forEach((r, i) => {
    tbl += `<tr style="background:${i % 2 === 0 ? '#f5f5f5' : '#fff'}">` +
      r.map(v => `<td style="padding:5px 10px">${v !== '' ? v : ''}</td>`).join('') + '</tr>';
  });
  tbl += '</tbody></table>';

  const subject = `Corrispettivi ${monthName} ${year} — Farmacia della Stazione`;
  const body = `<p>Buongiorno,</p>
<p>in allegato i corrispettivi di <strong>${monthName} ${year}</strong> della Farmacia della Stazione.</p>
<p>Il foglio Google è consultabile al link:<br><a href="${ss.getUrl()}">${ss.getUrl()}</a></p>
<br>${tbl}<br>
<p style="color:#999;font-size:11px">Email generata automaticamente da Scontrino Z.</p>`;

  MailApp.sendEmail({
    to: RECIPIENT_EMAIL,
    subject: subject,
    htmlBody: body,
    attachments: [Utilities.newBlob(csv, 'text/csv', `corrispettivi_${monthName.toLowerCase()}_${year}.csv`)]
  });
  return { sent: true, month: monthName, year: year, rows: rows.length };
}

// Esegui questa funzione UNA VOLTA dall'editor Apps Script per attivare l'invio automatico il 1° di ogni mese
function setupEndOfMonthTrigger() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'triggerEndOfMonth') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('triggerEndOfMonth').timeBased().onMonthDay(1).atHour(9).create();
}

function triggerEndOfMonth() {
  const now   = new Date();
  const year  = now.getMonth() === 0 ? now.getFullYear() - 1 : now.getFullYear();
  const month = now.getMonth() === 0 ? 12 : now.getMonth(); // getMonth() è 0-based: jan=0 → report dic anno prec.
  try {
    sendMonthReport(year, month);
  } catch(err) {
    MailApp.sendEmail(RECIPIENT_EMAIL, 'Errore invio corrispettivi automatico ' + year, 'Errore: ' + err.message);
  }
}

function writeFattura(req) {
  const dateStr   = req.data || new Date().toISOString().split('T')[0];
  const year      = parseInt(dateStr.split('-')[0], 10);
  const date      = new Date(dateStr + 'T12:00:00');
  const ssId      = FOGLI[year];
  if (!ssId) throw new Error('Foglio ' + year + ' non configurato nella costante FOGLI');

  const ss        = SpreadsheetApp.openById(ssId);
  const monthName = MONTH_NAMES[date.getMonth()];
  const sheet     = ss.getSheetByName(monthName);
  if (!sheet) throw new Error('Tab "' + monthName + '" non trovato nel foglio');

  const label     = formatLabel(date);
  const targetRow = findDateRow(sheet, label, date);
  if (targetRow < 0) throw new Error('Data "' + label + '" non trovata nel tab ' + monthName);

  const importo       = parseFloat(req.importo) || 0;
  const nota          = req.note || '';
  const existingFatt  = parseFloat(sheet.getRange(targetRow, 10).getValue()) || 0;
  const existingNote  = String(sheet.getRange(targetRow, 13).getValue() || '');
  const newFatture    = existingFatt + importo;
  const newNote       = existingNote ? existingNote + (nota ? ' · ' + nota : '') : nota;

  sheet.getRange(targetRow, 10).setValue(newFatture);
  if (nota || existingNote) sheet.getRange(targetRow, 13).setValue(newNote);

  return { ok: true, data: label, dailyTotal: newFatture };
}

// Incasso del distributore. Se per quel giorno c'è già un importo non scrive nulla e
// torna { esistente }: l'app chiede se sommare o sostituire e rimanda la richiesta con
// "modo" e "atteso" (l'importo mostrato). Se intanto è cambiato, chiede di nuovo:
// così un doppio invio non somma due volte.
function writeDistributore(req) {
  const importo = Math.round(Number(req.importo) * 100) / 100;
  if (!(importo > 0)) throw new Error('Importo del distributore non valido');
  const date = new Date(req.data + 'T12:00:00');
  const year = date.getFullYear();
  const ssId = FOGLI[year];
  if (!ssId) throw new Error('Foglio ' + year + ' non configurato nella costante FOGLI');
  const monthName = MONTH_NAMES[date.getMonth()];
  const sheet     = SpreadsheetApp.openById(ssId).getSheetByName(monthName);
  if (!sheet) throw new Error('Tab "' + monthName + '" non trovato');
  if (!haDistributore(sheet)) throw new Error('Nel foglio ' + year + ' non c\'è la colonna Distributore: scrivi l\'importo a mano nel foglio');
  const label = formatLabel(date);
  const row   = findDateRow(sheet, label, date);
  if (row < 0) throw new Error('Data "' + label + '" non trovata nel tab ' + monthName);

  const cell      = sheet.getRange(row, COL_DISTR);
  const esistente = parseFloat(cell.getValue()) || 0;
  const scelto    = req.modo === 'somma' || req.modo === 'sostituisci';
  if (esistente && !(scelto && Number(req.atteso) === esistente)) return { esistente: esistente, data: label };

  const totale = req.modo === 'somma' ? Math.round((esistente + importo) * 100) / 100 : importo;
  cell.setValue(totale);
  const notaCell = sheet.getRange(row, 13);
  const note     = String(notaCell.getValue() || '').trim();
  const nota     = String(req.note || '').trim();
  if (nota && note.split(' · ').indexOf(nota) < 0) notaCell.setValue(note ? note + ' · ' + nota : nota);
  return { ok: true, data: label, totale: totale };
}

// Aggiunge la colonna "Distributore" ai 12 mesi: da lanciare UNA VOLTA dall'editor.
// Controlla tutto prima di scrivere. L'intestazione si scrive per ultima: un mese che
// ce l'ha già viene saltato, uno interrotto a metà viene rifatto.
function aggiungiDistributore2027() { return aggiungiDistributore(2027); }

function aggiungiDistributore(year) {
  if (!(year >= 2027)) throw new Error('Il foglio ' + year + ' resta senza colonna Distributore (si parte dal 2027).');
  const ssId = FOGLI[year];
  if (!ssId) throw new Error('Foglio ' + year + ' non configurato nella costante FOGLI');
  const ss = SpreadsheetApp.openById(ssId);
  const report = [], plans = [];
  MONTH_NAMES.forEach((monthName, m) => {
    const stop  = msg => { throw new Error(monthName + ': ' + msg + '. Nessuna modifica al foglio.'); };
    const sheet = ss.getSheetByName(monthName);
    if (!sheet) stop('tab non trovato');
    if (haDistributore(sheet)) { report.push(monthName + ': già presente, non toccato'); return; }
    const colA   = sheet.getRange(1, 1, sheet.getLastRow(), 1).getValues().map(r => r[0]);
    const header = colA.findIndex(v => String(v).trim() === 'Data');
    const totali = colA.findIndex(v => String(v).trim() === 'TOTALI');
    const perc   = colA.findIndex(v => String(v).trim() === 'PERCENTUALI');
    if (header < 0 || totali < 0 || perc < 0) stop('riga Data, TOTALI o PERCENTUALI non trovata');
    const days = new Date(year, m + 1, 0).getDate();
    for (let d = 1; d <= days; d++) {
      const exp = formatLabel(new Date(year, m, d, 12));
      if (rowLabel(colA[header + d]) !== exp) stop('riga ' + (header + d + 1) + ', atteso "' + exp + '", trovato "' + colA[header + d] + '"');
    }
    const first = header + 2;
    if (sheet.getMaxColumns() >= COL_DISTR &&
        sheet.getRange(first, COL_DISTR, days, 1).getValues().some(r => r[0] !== '')) stop('la colonna N contiene già dei dati');
    plans.push({ sheet, monthName, header: header + 1, first, days, totali: totali + 1, perc: perc + 1 });
  });

  plans.forEach(p => {
    const s = p.sheet;
    if (s.getMaxColumns() < COL_DISTR) s.insertColumnsAfter(s.getMaxColumns(), COL_DISTR - s.getMaxColumns());
    const rows = p.perc - p.header + 1;
    s.getRange(p.header, 11, rows, 1).copyTo(s.getRange(p.header, COL_DISTR, rows, 1), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    s.getRange(p.first, 12, p.days, 1).setFormulas(Array.from({ length: p.days }, (_, i) => [formulaTotale(p.first + i, true)]));
    s.getRange(p.totali, COL_DISTR).setFormula('=SUM(N' + p.first + ':N' + (p.first + p.days - 1) + ')');
    s.getRange(p.perc, COL_DISTR).setFormula('=IFERROR(N' + p.totali + '/$L$' + p.totali + ',0)');
    s.getRange(p.header, COL_DISTR).setValue(TITOLO_DISTR);
    report.push(p.monthName + ': colonna aggiunta');
  });
  Logger.log(report.join('\n'));
  return report;
}

// Riparazione una tantum delle date in colonna A (bug dei martedì letti come marzo).
// Per ogni tab mensile riscrive come TESTO l'etichetta corretta "gg dd/mm" di ogni
// riga-giorno, partendo dalla riga sotto l'intestazione "Data". Tocca solo la colonna A.
// Prima controlla TUTTI i tab (ogni riga deve essere proprio il giorno atteso, o il
// martedì corrotto in marzo di quel giorno): al primo errore si ferma senza scrivere nulla.
function riparaDate(year) {
  year = year || 2026;
  const ssId = FOGLI[year];
  if (!ssId) throw new Error('Foglio ' + year + ' non configurato nella costante FOGLI');
  const ss = SpreadsheetApp.openById(ssId);
  const report = [], plans = [];
  MONTH_NAMES.forEach((monthName, m) => {
    const sheet = ss.getSheetByName(monthName);
    if (!sheet) { report.push(monthName + ': tab non trovato'); return; }
    const colA   = sheet.getRange(1, 1, sheet.getLastRow(), 1).getValues().map(r => r[0]);
    const header = colA.findIndex(v => String(v).trim() === 'Data');
    if (header < 0) { report.push(monthName + ': intestazione "Data" non trovata'); return; }
    const days   = new Date(year, m + 1, 0).getDate();
    const labels = [];
    let fixed = 0;
    for (let d = 1; d <= days; d++) {
      const cur = colA[header + d];
      const exp = formatLabel(new Date(year, m, d, 12));
      const corrupted = cur instanceof Date && cur.getMonth() === 2 && cur.getDate() === d &&
                        cur.getFullYear() === 2000 + m + 1 && m !== 2;
      if (!corrupted && rowLabel(cur) !== exp) {
        throw new Error(monthName + ' riga ' + (header + d + 1) + ': atteso "' + exp + '", trovato "' + cur +
                        '". Nessuna modifica al foglio.');
      }
      if (corrupted) fixed++;
      labels.push([exp]);
    }
    plans.push({ sheet, row: header + 2, labels, monthName, fixed });
  });
  plans.forEach(p => {
    const range = p.sheet.getRange(p.row, 1, p.labels.length, 1);
    range.setNumberFormat('@');
    range.setValues(p.labels);
    report.push(p.monthName + ': ' + p.fixed + ' date corrette');
  });
  Logger.log(report.join('\n'));
  return report;
}

// Foglio dell'anno nuovo: si copia su Drive il foglio dell'anno prima, si mette l'ID
// in FOGLI e si lancia UNA VOLTA dall'editor Apps Script preparaAnno2027().
// Per ogni mese: titolo "MESE anno", importi (B–K), note (M) e note nascoste vuoti,
// formula del totale (L) riscritta, date in colonna A riscritte come testo.
// Intestazioni e righe TOTALI/PERCENTUALI non si toccano.
// Prima controlla tutti i mesi: se qualcosa non torna si ferma senza modificare nulla.
// Un mese che ha già le date dell'anno nuovo viene saltato: rilanciarla non cancella
// i dati già inseriti. Le date si scrivono per ultime, così un mese interrotto a metà
// viene rifatto al lancio successivo.
function preparaAnno2027() { return preparaAnno(2027); }

function preparaAnno(year) {
  const ssId = FOGLI[year];
  if (!ssId) throw new Error('Foglio ' + year + ' non configurato nella costante FOGLI');
  if (!FOGLI[year - 1]) throw new Error('Il foglio ' + year + ' non è la copia di un anno precedente: non si può svuotare.');
  Object.keys(FOGLI).forEach(y => {
    if (Number(y) !== Number(year) && FOGLI[y] === ssId) {
      throw new Error('FOGLI: ' + year + ' e ' + y + ' puntano allo stesso foglio. Nessuna modifica.');
    }
  });
  const ss = SpreadsheetApp.openById(ssId);

  const report = [], plans = [];
  MONTH_NAMES.forEach((monthName, m) => {
    const stop  = msg => { throw new Error(monthName + ': ' + msg + '. Nessuna modifica al foglio.'); };
    const sheet = ss.getSheetByName(monthName);
    if (!sheet) stop('tab non trovato');
    const colA   = sheet.getRange(1, 1, sheet.getLastRow(), 1).getValues().map(r => r[0]);
    const header = colA.findIndex(v => String(v).trim() === 'Data');
    if (header < 0) stop('intestazione "Data" non trovata');
    const days     = new Date(year, m + 1, 0).getDate();
    const labelsOf = y => Array.from({ length: days }, (_, i) => formatLabel(new Date(y, m, i + 1, 12)));
    const current  = Array.from({ length: days }, (_, i) => rowLabel(colA[header + 1 + i]));
    const same     = labels => labels.every((l, i) => l === current[i]);
    if (same(labelsOf(year))) { report.push(monthName + ': già pronto, non toccato'); return; }
    if (!same(labelsOf(year - 1))) stop('le date non sono quelle del ' + (year - 1));
    // Febbraio dopo un anno bisestile: la riga del 29 va tolta a mano prima.
    const after = colA[header + 1 + days];
    if (after !== undefined && rowLabel(after) !== null) stop('c\'è una riga-giorno in più (' + rowLabel(after) + ')');
    plans.push({ sheet, monthName, first: header + 2, days, labels: labelsOf(year).map(l => [l]) });
  });

  plans.forEach(p => {
    const conDistr = haDistributore(p.sheet);
    if (conDistr) p.sheet.getRange(p.first, COL_DISTR, p.days, 1).clearContent();
    p.sheet.getRange(p.first, 2, p.days, 10).clearContent();
    p.sheet.getRange(p.first, 13, p.days, 1).clearContent();
    p.sheet.getRange(p.first, 1, p.days, 13).clearNote();
    p.sheet.getRange(p.first, 12, p.days, 1).setFormulas(p.labels.map((_, i) => [formulaTotale(p.first + i, conDistr)]));
    p.sheet.getRange(1, 1).setNumberFormat('@').setValue(p.monthName + ' ' + year);
    p.sheet.getRange(p.first, 1, p.days, 1).setNumberFormat('@').setValues(p.labels);
    report.push(p.monthName + ': pronto');
  });
  Logger.log(report.join('\n'));
  return report;
}

function formatLabel(date) {
  return DAY_NAMES[date.getDay()] + ' ' +
         String(date.getDate()).padStart(2, '0') + '/' +
         String(date.getMonth() + 1).padStart(2, '0');
}
