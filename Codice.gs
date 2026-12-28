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
    return out(writeToSheet(req.fields, req.date, req.note || '', req.cassa));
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

// Tab della cassa: Cassa 1 = "NOVEMBRE" (il tab storico), Cassa 2 = "NOVEMBRE C2".
function cassaTab(monthName, cassa) {
  return Number(cassa) === 2 ? monthName + ' C2' : monthName;
}

function writeToSheet(fields, dateStr, note, cassa) {
  const date      = new Date(dateStr + 'T12:00:00');
  const year      = date.getFullYear();
  const ssId      = FOGLI[year];
  if (!ssId) throw new Error('Foglio ' + year + ' non configurato nella costante FOGLI');

  const ss        = SpreadsheetApp.openById(ssId);
  const monthName = cassaTab(MONTH_NAMES[date.getMonth()], cassa);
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

  const F     = fields;
  const total = [F.asl, F.farmaco, F.parafarmaco, F.varie, F.servizi0, F.serviziIva, F.shopper, F.dpi]
                .reduce((s, v) => s + (parseFloat(v) || 0), 0) + fatture - (parseFloat(F.scontrini) || 0);

  // La colonna A (data) non si riscrive: Google Fogli in italiano legge
  // "mar 27/10" come 27 marzo 2010 e corrompe tutti i martedì.
  sheet.getRange(targetRow, 2, 1, 10).setValues([[
    n(F.asl), n(F.farmaco), n(F.parafarmaco), n(F.varie),
    n(F.servizi0), n(F.serviziIva), n(F.shopper), n(F.dpi), n(fatture), n(F.scontrini)
  ]]);
  sheet.getRange(targetRow, 12).setFormula(`=SUM(B${targetRow}:J${targetRow})-K${targetRow}`);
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
  // Con due casse si manda la somma (tab "MESE TOT"), altrimenti il tab del mese.
  const sheet     = ss.getSheetByName(monthName + ' TOT') || ss.getSheetByName(monthName);
  if (!sheet) throw new Error('Tab "' + monthName + '" non trovato');
  const lastRow = sheet.getLastRow();
  if (lastRow < 1) throw new Error('Nessun dato nel tab ' + monthName);
  const data = sheet.getRange(1, 1, lastRow, 13).getValues();
  const rows = [];
  data.forEach(r => {
    const label = rowLabel(r[0]);
    if (label !== null) rows.push([label, ...r.slice(1)]);
  });
  if (rows.length === 0) throw new Error('Nessuna riga con dati trovata per ' + monthName + ' ' + year);

  // CSV con BOM per Excel
  const csvLines = [COL_HEADERS.join(';')];
  rows.forEach(r => csvLines.push(r.map(v => String(v).replace(/;/g, ',')).join(';')));
  const csv = '﻿' + csvLines.join('\r\n');

  // Tabella HTML
  let tbl = '<table border="1" cellpadding="6" cellspacing="0" style="border-collapse:collapse;font-family:sans-serif;font-size:13px">';
  tbl += '<thead><tr>' + COL_HEADERS.map(h => `<th style="background:#4f8ef7;color:#fff;padding:6px 10px;text-align:left">${h}</th>`).join('') + '</tr></thead><tbody>';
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
    p.sheet.getRange(p.first, 2, p.days, 10).clearContent();
    p.sheet.getRange(p.first, 13, p.days, 1).clearContent();
    p.sheet.getRange(p.first, 1, p.days, 13).clearNote();
    p.sheet.getRange(p.first, 12, p.days, 1).setFormulas(p.labels.map((_, i) => {
      const row = p.first + i;
      return ['=SUM(B' + row + ':J' + row + ')-K' + row];
    }));
    p.sheet.getRange(1, 1).setNumberFormat('@').setValue(p.monthName + ' ' + year);
    p.sheet.getRange(p.first, 1, p.days, 1).setNumberFormat('@').setValues(p.labels);
    report.push(p.monthName + ': pronto');
  });
  Logger.log(report.join('\n'));
  return report;
}

// Seconda cassa: da lanciare UNA VOLTA dall'editor Apps Script quando arriva il
// secondo registratore, es. preparaCassa2(2026, 12) = da dicembre 2026 in poi.
// Per ogni mese da meseIniziale (1-12) a dicembre copia il tab del mese (Cassa 1) in:
//   "MESE C2"  → stessa struttura, importi (B–K) e note (M) vuoti
//   "MESE TOT" → B–K = somma delle due casse, M = note unite; resta vuoto se lo
//                sono entrambe (giorno a cassa singola)
// La formula del totale (L) e le righe TOTALI/PERCENTUALI restano quelle copiate.
// Prima controlla tutti i mesi: se un tab C2/TOT esiste già o una data non torna
// si ferma senza creare nulla. Il tab della Cassa 1 non viene mai modificato.
function preparaCassa2(year, meseIniziale) {
  const ssId = FOGLI[year];
  if (!ssId) throw new Error('Foglio ' + year + ' non configurato nella costante FOGLI');
  if (!(meseIniziale >= 1 && meseIniziale <= 12)) throw new Error('meseIniziale deve essere tra 1 e 12');
  const ss = SpreadsheetApp.openById(ssId);

  const plans = [];
  for (let m = meseIniziale - 1; m < 12; m++) {
    const monthName = MONTH_NAMES[m];
    const sheet = ss.getSheetByName(monthName);
    if (!sheet) throw new Error('Tab "' + monthName + '" non trovato. Nessuna modifica al foglio.');
    [' C2', ' TOT'].forEach(suf => {
      if (ss.getSheetByName(monthName + suf)) {
        throw new Error('Il tab "' + monthName + suf + '" esiste già. Nessuna modifica al foglio.');
      }
    });
    const colA   = sheet.getRange(1, 1, sheet.getLastRow(), 1).getValues().map(r => r[0]);
    const header = colA.findIndex(v => String(v).trim() === 'Data');
    if (header < 0) throw new Error(monthName + ': intestazione "Data" non trovata. Nessuna modifica al foglio.');
    const days = new Date(year, m + 1, 0).getDate();
    for (let d = 1; d <= days; d++) {
      const exp = formatLabel(new Date(year, m, d, 12));
      if (rowLabel(colA[header + d]) !== exp) {
        throw new Error(monthName + ' riga ' + (header + d + 1) + ': atteso "' + exp + '", trovato "' +
                        colA[header + d] + '". Nessuna modifica al foglio.');
      }
    }
    plans.push({ sheet, monthName, first: header + 2, days });
  }

  // Se qualcosa si blocca a metà (quota, timeout…) si cancellano i tab creati
  // in questa esecuzione, così la funzione si può rilanciare.
  const created = [];
  const copy = (sheet, name) => { const s = sheet.copyTo(ss); created.push(s); return s.setName(name); };
  const report = [];
  try {
    plans.forEach(p => {
      const a = "'" + p.monthName + "'!", b = "'" + p.monthName + " C2'!";
      const sums = [], notes = [], totals = [];
      for (let i = 0; i < p.days; i++) {
        const row = p.first + i;
        sums.push('BCDEFGHIJK'.split('').map(col => {
          const refs = a + col + row + ',' + b + col + row;
          return '=IF(COUNT(' + refs + '),ROUND(SUM(' + refs + '),2),"")';
        }));
        notes.push(['=TEXTJOIN(" · ",TRUE,' + a + 'M' + row + ',' + b + 'M' + row + ')']);
        totals.push(['=SUM(B' + row + ':J' + row + ')-K' + row]);
      }

      const c2 = copy(p.sheet, p.monthName + ' C2');
      c2.getRange(p.first, 2, p.days, 10).clearContent();
      c2.getRange(p.first, 12, p.days, 1).setFormulas(totals);
      c2.getRange(p.first, 13, p.days, 1).clearContent();

      const tot = copy(p.sheet, p.monthName + ' TOT');
      tot.getRange(p.first, 2, p.days, 10).setFormulas(sums);
      tot.getRange(p.first, 12, p.days, 1).setFormulas(totals);
      tot.getRange(p.first, 13, p.days, 1).setFormulas(notes);
      report.push(p.monthName + ': creati "' + p.monthName + ' C2" e "' + p.monthName + ' TOT"');
    });
  } catch (err) {
    created.forEach(s => ss.deleteSheet(s));
    throw new Error(err.message + ' — tab C2/TOT creati in questa esecuzione cancellati, si può rilanciare.');
  }
  Logger.log(report.join('\n'));
  return report;
}

function formatLabel(date) {
  return DAY_NAMES[date.getDay()] + ' ' +
         String(date.getDate()).padStart(2, '0') + '/' +
         String(date.getMonth() + 1).padStart(2, '0');
}
