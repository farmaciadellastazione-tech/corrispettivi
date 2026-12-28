// Colonna "Distributore" (N) dal 2027: incasso trasmesso dal distributore, mai battuto in cassa.
const test   = require('node:test');
const assert = require('node:assert');
const fs     = require('node:fs');
const path   = require('node:path');

const code   = fs.readFileSync(path.join(__dirname, '..', 'Codice.gs'), 'utf8');
const html   = fs.readFileSync(path.join(__dirname, '..', 'index.html'), 'utf8');
const script = html.match(/<script>([\s\S]*?)<\/script>/)[1];
const MONTHS = ['GENNAIO','FEBBRAIO','MARZO','APRILE','MAGGIO','GIUGNO','LUGLIO',
                'AGOSTO','SETTEMBRE','OTTOBRE','NOVEMBRE','DICEMBRE'];
const DN  = ['dom','lun','mar','mer','gio','ven','sab'];
const giorni = (y, m) => new Date(y, m + 1, 0).getDate();
const lab = (y, m, d) => DN[new Date(y, m, d, 12).getDay()] + ' ' +
  String(d).padStart(2, '0') + '/' + String(m + 1).padStart(2, '0');

function monthSheet(year, m, maxCols = 26) {
  const days = giorni(year, m), last = days + 3;
  const cells = [[MONTHS[m] + ' ' + year], [], ['Data']];
  for (let d = 1; d <= days; d++) { const r = [lab(year, m, d)]; r[11] = `=SUM(B${d + 3}:J${d + 3})-K${d + 3}`; cells.push(r); }
  cells.push([], ['TOTALI'], ['PERCENTUALI']);
  cells.forEach(r => { for (let i = 0; i < 26; i++) if (r[i] === undefined) r[i] = ''; });
  const sh = {
    cells, maxCols, formati: [], rompi: false,
    getLastRow: () => cells.length,
    getMaxColumns: () => sh.maxCols,
    insertColumnsAfter: (dopo, quante) => { sh.maxCols += quante; },
    getRange: (row, col, nR = 1, nC = 1) => {
      if (col + nC - 1 > sh.maxCols) throw new Error('fuori dal foglio');
      const each = f => { for (let i = 0; i < nR; i++) for (let j = 0; j < nC; j++) f(row - 1 + i, col - 1 + j, i, j); };
      const range = {
        row, col, nR, nC,
        getValue: () => cells[row - 1][col - 1],
        getValues: () => cells.slice(row - 1, row - 1 + nR).map(r => r.slice(col - 1, col - 1 + nC)),
        setValue: v => { cells[row - 1][col - 1] = v; return range; },
        setValues: vs => { each((r, c, i, j) => { cells[r][c] = vs[i][j]; }); return range; },
        setFormula: f => { if (sh.rompi) throw new Error('errore simulato'); cells[row - 1][col - 1] = f; return range; },
        setFormulas: fs => { if (sh.rompi) throw new Error('errore simulato'); each((r, c, i, j) => { cells[r][c] = fs[i][j]; }); return range; },
        setNumberFormat: () => range, clearNote: () => range,
        clearContent: () => { each((r, c) => { cells[r][c] = ''; }); return range; },
        copyTo: dest => { sh.formati.push([col, dest.col]); },
        getNote: () => '', setNote: () => range,
      };
      return range;
    },
  };
  return sh;
}

function load(year = 2027, maxCols) {
  const sheets = {}, email = [];
  MONTHS.forEach((n, m) => { sheets[n] = monthSheet(year, m, maxCols); });
  const ss = { getSheetByName: n => sheets[n] || null, getUrl: () => 'https://example.invalid/foglio' };
  const SpreadsheetApp = { openById: () => ss, CopyPasteType: { PASTE_FORMAT: 'formato' } };
  const ContentService = { createTextOutput: t => ({ setMimeType: () => t }), MimeType: { JSON: 'json' } };
  const api = new Function('SpreadsheetApp', 'Logger', 'MailApp', 'Utilities', 'ContentService',
    code + '\nreturn { aggiungiDistributore, writeDistributore, writeToSheet, writeFattura, sendMonthReport, preparaAnno, doPost, FOGLI };')(
    SpreadsheetApp, { log() {} }, { sendEmail: m => email.push(m) }, { newBlob: (data, type, name) => ({ data, type, name }) }, ContentService);
  return { ...api, sheets, email };
}
const pronto = () => { const a = load(); a.aggiungiDistributore(2027); return a; };
const riga = (a, mese, d) => a.sheets[mese].cells[d + 2];
const SCONTRINO = { asl: 0, farmaco: 100, parafarmaco: 0, varie: 0, servizi0: 0, serviziIva: 0, shopper: 0, dpi: 0, fatture: 0, scontrini: 0 };
const copia = a => JSON.stringify(MONTHS.map(m => a.sheets[m].cells));

test('aggiungiDistributore: intestazione, totali e formule del giorno in tutti i mesi', () => {
  const a = pronto();
  MONTHS.forEach((name, m) => {
    const c = a.sheets[name].cells, k = giorni(2027, m), tot = k + 5;
    assert.strictEqual(c[2][13], 'Distributore');
    for (let d = 1; d <= k; d++) {
      const r = d + 3;
      assert.strictEqual(c[r - 1][11], `=SUM(B${r}:J${r})-K${r}+N${r}`);
      assert.strictEqual(c[r - 1][13], '');
    }
    assert.strictEqual(c[tot - 1][13], `=SUM(N4:N${k + 3})`);
    assert.strictEqual(c[tot][13], `=IFERROR(N${tot}/$L$${tot},0)`);
    assert.deepStrictEqual(a.sheets[name].formati, [[11, 14]]);
  });
});

test('aggiungiDistributore aggiunge la colonna se il foglio finisce a M', () => {
  const a = load(2027, 13);
  a.aggiungiDistributore(2027);
  assert.strictEqual(a.sheets.GENNAIO.maxCols, 14);
  assert.strictEqual(a.sheets.GENNAIO.cells[2][13], 'Distributore');
});

test('aggiungiDistributore rilanciata non cambia nulla, neanche gli importi inseriti', () => {
  const a = pronto();
  a.writeDistributore({ data: '2027-01-04', importo: 500 });
  const prima = copia(a);
  a.aggiungiDistributore(2027);
  assert.strictEqual(copia(a), prima);
});

test('aggiungiDistributore interrotta a metà si può rilanciare', () => {
  const a = load();
  a.sheets.MAGGIO.rompi = true;
  assert.throws(() => a.aggiungiDistributore(2027), /simulato/);
  a.sheets.MAGGIO.rompi = false;
  a.aggiungiDistributore(2027);
  MONTHS.forEach(n => assert.strictEqual(a.sheets[n].cells[2][13], 'Distributore'));
});

test('aggiungiDistributore non tocca il 2026 e si ferma se la colonna N è già usata o le date non tornano', () => {
  const v = load(2026); const prima = copia(v);
  assert.throws(() => v.aggiungiDistributore(2026), /2026/);
  assert.strictEqual(copia(v), prima);
  const b = load(); b.sheets.DICEMBRE.cells[10][13] = 'altro'; const pb = copia(b);
  assert.throws(() => b.aggiungiDistributore(2027), /DICEMBRE/);
  assert.strictEqual(copia(b), pb);
  const c = load(); c.sheets.DICEMBRE.cells[10][0] = 'xxx'; const pc = copia(c);
  assert.throws(() => c.aggiungiDistributore(2027), /DICEMBRE/);
  assert.strictEqual(copia(c), pc);
});

test('incasso e scontrino non si toccano, in qualunque ordine', () => {
  const a = pronto();
  a.writeDistributore({ data: '2027-01-04', importo: 6969 });
  const res = a.writeToSheet(SCONTRINO, '2027-01-04', '');
  a.writeToSheet({ ...SCONTRINO, farmaco: 120 }, '2027-01-04', '');
  assert.strictEqual(riga(a, 'GENNAIO', 4)[13], 6969);
  assert.strictEqual(riga(a, 'GENNAIO', 4)[2], 120);
  assert.strictEqual(riga(a, 'GENNAIO', 4)[11], '=SUM(B7:J7)-K7+N7');
  assert.strictEqual(res.total, 7069);

  a.writeToSheet(SCONTRINO, '2027-01-05', '');
  a.writeDistributore({ data: '2027-01-05', importo: 50 });
  assert.strictEqual(riga(a, 'GENNAIO', 5)[2], 100);
  assert.strictEqual(riga(a, 'GENNAIO', 5)[13], 50);
});

test('se c\'è già un incasso non scrive e lo dice; poi somma o sostituisce', () => {
  const a = pronto(), r = () => riga(a, 'GENNAIO', 4);
  assert.strictEqual(a.writeDistributore({ data: '2027-01-04', importo: 100.10, note: 'distributore' }).totale, 100.10);
  assert.deepStrictEqual(a.writeDistributore({ data: '2027-01-04', importo: 50 }), { esistente: 100.10, data: 'lun 04/01' });
  assert.strictEqual(r()[13], 100.10);
  assert.strictEqual(a.writeDistributore({ data: '2027-01-04', importo: 50.20, modo: 'somma', atteso: 100.10, note: 'distributore' }).totale, 150.30);
  assert.strictEqual(r()[12], 'distributore');
  a.writeDistributore({ data: '2027-01-04', importo: 80, modo: 'sostituisci', atteso: 150.30 });
  assert.strictEqual(r()[13], 80);
});

test('se nel frattempo l\'importo è cambiato (doppio invio) chiede di nuovo invece di sommare', () => {
  const a = pronto();
  a.writeDistributore({ data: '2027-01-04', importo: 100 });
  const req = { data: '2027-01-04', importo: 50, modo: 'somma', atteso: 100 };
  a.writeDistributore(req);
  assert.strictEqual(a.writeDistributore(req).esistente, 150);
  assert.strictEqual(riga(a, 'GENNAIO', 4)[13], 150);
});

test('importi non validi o foglio senza colonna: errore, nulla di scritto', () => {
  const a = pronto(), prima = copia(a);
  ['', 'abc', -5, 0].forEach(importo => assert.throws(() => a.writeDistributore({ data: '2027-01-04', importo }), /mporto/));
  assert.strictEqual(copia(a), prima);
  const v = load(2026), pv = copia(v);
  assert.throws(() => v.writeDistributore({ data: '2026-12-29', importo: 10 }), /Distributore/);
  assert.strictEqual(copia(v), pv);
});

test('senza la colonna, scontrino e report restano come prima', () => {
  const v = load(2026);
  v.writeToSheet(SCONTRINO, '2026-12-29', '');
  assert.strictEqual(riga(v, 'DICEMBRE', 29)[11], '=SUM(B32:J32)-K32');
  v.sendMonthReport(2026, 12);
  assert.doesNotMatch(v.email[0].htmlBody, /Distributore/);
  assert.strictEqual(v.email[0].attachments[0].data.split('\r\n')[1].split(';').length, 13);
});

test('il report ha la colonna Distributore separata', () => {
  const a = pronto();
  a.writeDistributore({ data: '2027-01-04', importo: 6969 });
  a.sendMonthReport(2027, 1);
  const righe = a.email[0].attachments[0].data.split('\r\n').map(r => r.split(';'));
  assert.strictEqual(righe[0][13], 'Distributore');
  assert.strictEqual(righe[4][13], '6969');
  assert.match(a.email[0].htmlBody, /Distributore/);
});

test('preparaAnno 2028 svuota anche il distributore e tiene la formula (a parte febbraio bisestile)', () => {
  const a = pronto();
  a.writeDistributore({ data: '2027-01-04', importo: 6969 });
  a.FOGLI[2028] = 'copia';
  a.sheets.FEBBRAIO.cells.splice(31, 0, Object.assign(Array(26).fill(''), { 0: 'lun 01/03' }));
  a.preparaAnno(2028);
  assert.strictEqual(riga(a, 'GENNAIO', 4)[0], lab(2028, 0, 4));
  assert.strictEqual(riga(a, 'GENNAIO', 4)[13], '');
  assert.strictEqual(riga(a, 'GENNAIO', 4)[11], '=SUM(B7:J7)-K7+N7');
  assert.strictEqual(a.sheets.GENNAIO.cells[2][13], 'Distributore');
});

test('doPost instrada writeDistributore', () => {
  const a = pronto();
  const r = JSON.parse(a.doPost({ postData: { contents: JSON.stringify({ action: 'writeDistributore', data: '2027-01-04', importo: 10 }) } }));
  assert.strictEqual(r.totale, 10);
});

// --- app -----------------------------------------------------------------------
function loadApp(risposte) {
  const els = {}, inviati = [];
  const fakeEl = () => ({ style: {}, value: '', disabled: false, textContent: '', innerHTML: '', className: '',
    classList: { add() {}, remove() {}, toggle() {} }, addEventListener() {}, scrollIntoView() {}, appendChild() {}, remove() {} });
  const document = { getElementById: id => (els[id] ||= fakeEl()), querySelectorAll: () => [], createElement: fakeEl, body: fakeEl() };
  const fetch = async (u, o) => { inviati.push(JSON.parse(o.body)); return { text: async () => JSON.stringify(risposte.shift()) }; };
  const api = new Function('document', 'window', 'navigator', 'localStorage', 'fetch',
    script + '\nreturn { leggiImporto, registraDistributore, annullaDistributore };')(
    document, { addEventListener() {} }, {}, { getItem: () => null, setItem() {} }, fetch);
  return { api, el: document.getElementById, inviati };
}

test('leggiImporto capisce punti e virgole all\'italiana', () => {
  const { leggiImporto } = loadApp([]).api;
  [['6.969,00', 6969], ['6969,5', 6969.5], ['6.969', 6969], ['12.50', 12.5], ['1.234.567,89', 1234567.89], [' € 80 ', 80]]
    .forEach(([t, v]) => assert.strictEqual(leggiImporto(t), v, t));
  ['', 'abc', '1,2,3', '-5', '0', '12a'].forEach(t => assert.strictEqual(leggiImporto(t), null, t));
});

test('app: registra l\'incasso e svuota i campi', async () => {
  const { api, el, inviati } = loadApp([{ ok: true, data: 'lun 04/01', totale: 6969 }]);
  el('dis-data').value = '2027-01-04'; el('dis-importo').value = '6.969,00'; el('dis-note').value = 'distributore';
  await api.registraDistributore();
  assert.deepStrictEqual(inviati, [{ action: 'writeDistributore', data: '2027-01-04', importo: 6969, note: 'distributore' }]);
  assert.match(el('dis-result').textContent, /6\.969,00/);
  assert.strictEqual(el('dis-importo').value, '');
});

test('app: se c\'è già un importo chiede se sommare o sostituire', async () => {
  const { api, el, inviati } = loadApp([{ esistente: 100, data: 'lun 04/01' }, { ok: true, data: 'lun 04/01', totale: 150 }]);
  el('dis-data').value = '2027-01-04'; el('dis-importo').value = '50';
  await api.registraDistributore();
  assert.strictEqual(el('dis-scelta').style.display, 'flex');
  assert.match(el('dis-result').textContent, /100,00/);
  assert.strictEqual(el('dis-importo').value, '50');
  await api.registraDistributore('somma');
  assert.strictEqual(inviati[1].modo, 'somma');
  assert.strictEqual(inviati[1].atteso, 100);
  assert.strictEqual(el('dis-scelta').style.display, 'none');
});

test('app: se dopo la domanda cambiano data o importo, vale quanto era stato chiesto', async () => {
  const { api, el, inviati } = loadApp([{ esistente: 100, data: 'lun 04/01' }, { ok: true, data: 'lun 04/01', totale: 150 }]);
  el('dis-data').value = '2027-01-04'; el('dis-importo').value = '50';
  await api.registraDistributore();
  el('dis-data').value = '2027-01-05'; el('dis-importo').value = '70';
  await api.registraDistributore('somma');
  assert.strictEqual(inviati[1].data, '2027-01-04');
  assert.strictEqual(inviati[1].importo, 50);
});

test('app: annulla e importo non valido non inviano nulla', async () => {
  const { api, el, inviati } = loadApp([{ esistente: 100, data: 'lun 04/01' }]);
  el('dis-data').value = '2027-01-04'; el('dis-importo').value = 'abc';
  await api.registraDistributore();
  assert.strictEqual(inviati.length, 0);
  assert.match(el('dis-result').textContent, /mporto/);
  el('dis-importo').value = '50';
  await api.registraDistributore();
  api.annullaDistributore();
  await api.registraDistributore('somma');
  assert.strictEqual(inviati.length, 1);
});
