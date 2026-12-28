// preparaAnno(2027): trasforma la copia del foglio 2026 in un foglio 2027 vuoto (node --test).
const test = require('node:test');
const assert = require('node:assert');
const fs = require('node:fs');
const path = require('node:path');

const code = fs.readFileSync(path.join(__dirname, '..', 'Codice.gs'), 'utf8');
const MONTHS = ['GENNAIO','FEBBRAIO','MARZO','APRILE','MAGGIO','GIUGNO','LUGLIO',
                'AGOSTO','SETTEMBRE','OTTOBRE','NOVEMBRE','DICEMBRE'];
const DN = ['dom','lun','mar','mer','gio','ven','sab'];
const daysIn = (y, m) => new Date(y, m + 1, 0).getDate();
const lab = (y, m, d) => DN[new Date(y, m, d, 12).getDay()] + ' ' +
  String(d).padStart(2, '0') + '/' + String(m + 1).padStart(2, '0');

// Tab come quello vero: titolo, riga vuota, "Data", i giorni, riga vuota, TOTALI, vuota, PERCENTUALI.
function monthSheet(year, m) {
  const days = daysIn(year, m), last = days + 3;
  const cells = [[MONTHS[m] + ' ' + year], [], ['Data']];
  for (let d = 1; d <= days; d++) {
    const r = [lab(year, m, d)];
    r[2] = 100 + d; r[9] = 50; r[10] = 5;
    r[11] = d === 24 ? 2657.52 : `=SUM(B${d + 3}:J${d + 3})-K${d + 3}`;   // un totale fisso, come a giugno
    r[12] = 'n.' + d;
    cells.push(r);
  }
  cells.push([], ['TOTALI', `=SUM(B4:B${last})`], [], ['PERCENTUALI', `=IFERROR(B${last + 2}/$L$${last + 2},0)`]);
  cells.forEach(r => { for (let i = 0; i < 13; i++) if (r[i] === undefined) r[i] = ''; });
  const notes = new Map(), formats = {};
  for (let d = 1; d <= days; d++) notes.set((d + 3) + ',10', 'da scontrino: 0');
  const sh = {
    cells, notes, formats, failOnClear: false,
    getLastRow: () => cells.length,
    getRange: (row, col, nR = 1, nC = 1) => {
      const each = f => { for (let i = 0; i < nR; i++) for (let j = 0; j < nC; j++) f(row + i, col + j, i, j); };
      const range = {
        getValues:       () => cells.slice(row - 1, row - 1 + nR).map(r => r.slice(col - 1, col - 1 + nC)),
        setValue:        v  => { cells[row - 1][col - 1] = v; return range; },
        setValues:       vs => { each((r, c, i, j) => { cells[r - 1][c - 1] = vs[i][j]; }); return range; },
        setFormulas:     fs => { each((r, c, i, j) => { cells[r - 1][c - 1] = fs[i][j]; }); return range; },
        setNumberFormat: f  => { each((r, c) => { formats[r + ',' + c] = f; }); return range; },
        clearNote:       () => { each((r, c) => { notes.delete(r + ',' + c); }); return range; },
        clearContent:    () => {
          if (sh.failOnClear) throw new Error('errore simulato');
          each((r, c) => { cells[r - 1][c - 1] = ''; }); return range;
        },
      };
      return range;
    },
  };
  return sh;
}

function load(yearInSheet) {
  const sheets = {}, opened = [];
  MONTHS.forEach((n, m) => { sheets[n] = monthSheet(yearInSheet, m); });
  const SpreadsheetApp = { openById: id => { opened.push(id); return { getSheetByName: n => sheets[n] || null }; } };
  const api = new Function('SpreadsheetApp', 'Logger', code + '\nreturn { preparaAnno, FOGLI };')(SpreadsheetApp, { log() {} });
  return { ...api, sheets, opened };
}
const snapshot = sheets => JSON.stringify(MONTHS.map(n => sheets[n] && [sheets[n].cells, [...sheets[n].notes]]));

test('il foglio 2027 è configurato ed è diverso da quello 2026', () => {
  const { FOGLI } = load(2026);
  assert.ok(FOGLI[2027]);
  assert.notStrictEqual(FOGLI[2027], FOGLI[2026]);
});

test('preparaAnno svuota i 12 mesi e scrive titoli e date 2027 come testo', () => {
  const { preparaAnno, sheets, opened, FOGLI } = load(2026);
  preparaAnno(2027);
  assert.deepStrictEqual(opened, [FOGLI[2027]]);
  MONTHS.forEach((name, m) => {
    const s = sheets[name], days = daysIn(2027, m);
    assert.strictEqual(s.cells[0][0], name + ' 2027');
    assert.strictEqual(s.formats['1,1'], '@');
    for (let d = 1; d <= days; d++) {
      const row = d + 3, r = s.cells[row - 1];
      assert.strictEqual(r[0], lab(2027, m, d));
      assert.strictEqual(s.formats[row + ',1'], '@');
      assert.deepStrictEqual(r.slice(1, 11), Array(10).fill(''));
      assert.strictEqual(r[11], `=SUM(B${row}:J${row})-K${row}`);
      assert.strictEqual(r[12], '');
    }
    assert.strictEqual(s.notes.size, 0);
  });
  assert.strictEqual(sheets.GENNAIO.cells[3][0], 'ven 01/01');
});

test('preparaAnno non tocca intestazioni, TOTALI e PERCENTUALI', () => {
  const { preparaAnno, sheets } = load(2026);
  const tail = s => JSON.stringify([s.cells[2], s.cells.slice(-4)]);
  const before = MONTHS.map(n => tail(sheets[n]));
  preparaAnno(2027);
  assert.deepStrictEqual(MONTHS.map(n => tail(sheets[n])), before);
});

test('rilanciata su un foglio già pronto non cancella i dati inseriti nel frattempo', () => {
  const { preparaAnno, sheets } = load(2026);
  preparaAnno(2027);
  sheets.GENNAIO.cells[4][2] = 2500;
  sheets.GENNAIO.notes.set('5,10', 'da scontrino: 0');
  const before = snapshot(sheets);
  preparaAnno(2027);
  assert.strictEqual(snapshot(sheets), before);
});

test('rifiuta il foglio 2026 e gli anni non configurati, senza aprire né modificare nulla', () => {
  const { preparaAnno, sheets, opened } = load(2026);
  const before = snapshot(sheets);
  assert.throws(() => preparaAnno(2026), /2026/);
  assert.throws(() => preparaAnno(), /non configurato/);
  assert.throws(() => preparaAnno(2031), /2031/);
  assert.deepStrictEqual(opened, []);
  assert.strictEqual(snapshot(sheets), before);
});

test('rifiuta se due anni puntano per errore allo stesso foglio', () => {
  const { preparaAnno, FOGLI, sheets } = load(2026);
  const before = snapshot(sheets);
  FOGLI[2027] = FOGLI[2026];
  assert.throws(() => preparaAnno(2027), /2026/);
  assert.strictEqual(snapshot(sheets), before);
});

test('se una data non torna o manca un tab si ferma senza modificare nulla', () => {
  const a = load(2026);
  a.sheets.DICEMBRE.cells[10][0] = 'xxx';
  const before = snapshot(a.sheets);
  assert.throws(() => a.preparaAnno(2027), /DICEMBRE/);
  assert.strictEqual(snapshot(a.sheets), before);

  const b = load(2026);
  b.sheets.DICEMBRE = null;
  const beforeB = snapshot(b.sheets);
  assert.throws(() => b.preparaAnno(2027), /DICEMBRE/);
  assert.strictEqual(snapshot(b.sheets), beforeB);
});

test('se si blocca a metà si può rilanciare e completa i mesi mancanti', () => {
  const { preparaAnno, sheets } = load(2026);
  sheets.MAGGIO.failOnClear = true;
  assert.throws(() => preparaAnno(2027), /errore simulato/);
  sheets.MAGGIO.failOnClear = false;
  preparaAnno(2027);
  MONTHS.forEach((name, m) => {
    assert.strictEqual(sheets[name].cells[3][0], lab(2027, m, 1));
    assert.strictEqual(sheets[name].cells[3][2], '');
  });
});
