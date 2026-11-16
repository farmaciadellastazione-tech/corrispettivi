// Sovrascrivere lo scontrino di un giorno non deve cancellare le fatture
// registrate a mano (importo in colonna J, n. fattura in colonna M).
const test   = require('node:test');
const assert = require('node:assert');
const fs     = require('node:fs');
const path   = require('node:path');

const code = fs.readFileSync(path.join(__dirname, '..', 'Codice.gs'), 'utf8');

// Foglio finto con supporto alle note di cella (getNote/setNote).
function fakeSheet(dayLabels) {
  const cells = [['NOVEMBRE 2026'], [''], ['Data']].concat(dayLabels.map(l => [l]));
  cells.forEach(r => { while (r.length < 13) r.push(''); });
  const notes = {};
  const key = (r, c) => r + ':' + c;
  return {
    cells, notes,
    getLastRow: () => cells.length,
    getRange: (row, col, nRows = 1, nCols = 1) => ({
      getValue:   () => cells[row - 1][col - 1],
      getValues:  () => cells.slice(row - 1, row - 1 + nRows).map(r => r.slice(col - 1, col - 1 + nCols)),
      setValue:   v  => { cells[row - 1][col - 1] = v; },
      setFormula: f  => { cells[row - 1][col - 1] = f; },
      setValues:  vs => vs.forEach((r, i) => r.forEach((v, j) => { cells[row - 1 + i][col - 1 + j] = v; })),
      getNote:    () => notes[key(row, col)] || '',
      setNote:    t  => { notes[key(row, col)] = t; },
    }),
  };
}

function load(sheet) {
  const SpreadsheetApp = { openById: () => ({ getSheetByName: () => sheet }) };
  return new Function('SpreadsheetApp', code + '\nreturn { writeToSheet, writeFattura };')(SpreadsheetApp);
}

const SCONTRINO = { asl: 0, farmaco: 2000, parafarmaco: 500, varie: 0, servizi0: 0,
                    serviziIva: 6, shopper: 0, dpi: 0, fatture: 0, scontrini: 0 };

test('sovrascrivere lo scontrino non cancella i numeri delle fatture in colonna M', () => {
  const sheet = fakeSheet(['lun 16/11']);
  const app   = load(sheet);

  app.writeFattura({ data: '2026-11-16', importo: 150, note: '20/PA' });
  app.writeFattura({ data: '2026-11-16', importo: 80,  note: '21/PA' });
  app.writeToSheet(SCONTRINO, '2026-11-16', '');
  app.writeToSheet({ ...SCONTRINO, farmaco: 2100 }, '2026-11-16', '');

  assert.strictEqual(sheet.cells[3][12], '20/PA · 21/PA');
});

test('sovrascrivere lo scontrino non cancella gli importi delle fatture in colonna J', () => {
  const sheet = fakeSheet(['lun 16/11']);
  const app   = load(sheet);

  app.writeFattura({ data: '2026-11-16', importo: 150, note: '20/PA' });
  app.writeFattura({ data: '2026-11-16', importo: 80,  note: '21/PA' });
  app.writeToSheet(SCONTRINO, '2026-11-16', '');
  const res = app.writeToSheet({ ...SCONTRINO, farmaco: 2100 }, '2026-11-16', '');

  assert.strictEqual(sheet.cells[3][9], 230);
  assert.strictEqual(res.total, 2100 + 500 + 6 + 230);
});

test('fatture registrate dopo lo scontrino restano se poi lo scontrino viene sovrascritto', () => {
  const sheet = fakeSheet(['lun 16/11']);
  const app   = load(sheet);

  app.writeToSheet(SCONTRINO, '2026-11-16', '');
  app.writeFattura({ data: '2026-11-16', importo: 150, note: '20/PA' });
  app.writeFattura({ data: '2026-11-16', importo: 80,  note: '21/PA' });
  app.writeToSheet(SCONTRINO, '2026-11-16', '');

  assert.strictEqual(sheet.cells[3][9], 230);
  assert.strictEqual(sheet.cells[3][12], '20/PA · 21/PA');
});

test('se lo scontrino ha fatture, sovrascrivendo si sostituisce solo la sua quota', () => {
  const sheet = fakeSheet(['lun 16/11']);
  const app   = load(sheet);

  app.writeFattura({ data: '2026-11-16', importo: 150, note: '20/PA' });
  app.writeToSheet({ ...SCONTRINO, fatture: 40 }, '2026-11-16', '');
  assert.strictEqual(sheet.cells[3][9], 190);

  app.writeToSheet({ ...SCONTRINO, fatture: 50 }, '2026-11-16', '');
  assert.strictEqual(sheet.cells[3][9], 200);

  app.writeToSheet({ ...SCONTRINO, fatture: 0 }, '2026-11-16', '');
  assert.strictEqual(sheet.cells[3][9], 150);
});

test('la nota dello scontrino si aggiunge a quelle delle fatture senza ripetersi', () => {
  const sheet = fakeSheet(['lun 16/11']);
  const app   = load(sheet);

  app.writeFattura({ data: '2026-11-16', importo: 150, note: '20/PA' });
  app.writeToSheet(SCONTRINO, '2026-11-16', 'bilancia');
  app.writeToSheet(SCONTRINO, '2026-11-16', 'bilancia');

  assert.strictEqual(sheet.cells[3][12], '20/PA · bilancia');
});
