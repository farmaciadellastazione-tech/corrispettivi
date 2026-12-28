// Lettura dello scontrino "REPARTI GIORNO" della cassa nuova (node --test, DOM finto).
const test   = require('node:test');
const assert = require('node:assert');
const fs     = require('node:fs');
const path   = require('node:path');

const html   = fs.readFileSync(path.join(__dirname, '..', 'index.html'), 'utf8');
const script = html.match(/<script>([\s\S]*?)<\/script>/)[1];

function fakeEl() {
  const listeners = {};
  return {
    style: {}, value: '', checked: false, disabled: false, textContent: '', innerHTML: '', src: '', className: '',
    children: [], listeners,
    classList: { add() {}, remove() {}, toggle() {} },
    addEventListener(t, f) { listeners[t] = f; }, scrollIntoView() {}, remove() {},
    appendChild(c) { this.children.push(c); },
  };
}

function loadApp(geminiJson) {
  const els = {}, scritture = [], richieste = [];
  const fetch = async (url, opts) => {
    if (url.includes('generativelanguage')) {
      richieste.push(JSON.parse(opts.body));
      return { json: async () => ({ candidates: [{ finishReason: 'STOP', content: { parts: [{ text: JSON.stringify(geminiJson) }] } }] }) };
    }
    scritture.push(JSON.parse(opts.body));
    return { text: async () => JSON.stringify({ date: 'lun 28/12', tab: 'DICEMBRE', total: 100 }) };
  };
  const document = {
    getElementById: id => (els[id] ||= fakeEl()),
    querySelectorAll: () => [],
    createElement: () => fakeEl(),
    body: fakeEl(),
  };
  const localStorage = { getItem: k => (k === 'gemini_key' ? 'chiave' : null), setItem() {} };
  const api = new Function('document', 'window', 'navigator', 'localStorage', 'fetch',
    script + `\nreturn { leggiReparti, renderResult, assegnaReparto, writeToSheet, resetAll,
      analizza: () => { imgB64 = 'x'; return analyzeImage(); } };`)(
    document, { addEventListener() {} }, {}, localStorage, fetch);
  // Il DOM finto non crea gli input da innerHTML: si riempiono come farebbe il browser.
  const mostra = data => {
    ['asl','farmaco','parafarmaco','varie','servizi0','serviziIva','shopper','dpi','fatture','scontrini'].forEach(k => {
      document.getElementById('f-' + k).value = data[k] ? data[k].toFixed(2).replace('.', ',') : '';
    });
    api.renderResult(data);
  };
  return { api, el: document.getElementById, scritture, richieste, mostra };
}

const rep = (nome, lordo, sconto = 0) => ({ nome, lordo, sconto });
// Scontrino vero del 28/12/2026
const SCONTRINO = {
  data: '2026-12-28', totaleLordo: 3935.24, totaleSconto: -184.10,
  reparti: [rep('FARMACO', 3204.96, -121.87), rep('VARIE', 15.90), rep('PARAFARMACO', 674.78, -62.23), rep('VARIE 05', 39.60)],
};
// Stessi importi, ma con un reparto senza colonna certa al posto di VARIE 05
const CON_ESENTI = { ...SCONTRINO, reparti: [...SCONTRINO.reparti.slice(0, 3), rep('PRODOTTI ESENTI', 39.60)] };
const conReparti = reparti => ({
  data: '2026-12-29', reparti,
  totaleLordo:  reparti.reduce((s, r) => s + r.lordo, 0),
  totaleSconto: reparti.reduce((s, r) => s + r.sconto, 0),
});

test('scontrino vero: importi netti, tolto lo sconto di ogni reparto', () => {
  const r = loadApp().api.leggiReparti(SCONTRINO);
  assert.strictEqual(r.data, '2026-12-28');
  assert.strictEqual(r.farmaco, 3083.09);
  assert.strictEqual(r.parafarmaco, 612.55);
  assert.strictEqual(r.varie, 55.50);   // VARIE 15,90 + VARIE 05 39,60
  assert.strictEqual(r.avviso, '');
});

test('VARIE 05 (occhiali da lettura) va in Varie senza chiedere', () => {
  const r = loadApp().api.leggiReparti(SCONTRINO);
  assert.deepStrictEqual(r.daAssegnare, []);
  assert.strictEqual(r.dpi, 0);
});

test('i reparti si riconoscono dal nome, anche con "REPARTO" davanti o in minuscolo', () => {
  const r = loadApp().api.leggiReparti(conReparti([
    rep('REPARTO ASL', 1), rep('Varie 04', 2), rep('SERVIZI NON DETRAIBILI', 4), rep('NOLEGGI e SERVIZI', 8),
    rep('SERVIZI ESENTI', 16), rep('SHOPPER', 32), rep('DPI', 64),
  ]));
  assert.deepStrictEqual([r.asl, r.varie, r.serviziIva, r.servizi0, r.shopper, r.dpi], [1, 2, 12, 16, 32, 64]);
  assert.deepStrictEqual(r.daAssegnare, []);
});

test('PRODOTTI ESENTI e nomi sconosciuti vanno assegnati a mano', () => {
  const r = loadApp().api.leggiReparti(conReparti([rep('PRODOTTI ESENTI', 5), rep('REPARTO 9', 7), rep('FARMACO', 1)]));
  assert.deepStrictEqual(r.daAssegnare.map(x => x.importo), [5, 7]);
});

test('se la somma dei reparti non torna con il totale compare un avviso', () => {
  const app = loadApp();
  const r = app.api.leggiReparti({ ...SCONTRINO, reparti: SCONTRINO.reparti.slice(0, 3) });
  assert.match(r.avviso, /3\.?711,54/);
  assert.match(r.avviso, /3\.?751,14/);
  app.mostra(r);
  assert.strictEqual(app.el('warn-lettura').style.display, 'block');
  app.mostra(app.api.leggiReparti(SCONTRINO));
  assert.strictEqual(app.el('warn-lettura').style.display, 'none');
});

test('se la data non si legge compare un avviso', () => {
  assert.match(loadApp().api.leggiReparti({ ...SCONTRINO, data: '' }).avviso, /data/i);
});

test('scontrino di azzeramento (senza reparti): errore che dice quale fotografare', () => {
  assert.throws(() => loadApp().api.leggiReparti({ data: '2026-12-28', reparti: [], totaleLordo: 0, totaleSconto: 0 }), /REPARTI GIORNO/);
});

test('finché un reparto non ha la colonna non si scrive nel foglio', async () => {
  const app = loadApp();
  app.mostra(app.api.leggiReparti(CON_ESENTI));
  await app.api.writeToSheet();
  assert.strictEqual(app.scritture.length, 0);
  assert.match(app.el('error-box').textContent, /PRODOTTI ESENTI/);
});

test('scelta la colonna l\'importo si somma lì; cambiando idea si sposta', async () => {
  const app = loadApp();
  app.mostra(app.api.leggiReparti(CON_ESENTI));
  app.api.assegnaReparto(0, 'varie');
  assert.strictEqual(app.el('f-varie').value, '55,50');
  app.api.assegnaReparto(0, 'dpi');
  assert.strictEqual(app.el('f-varie').value, '15,90');
  assert.strictEqual(app.el('f-dpi').value, '39,60');

  await app.api.writeToSheet();
  assert.strictEqual(app.scritture.length, 1);
  assert.strictEqual(app.scritture[0].date, '2026-12-28');
  assert.strictEqual(app.scritture[0].fields.dpi, 39.6);
  assert.strictEqual(app.scritture[0].fields.farmaco, 3083.09);
});

test('tolta la scelta, l\'importo esce dalla colonna e la scrittura è di nuovo bloccata', async () => {
  const app = loadApp();
  app.mostra(app.api.leggiReparti(CON_ESENTI));
  app.api.assegnaReparto(0, 'dpi');
  app.api.assegnaReparto(0, '');
  assert.strictEqual(app.el('f-dpi').value, '');
  await app.api.writeToSheet();
  assert.strictEqual(app.scritture.length, 0);
});

test('"Nuovo scontrino" dimentica i reparti da assegnare', async () => {
  const app = loadApp();
  app.mostra(app.api.leggiReparti(CON_ESENTI));
  app.api.resetAll();
  app.mostra({ data: '2026-12-29', farmaco: 100 });
  await app.api.writeToSheet();
  assert.strictEqual(app.scritture.length, 1);
});

test('analyzeImage chiede i reparti a Gemini e mostra il risultato', async () => {
  const app = loadApp(CON_ESENTI);
  await app.api.analizza();
  assert.notStrictEqual(app.el('error-box').style.display, 'block');
  assert.strictEqual(app.el('date-input').value, '2026-12-28');
  assert.strictEqual(app.el('assegna-box').style.display, 'block');
  const schema = app.richieste[0].generationConfig.responseSchema;
  assert.ok(schema.properties.reparti && schema.properties.totaleLordo && schema.properties.totaleSconto);
});

test('dopo aver scelto la colonna e scritto, il messaggio di errore sparisce', async () => {
  const app = loadApp();
  app.mostra(app.api.leggiReparti(CON_ESENTI));
  await app.api.writeToSheet();
  assert.strictEqual(app.el('error-box').style.display, 'block');
  app.api.assegnaReparto(0, 'varie');
  await app.api.writeToSheet();
  assert.strictEqual(app.scritture.length, 1);
  assert.strictEqual(app.el('error-box').style.display, 'none');
});

test('sconto letto senza il segno meno: avviso, anche se i totali tornano', () => {
  const r = loadApp().api.leggiReparti(conReparti([rep('FARMACO', 3204.96, 121.87), rep('PARAFARMACO', 674.78, 62.23)]));
  assert.match(r.avviso, /sconto/i);
});

test('un reparto negativo (annullo) non finisce da solo nella sua colonna', async () => {
  const app = loadApp();
  const r = app.api.leggiReparti(conReparti([rep('ASL', -20), rep('FARMACO', 100)]));
  assert.strictEqual(r.asl, 0);
  assert.deepStrictEqual(r.daAssegnare, [{ nome: 'ASL', importo: -20 }]);
  // assegnato a "Scont. annullati" va in positivo: il foglio lo sottrae già
  app.mostra(r);
  app.api.assegnaReparto(0, 'scontrini');
  assert.strictEqual(app.el('f-scontrini').value, '20,00');
  await app.api.writeToSheet();
  assert.strictEqual(app.scritture.length, 1);
  assert.strictEqual(app.scritture[0].fields.scontrini, 20);
});

test('tra le colonne da scegliere ci sono anche Fatture e Scont. annullati', () => {
  const app = loadApp();
  app.mostra(app.api.leggiReparti(conReparti([rep('FATTURE', 150), rep('FARMACO', 100)])));
  const select = app.el('assegna-rows').children[0].children[1];
  assert.match(select.innerHTML, /value="fatture"/);
  assert.match(select.innerHTML, /value="scontrini"/);
});

test('se il totale non è quello dello scontrino si scrive solo premendo una seconda volta', async () => {
  const app = loadApp();
  app.mostra(app.api.leggiReparti(CON_ESENTI));
  app.el('f-dpi').value = '39,60';          // scritto a mano...
  app.api.assegnaReparto(0, 'dpi');         // ...e poi anche scelto: 79,20
  await app.api.writeToSheet();
  assert.strictEqual(app.scritture.length, 0);
  assert.match(app.el('error-box').textContent, /3\.790,74.*3\.751,14/);

  app.el('f-dpi').value = '100,00';         // totale cambiato: serve una nuova conferma
  await app.api.writeToSheet();
  assert.strictEqual(app.scritture.length, 0);
  await app.api.writeToSheet();             // stesso totale, seconda pressione: voluto
  assert.strictEqual(app.scritture.length, 1);
  assert.strictEqual(app.scritture[0].fields.dpi, 100);
});
