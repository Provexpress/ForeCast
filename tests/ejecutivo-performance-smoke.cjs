const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const elements = new Map();
const makeEl = (id = '') => ({
  id,
  value: '',
  innerHTML: '',
  textContent: '',
  style: {},
  dataset: {},
  disabled: false,
  parentElement: null,
  classList: { add() {}, remove() {}, contains() { return false; } },
  setAttribute() {},
  removeAttribute() {},
  addEventListener() {},
  removeEventListener() {},
  querySelectorAll() { return []; },
  querySelector() { return null; },
  appendChild() {},
  remove() {},
  getBoundingClientRect() { return { left: 0, top: 0, right: 0, bottom: 0, width: 0, height: 0 }; }
});
const getElement = id => {
  if (!elements.has(id)) elements.set(id, makeEl(id));
  return elements.get(id);
};

[
  'trm-input',
  'sel-ejecutivo',
  'sel-ej-mes',
  'sel-ej-estado',
  'persona-grid',
  'ejecutivo-content',
  'bar-ej-lineas',
  'donut-ej-est',
  'leg-ej-est'
].forEach(getElement);

const doc = {
  body: makeEl('body'),
  head: makeEl('head'),
  documentElement: makeEl('html'),
  getElementById: getElement,
  querySelectorAll() { return []; },
  querySelector() { return null; },
  createElement: makeEl,
  addEventListener() {},
  removeEventListener() {}
};

const ctx = {
  window: {
    addEventListener() {},
    removeEventListener() {},
    location: { origin: 'https://provexpress.github.io', pathname: '/ForeCast/', search: '', href: '' }
  },
  document: doc,
  localStorage: { getItem() { return null; }, setItem() {}, removeItem() {} },
  sessionStorage: { getItem() { return null; }, setItem() {}, removeItem() {} },
  navigator: {},
  fetch: async () => ({ ok: false, json: async () => ({}) }),
  alert() {},
  confirm() { return true; },
  CURRENT_USER: { role: 'gerencia', email: 'especialista.preventa@provexpress.com.co' },
  console,
  setTimeout,
  clearTimeout,
  URL,
  Intl,
  Date,
  Math,
  JSON,
  Set,
  Map,
  Array,
  Object,
  String,
  Number,
  Boolean,
  RegExp,
  Error,
  Promise,
  Blob
};
ctx.globalThis = ctx.window;
ctx.window.window = ctx.window;
ctx.window.document = doc;
ctx.window.CURRENT_USER = ctx.CURRENT_USER;

const repoRoot = path.resolve(__dirname, '..');
vm.runInNewContext(fs.readFileSync(path.join(repoRoot, 'src/config/estructura-comercial-2026.js'), 'utf8'), ctx);
vm.runInNewContext(fs.readFileSync(path.join(repoRoot, 'src/scripts/main.js'), 'utf8'), ctx);

const execEntries = Object.values(ctx.window.ESTRUCTURA_COMERCIAL_2026.ejecutivos);
const fakeRows = [];
for (let i = 0; i < 15000; i++) {
  const exec = execEntries[i % execEntries.length];
  const rawName = (i % 7 === 0 && exec.aliases && exec.aliases[0]) ? exec.aliases[0] : exec.nombre;
  fakeRows.push({
    COMERCIAL: rawName,
    DIRECTOR: 'Grupo ' + exec.grupo,
    'FECHA DIA/MES/AÑO': '2026-12-10',
    'MONTO VENTA CLIENTE': 1000000,
    'MONEDA 2': 'COP',
    ESTADO: 'PENDIENTE',
    MARCA: 'HP',
    'LINEA DE PRODUCTO': 'Servers',
    PRODUCTO: 'Prod',
    CLIENTE: 'Cli',
    MARGEN: 0.15,
    __RID: 'r' + i
  });
}

ctx.window.LOADED_FILES_BY_DIR = {
  'Grupo Novoa': execEntries.slice(0, 10).map(e => ({ name: e.archivo }))
};
vm.runInNewContext('ALL_DATA = ' + JSON.stringify(fakeRows), ctx);

const t0 = Date.now();
vm.runInNewContext('renderEjecutivo()', ctx, { timeout: 2000 });
const elapsedMs = Date.now() - t0;

const gridHtml = getElement('persona-grid').innerHTML;
const contentHtml = getElement('ejecutivo-content').innerHTML;

assert.ok(elapsedMs < 500, `renderEjecutivo() con 15,000 filas debe tomar < 500ms (tomo ${elapsedMs}ms)`);
assert.equal((gridHtml.match(/persona-card/g) || []).length, execEntries.length, 'Debe renderizar todos los ejecutivos');
assert.ok(contentHtml.includes('Detalle de Negocios'), 'Debe renderizar el detalle del ejecutivo seleccionado');

// Validar equivalencia exacta de emails indexados vs todos los aliases configurados
for (const [email, data] of Object.entries(ctx.window.ESTRUCTURA_COMERCIAL_2026.ejecutivos)) {
  assert.equal(ctx.window.FORECAST_STRUCTURE.getExecutiveEmailByName(data.nombre), email);
  for (const alias of (data.aliases || [])) {
    assert.equal(ctx.window.FORECAST_STRUCTURE.getExecutiveEmailByName(alias), email);
  }
}

console.log(`Ejecutivo Performance: 15,000 filas y ${execEntries.length} ejecutivos renderizados en ${elapsedMs}ms.`);
