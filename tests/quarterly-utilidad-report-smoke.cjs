const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

function createMockExcelJS() {
  class MockCell {
    constructor(val = '') {
      this.value = val;
      this.font = {};
      this.fill = {};
      this.alignment = {};
      this.border = {};
      this.numberFormat = '';
    }
  }
  class MockRow {
    constructor(values = []) {
      this._cells = values.map(v => new MockCell(v));
      this.height = 20;
    }
    getCell(idx) {
      while (this._cells.length < idx) this._cells.push(new MockCell(''));
      return this._cells[idx - 1];
    }
    eachCell(fn) {
      this._cells.forEach((c, idx) => fn(c, idx + 1));
    }
  }
  class MockWorksheet {
    constructor(name) {
      this.name = name;
      this.rows = [];
      this.merged = [];
      this.cells = new Map();
      this.columns = [];
      this.views = [];
    }
    mergeCells(range) { this.merged.push(range); }
    getCell(ref) {
      if (!this.cells.has(ref)) this.cells.set(ref, new MockCell(''));
      return this.cells.get(ref);
    }
    getRow(num) {
      while (this.rows.length < num) this.rows.push(new MockRow([]));
      return this.rows[num - 1];
    }
    addRow(values = []) {
      const row = new MockRow(values);
      this.rows.push(row);
      return row;
    }
  }
  class MockWorkbook {
    constructor() {
      this.worksheets = [];
      this.xlsx = {
        writeBuffer: async () => Buffer.from(JSON.stringify(this.worksheets.map(ws => ({
          name: ws.name,
          rowCount: ws.rows.length,
          title: ws.getCell('A1').value
        }))))
      };
    }
    addWorksheet(name) {
      const ws = new MockWorksheet(name);
      this.worksheets.push(ws);
      return ws;
    }
  }
  return { Workbook: MockWorkbook };
}

const elements = new Map();
const makeEl = (id = '') => ({
  id,
  value: '',
  innerHTML: '',
  textContent: '',
  style: {},
  dataset: {},
  disabled: false,
  options: [],
  selectedIndex: 0,
  classList: { add() {}, remove() {}, contains() { return false; } },
  setAttribute() {},
  removeAttribute() {},
  addEventListener() {},
  removeEventListener() {},
  querySelectorAll() { return []; },
  querySelector() { return null; },
  appendChild(child) {
    if (child && child.id) elements.set(child.id, child);
    return child;
  },
  remove() {}
});
const getElement = id => {
  if (!elements.has(id)) elements.set(id, makeEl(id));
  return elements.get(id);
};

[
  'trm-input',
  'sel-gerencia-mes',
  'gerencia-cumplimiento-section',
  'sel-director',
  'sel-dir-mes',
  'sel-dir-estado',
  'director-content',
  'donut-dir-est',
  'leg-dir-est'
].forEach(getElement);

const doc = {
  body: makeEl('body'),
  head: makeEl('head'),
  documentElement: makeEl('html'),
  getElementById: getElement,
  querySelectorAll() { return []; },
  querySelector() { return null; },
  createElement: tag => makeEl(tag),
  addEventListener() {},
  removeEventListener() {}
};

const repoRoot = path.resolve(__dirname, '..');
const apiCache = JSON.parse(fs.readFileSync(path.join(repoRoot, 'src/data/api-utilidad-cache.json'), 'utf8'));

let ExcelJSImpl = createMockExcelJS();
const localExcelJs = 'C:/Proyectos/m365-report-mailer/node_modules/exceljs';
if (fs.existsSync(localExcelJs)) {
  ExcelJSImpl = require(localExcelJs);
}

const ctx = {
  window: {
    addEventListener() {},
    removeEventListener() {},
    location: { origin: 'https://provexpress.github.io', pathname: '/ForeCast/', search: '', href: '' },
    URL: { createObjectURL: () => 'blob:test', revokeObjectURL() {} }
  },
  document: doc,
  localStorage: { getItem() { return null; }, setItem() {}, removeItem() {} },
  sessionStorage: { getItem() { return null; }, setItem() {}, removeItem() {} },
  navigator: {},
  fetch: async () => ({ ok: false, json: async () => ({}) }),
  alert() {},
  confirm() { return true; },
  ExcelJS: ExcelJSImpl,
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
ctx.window.ExcelJS = ExcelJSImpl;

vm.runInNewContext(fs.readFileSync(path.join(repoRoot, 'src/config/estructura-comercial-2026.js'), 'utf8'), ctx);
vm.runInNewContext(fs.readFileSync(path.join(repoRoot, 'src/scripts/main.js'), 'utf8'), ctx);
vm.runInNewContext(fs.readFileSync(path.join(repoRoot, 'src/scripts/avance-diario.js'), 'utf8'), ctx);

ctx.window.API_UTILIDAD_MESES = apiCache.meses;
ctx.window.API_UTILIDAD_DATA = apiCache.vendedores || [];

async function run() {
  // 1. Verificar tabla exacta de metas por Q (incluyendo Q4 vigente 53M / 30M / 20M)
  const expectedQuotas = {
    Q1: { Enterprise: 42000000, Master: 28000000, Junior: 18000000 },
    Q2: { Enterprise: 48000000, Master: 28000000, Junior: 18000000 },
    Q3: { Enterprise: 48000000, Master: 28000000, Junior: 18000000 },
    Q4: { Enterprise: 53000000, Master: 30000000, Junior: 20000000 }
  };

  for (const [qId, qExpect] of Object.entries(expectedQuotas)) {
    const ent = ctx.window.getQuarterlyExecutiveQuota('Yeison Alonso Urrego Cortes', qId);
    const mas = ctx.window.getQuarterlyExecutiveQuota('Claudia Patricia Triana Olaya', qId);
    const jun = ctx.window.getQuarterlyExecutiveQuota('Dayana Marcela Chala Rodríguez', qId);

    assert.equal(ent.monthlyQuota, qExpect.Enterprise, `${qId} Enterprise mensual`);
    assert.equal(ent.quarterlyQuota, qExpect.Enterprise * 3, `${qId} Enterprise trimestral`);
    assert.equal(mas.monthlyQuota, qExpect.Master, `${qId} Master mensual`);
    assert.equal(mas.quarterlyQuota, qExpect.Master * 3, `${qId} Master trimestral`);
    assert.equal(jun.monthlyQuota, qExpect.Junior, `${qId} Junior mensual`);
    assert.equal(jun.quarterlyQuota, qExpect.Junior * 3, `${qId} Junior trimestral`);
  }

  // 2. Verificar dataset de Gerencia (todos los 4 grupos, 40 comerciales)
  const gerenciaQ1 = ctx.window.buildQuarterlyReportDataset('Q1', 'gerencia');
  assert.equal(gerenciaQ1.scope, 'gerencia');
  assert.equal(gerenciaQ1.directores.length, 4);
  assert.equal(gerenciaQ1.quarters.Q1.totals.execCount, 40);
  assert.ok(gerenciaQ1.quarters.Q1.totals.utilidadQ > 0, 'Q1 debe tener utilidad real de API');

  const gerenciaAll = ctx.window.buildQuarterlyReportDataset('ALL', 'gerencia');
  assert.equal(gerenciaAll.isAll, true);
  assert.equal(gerenciaAll.selectedQuarters.length, 4);
  assert.equal(gerenciaAll.consolidated.totals.execCount, 40);
  const sumMetaAll =
    gerenciaAll.quarters.Q1.totals.metaQ +
    gerenciaAll.quarters.Q2.totals.metaQ +
    gerenciaAll.quarters.Q3.totals.metaQ +
    gerenciaAll.quarters.Q4.totals.metaQ;
  assert.equal(gerenciaAll.consolidated.totals.metaAnual, sumMetaAll, 'Meta anual debe igualar suma Q1..Q4');

  // 3. Perfil gerencial incluso desde pestaña Por Director debe descargar TODOS los directores
  getElement('sel-director').value = 'Angélica Caballero';
  const dirFromGerencia = ctx.window.buildQuarterlyReportDataset('Q4', 'director');
  assert.equal(dirFromGerencia.scope, 'gerencia', 'Perfil gerencia debe consolidar todos los directores');
  assert.equal(dirFromGerencia.directores.length, 4);
  assert.equal(dirFromGerencia.quarters.Q4.totals.execCount, 40);

  // Perfil gerencia_director (ej. Rafael Novoa / Óscar Beltrán) tambien consolida todos los directores
  ctx.CURRENT_USER = { role: 'gerencia_director', email: 'rafael.novoa@provexpress.com.co', directorGroup: 'Rafael Novoa', group: 1 };
  ctx.window.CURRENT_USER = ctx.CURRENT_USER;
  const dirFromGerenciaDir = ctx.window.buildQuarterlyReportDataset('Q4', 'director');
  assert.equal(dirFromGerenciaDir.scope, 'gerencia');
  assert.equal(dirFromGerenciaDir.quarters.Q4.totals.execCount, 40);

  // Rol director: solo su area / sus comerciales (incluso si se solicita scope 'gerencia')
  ctx.CURRENT_USER = { role: 'director', email: 'oscar.beltran@provexpress.com.co', directorGroup: 'Óscar Beltrán', group: 3 };
  ctx.window.CURRENT_USER = ctx.CURRENT_USER;
  const dirLocked = ctx.window.buildQuarterlyReportDataset('ALL', 'gerencia');
  assert.equal(dirLocked.scope, 'director');
  assert.equal(dirLocked.directorName, 'Óscar Beltrán');
  assert.equal(dirLocked.consolidated.totals.execCount, 8, 'Director Óscar Beltrán solo debe ver sus 8 comerciales');

  // Restaurar rol gerencia para probar exportaciones y UI
  ctx.CURRENT_USER = { role: 'gerencia', email: 'especialista.preventa@provexpress.com.co' };
  ctx.window.CURRENT_USER = ctx.CURRENT_USER;

  // 4. Exportar Excel Q4 (1 hoja) y Todos los Q (5 hojas)
  const expQ4 = await ctx.window.exportQuarterlyUtilidadReportToExcel({
    quarter: 'Q4',
    scope: 'gerencia',
    returnBufferOnly: true
  });
  assert.equal(expQ4.filename, 'Reporte_Meta_Utilidad_Gerencia_Q4_2026.xlsx');
  assert.deepEqual(expQ4.sheetNames, ['Meta Utilidad Q4']);
  assert.ok(expQ4.buffer && expQ4.buffer.byteLength > 100, 'Buffer XLSX Q4 debe generarse');

  const expAllGer = await ctx.window.exportQuarterlyUtilidadReportToExcel({
    quarter: 'ALL',
    scope: 'gerencia',
    returnBufferOnly: true
  });
  assert.equal(expAllGer.filename, 'Reporte_Meta_Utilidad_Gerencia_Todos_Los_Q_2026.xlsx');
  assert.deepEqual(expAllGer.sheetNames, ['Consolidado Q1-Q4', 'Q1 (Ene-Mar)', 'Q2 (Abr-Jun)', 'Q3 (Jul-Sep)', 'Q4 (Oct-Dic)']);
  assert.ok(expAllGer.buffer && expAllGer.buffer.byteLength > 100, 'Buffer XLSX Todos los Q debe generarse');

  ctx.CURRENT_USER = { role: 'director', email: 'angelica.caballero@provexpress.com.co', directorGroup: 'Angélica Caballero', group: 2 };
  ctx.window.CURRENT_USER = ctx.CURRENT_USER;
  const expDirAll = await ctx.window.exportQuarterlyUtilidadReportToExcel({
    quarter: 'ALL',
    scope: 'director',
    directorName: 'Angélica Caballero',
    returnBufferOnly: true
  });
  assert.equal(expDirAll.filename, 'Reporte_Meta_Utilidad_Director_Angelica_Caballero_Todos_Los_Q_2026.xlsx');
  assert.equal(expDirAll.dataset.consolidated.totals.execCount, 11);

  ctx.CURRENT_USER = { role: 'gerencia', email: 'especialista.preventa@provexpress.com.co' };
  ctx.window.CURRENT_USER = ctx.CURRENT_USER;

  // 5. Verificar botones en Gerencia y Director + apertura/interaccion del modal
  ctx.renderGerenciaCumplimientoTable();
  assert.match(getElement('gerencia-cumplimiento-section').innerHTML, /openQuarterUtilidadModal\('gerencia'\)/);

  vm.runInNewContext(`
    ALL_DATA = [{
      COMERCIAL: 'Dayana Chala',
      DIRECTOR: 'Angélica Caballero',
      CLIENTE: 'Cliente Prueba',
      ESTADO: 'GANADA',
      UTILIDAD: 5000000,
      'MONEDA 2': 'COP',
      'MONTO VENTA CLIENTE': 30000000,
      'FECHA DIA/MES/AÑO': '2026-12-10'
    }];
    LOADED_FILES_BY_DIR = { 'Angélica Caballero': [{ name: 'Dayana Chala.xlsx' }] };
  `, ctx);
  getElement('sel-director').value = 'Angélica Caballero';
  ctx.renderDirector();
  assert.match(getElement('director-content').innerHTML, /openQuarterUtilidadModal\('director'\)/);

  ctx.window.openQuarterUtilidadModal('gerencia');
  const modal = getElement('quarter-utilidad-modal');
  assert.equal(modal.style.display, 'flex');
  assert.match(modal.innerHTML, /Todos los Q/);
  assert.match(modal.innerHTML, /53M/);
  ctx.window.selectQuarterUtilidadOption('ALL');
  assert.match(modal.innerHTML, /Descargar Excel \(Todos los Q\)/);
  ctx.window.closeQuarterUtilidadModal();
  assert.equal(modal.style.display, 'none');

  console.log('Meta Utilidad por Q: cuotas Q1-Q4 (Q4 53M/30M/20M), permisos Gerencia/Director, modal y Excel (1 y 5 hojas) validados correctamente.');
}

run().catch(err => {
  console.error(err);
  process.exit(1);
});
