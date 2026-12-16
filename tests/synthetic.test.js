import test from 'node:test';
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { mkdtempSync, readFileSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { exportWorkbook, parseWorkbook, unzipXlsx } from '../excel.js';
import { strFromU8 } from '../vendor/fflate.js';
import { makeWorkbook, LAST_ROW } from './fixtures/workbook.js';

test('libro sintético: importa fechas, importes y categorías', () => {
  const { transactions, stats } = parseWorkbook(makeWorkbook());
  assert.equal(stats.count, 5);
  assert.equal(stats.multiFlag, 0);
  assert.deepEqual(transactions.map((tx) => tx.category), ['supermercado', 'alquiler', 'salary', 'amazon', 'supermercado']);
  assert.deepEqual(transactions.map((tx) => tx.currency), ['DKK', 'DKK', 'EUR', 'EUR', 'DKK']);
  assert.equal(transactions[0].amountEur, 10);
  assert.equal(transactions[1].amountEur, 1000);
  assert.equal(transactions[2].amountEur, 3000);
  assert.equal(transactions[4].amountInput, 148.66);
  assert.ok(transactions.every((tx) => tx.origin === 'import' && tx.exported));
});

test('libro sintético: exportar y volver a importar conserva las entradas', () => {
  const entries = [
    { date: '2025-03-05', concept: 'Netto', amountInput: 743.3, currency: 'DKK', category: 'supermercado', createdAt: 1 },
    { date: '2025-03-06', concept: 'Netto', amountInput: 20, currency: 'EUR', category: 'amazon', createdAt: 2 },
    { date: '2025-03-07', concept: 'Cine', amountInput: 12.5, currency: 'EUR', category: 'puntuales', createdAt: 3 },
    { date: '2025-03-08', concept: 'Payslip', amountInput: 3100, currency: 'EUR', category: 'salary', createdAt: 4 },
  ];
  const exported = exportWorkbook(makeWorkbook(), entries);
  const files = unzipXlsx(exported);
  assert.ok(strFromU8(files['xl/workbook.xml']).includes('fullCalcOnLoad="1"'));
  const monthly = strFromU8(files['xl/worksheets/sheet3.xml']);
  assert.match(monthly, new RegExp(`<c r="Y72"><v>${LAST_ROW + 1}</v></c>`), 'la fila clonada amplía el rango del resumen');

  const { transactions } = parseWorkbook(exported);
  const added = transactions.slice(5);
  assert.equal(added.length, 4);
  assert.deepEqual(added.map((tx) => tx.concept), ['Netto', 'Netto', 'Cine', 'Payslip']);
  assert.deepEqual(added.map((tx) => tx.category), ['supermercado', 'amazon', 'puntuales', 'salary']);
  assert.equal(added[0].amountEur, 100);
  assert.equal(added[0].currency, 'DKK');
  assert.equal(added[1].amountEur, 20);
  assert.equal(added[3].amountEur, 3100);
  assert.deepEqual(transactions.slice(0, 5).map((tx) => tx.amountEur), parseWorkbook(makeWorkbook()).transactions.map((tx) => tx.amountEur));
});

test('libro sintético: exportar sin entradas deja la hoja igual', () => {
  const original = makeWorkbook();
  const sheet = strFromU8(unzipXlsx(original)['xl/worksheets/sheet1.xml']);
  assert.equal(strFromU8(unzipXlsx(exportWorkbook(original, []))['xl/worksheets/sheet1.xml']), sheet);
});

test('libro sintético: corregir y borrar filas del Excel', () => {
  // Fila 3: Alquiler (DKK, miembro de fórmula compartida) se corrige; fila 5: Amazon (EUR) se borra.
  const fixed = { date: '2025-01-11', concept: 'Alquiler enero', amountInput: 7000, currency: 'DKK', category: 'alquiler', createdAt: 1 };
  const exported = exportWorkbook(makeWorkbook(), [fixed], [3, 5]);
  const { transactions } = parseWorkbook(exported);
  const concepts = transactions.map((tx) => tx.concept);
  assert.deepEqual(concepts, ['Netto', 'Alquiler enero', 'Payslip', 'Fakta']);
  const netto = transactions[0];
  assert.equal(netto.amountEur, 10, 'la fila 2 conserva su fórmula G2/7.433');
  const rent = transactions[1];
  assert.equal(rent.excelRow, 3, 'la fila vaciada se reutiliza');
  assert.equal(rent.category, 'alquiler');
  assert.equal(rent.currency, 'DKK');
  assert.equal(rent.amountEur, round2(7000 / 7.433));
  const sheet = strFromU8(unzipXlsx(exported)['xl/worksheets/sheet1.xml']);
  assert.match(sheet, /<row r="5">(?:(?!<\/row>)[\s\S])*<\/row>/);
  assert.doesNotMatch(sheet.match(/<row r="5">[\s\S]*?<\/row>/)[0], /<c r="E5"|<c r="O5"[^>]*><v>1</);
});

function round2(n) {
  return Math.round(n * 10000) / 10000;
}

const dkk = (date, concept, amountInput, category, createdAt) => ({ date, concept, amountInput, currency: 'DKK', category, createdAt });
const eur = (date, concept, amountInput, category, createdAt) => ({ date, concept, amountInput, currency: 'EUR', category, createdAt });

test('libro sintético: las entradas se colocan por fecha', () => {
  const entries = [
    eur('2025-03-20', 'Cine', 12, 'puntuales', 1),
    dkk('2025-01-08', 'Netto', 148.66, 'supermercado', 2),
    eur('2025-02-20', 'Pedido Amazon 2', 30, 'amazon', 3),
    eur('2025-02-20', 'Cena', 25, 'puntuales', 4),
    eur('2024-12-30', 'Fin de año', 50, 'puntuales', 5),
  ];
  const exported = exportWorkbook(makeWorkbook(), entries);
  const { transactions } = parseWorkbook(exported);
  assert.deepEqual(transactions.map((tx) => `${tx.date} ${tx.concept}`), [
    '2024-12-30 Fin de año',
    '2025-01-06 Netto',
    '2025-01-08 Netto',
    '2025-01-10 Alquiler',
    '2025-02-03 Payslip',
    '2025-02-14 Amazon pedido',
    '2025-02-20 Pedido Amazon 2',
    '2025-02-20 Cena',
    '2025-03-01 Fakta',
    '2025-03-20 Cine',
  ]);
  const dates = transactions.map((tx) => tx.date);
  assert.deepEqual(dates, [...dates].sort());
  assert.deepEqual(transactions.map((tx) => tx.excelRow), [2, 3, 4, 5, 6, 7, 8, 9, 10, 11]);
  // Los movidos conservan importe, moneda y categoría.
  const byConcept = Object.fromEntries(transactions.map((tx) => [`${tx.date} ${tx.concept}`, tx]));
  assert.equal(byConcept['2025-01-10 Alquiler'].amountEur, 1000);
  assert.equal(byConcept['2025-01-10 Alquiler'].category, 'alquiler');
  assert.equal(byConcept['2025-02-03 Payslip'].category, 'salary');
  assert.equal(byConcept['2025-02-14 Amazon pedido'].category, 'amazon');
  assert.equal(byConcept['2025-03-01 Fakta'].amountEur, 20);
  assert.equal(byConcept['2025-01-08 Netto'].amountEur, 20);
  assert.equal(byConcept['2025-02-20 Pedido Amazon 2'].category, 'amazon');
  assert.equal(byConcept['2025-02-20 Cena'].category, 'puntuales');
  const sheet = strFromU8(unzipXlsx(exported)['xl/worksheets/sheet1.xml']);
  assertSharedFormulasConsistent(sheet);
  assert.match(strFromU8(unzipXlsx(exported)['xl/worksheets/sheet3.xml']), /<c r="Y72"><v>11<\/v><\/c>/);
});

test('libro sintético: lo añadido al final no mueve ninguna fila', () => {
  const original = makeWorkbook();
  const exported = exportWorkbook(original, [dkk('2025-04-01', 'Abril', 50, 'puntuales', 1)]);
  const before = strFromU8(unzipXlsx(original)['xl/worksheets/sheet1.xml']);
  const after = strFromU8(unzipXlsx(exported)['xl/worksheets/sheet1.xml']);
  for (const row of [1, 2, 3, 4, 5, 6, 8, 9]) {
    assert.equal(after.match(new RegExp(`<row r="${row}"[\\s\\S]*?</row>`))[0], before.match(new RegExp(`<row r="${row}"[\\s\\S]*?</row>`))[0], `fila ${row}`);
  }
});

test('libro sintético: una corrección cambia de sitio si cambia la fecha', () => {
  // El alquiler del 10 de enero (fila 3) pasa al 15 de febrero; el pedido de Amazon (fila 5) se borra.
  const exported = exportWorkbook(makeWorkbook(), [dkk('2025-02-15', 'Alquiler', 7433, 'alquiler', 1)], [3, 5]);
  const { transactions } = parseWorkbook(exported);
  assert.deepEqual(transactions.map((tx) => `${tx.excelRow} ${tx.date} ${tx.concept}`), [
    '2 2025-01-06 Netto',
    '4 2025-02-03 Payslip',
    '5 2025-02-15 Alquiler',
    '6 2025-03-01 Fakta',
  ]);
  assertSharedFormulasConsistent(strFromU8(unzipXlsx(exported)['xl/worksheets/sheet1.xml']));
});

/** Cada fórmula compartida usada tiene su fila principal, y las filas de su rango son las que la usan. */
function assertSharedFormulasConsistent(sheet) {
  const masters = new Map();
  for (const m of sheet.matchAll(/<c r="([A-Z]+)(\d+)"[^>]*><f t="shared" ref="([A-Z]+)(\d+):([A-Z]+)(\d+)" si="(\d+)">/g)) {
    assert.ok(!masters.has(m[7]), `si ${m[7]} repetido`);
    assert.equal(m[1], m[3]);
    assert.equal(m[2], m[4], `el principal de si ${m[7]} no está en la primera fila de su rango`);
    masters.set(m[7], { col: m[3], r1: Number(m[4]), r2: Number(m[6]) });
  }
  for (const m of sheet.matchAll(/<c r="([A-Z]+)(\d+)"[^>]*><f t="shared" si="(\d+)"\/>/g)) {
    const master = masters.get(m[3]);
    assert.ok(master, `falta el principal de si ${m[3]} (celda ${m[1]}${m[2]})`);
    assert.equal(m[1], master.col);
    assert.ok(Number(m[2]) > master.r1 && Number(m[2]) <= master.r2, `${m[1]}${m[2]} fuera del rango de si ${m[3]}`);
  }
}

test('libro sintético: LibreOffice recalcula el libro reordenado', { skip: !hasSoffice() && 'falta LibreOffice' }, () => {
  const entries = [dkk('2025-01-08', 'Netto', 148.66, 'supermercado', 1), eur('2025-02-20', 'Cena', 25, 'puntuales', 2)];
  const dir = mkdtempSync(join(tmpdir(), 'gastos-lo-'));
  const input = join(dir, 'export.xlsx');
  writeFileSync(input, exportWorkbook(makeWorkbook(), entries));
  const profile = mkdtempSync(join(tmpdir(), 'lo-profile-'));
  execFileSync('soffice', ['--headless', '--norestore', '--nolockcheck', `-env:UserInstallation=file://${profile}`, '--convert-to', 'csv', '--outdir', dir, input], {
    timeout: 180000, env: { ...process.env, HOME: tmpdir(), SAL_USE_VCLPLUGIN: 'svp' }, stdio: ['ignore', 'pipe', 'pipe'],
  });
  const lines = readFileSync(join(dir, 'export.csv'), 'utf8').trim().split('\n').slice(1).map((line) => line.split(','));
  // Columnas: A B(fecha) C D E(concepto) F G(DKK) H(EUR) ...
  const rows = lines.filter((cols) => cols[4]).map((cols) => [cols[4].replace(/"/g, ''), Math.round(Number(cols[7]) * 100) / 100]);
  assert.deepEqual(rows, [['Netto', 10], ['Netto', 20], ['Alquiler', 1000], ['Payslip', 3000], ['Amazon pedido', 40], ['Cena', 25], ['Fakta', 20]]);
});

function hasSoffice() {
  try {
    execFileSync('soffice', ['--version'], { stdio: 'ignore', timeout: 60000 });
    return true;
  } catch {
    return false;
  }
}
