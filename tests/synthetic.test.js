import test from 'node:test';
import assert from 'node:assert/strict';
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
