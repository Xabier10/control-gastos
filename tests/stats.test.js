import test from 'node:test';
import assert from 'node:assert/strict';
import {
  parseAmount, totals, monthSpan, weekSpan, weeksOfYear, frequentConcepts, lastAmountFor, dueRecurring,
  recurringDate, monthSummary, yearToDate, filterTransactions, pendingInfo, lastDayOfMonth, yearRows,
} from '../stats.js';

const tx = (date, concept, amountEur, category, extra = {}) => ({ date, concept, amountEur, category, amountInput: amountEur, currency: 'EUR', origin: 'import', exported: true, ...extra });

test('parseAmount entiende coma, punto y miles', () => {
  assert.equal(parseAmount('74,33'), 74.33);
  assert.equal(parseAmount('1.234,5'), 1234.5);
  assert.equal(parseAmount('12.5'), 12.5);
  assert.ok(Number.isNaN(parseAmount('')));
});

test('totals separa gasto, ingresos y excluidos', () => {
  const sum = totals([tx('2026-01-01', 'a', 10, 'supermercado'), tx('2026-01-02', 'b', 100, 'salary'), tx('2026-01-03', 'c', 50, 'excluido')]);
  assert.equal(sum.spent, 10);
  assert.equal(sum.income, 100);
  assert.equal(sum.net, 90);
  assert.equal(sum.rate, 0.9);
});

test('la media mensual cuenta solo los meses transcurridos', () => {
  const list = [tx('2021-02-10', 'a', 1, 'supermercado'), tx('2026-03-10', 'b', 1, 'supermercado')];
  assert.deepEqual(monthSpan(list, 2021, '2026-12-16'), { start: 2, end: 12, count: 11 });
  assert.deepEqual(monthSpan(list, 2024, '2026-12-16'), { start: 1, end: 12, count: 12 });
  assert.deepEqual(monthSpan(list, 2026, '2026-05-02'), { start: 1, end: 5, count: 5 });
});

test('la media semanal incluye semanas sin movimientos', () => {
  const list = [tx('2026-01-05', 'a', 70, 'supermercado'), tx('2026-01-26', 'b', 30, 'supermercado')];
  const span = weekSpan(list, 2026, '2026-01-28');
  assert.deepEqual(span, { start: 2, end: 5, count: 4 });
  const { weeks } = weeksOfYear(list, 2026, '2026-01-28');
  assert.deepEqual(weeks.map((w) => w.week), [5, 4, 3, 2]);
  assert.equal(weeks[1].items.length, 0);
  assert.equal(weeks[1].monday, '2026-01-19');
  assert.equal(weeks[1].sunday, '2026-01-25');
});

test('conceptos frecuentes y último importe', () => {
  const list = [
    tx('2026-12-01', 'Netto', 10, 'supermercado', { amountInput: 74.33, currency: 'DKK' }),
    tx('2026-12-05', 'netto', 12, 'supermercado', { amountInput: 89.2, currency: 'DKK', createdAt: 5 }),
    tx('2026-12-02', 'Fakta', 5, 'supermercado'),
    tx('2026-12-03', 'Payslip', 3000, 'salary'),
  ];
  assert.deepEqual(frequentConcepts(list, { today: '2026-12-16' }), ['netto', 'Fakta']);
  assert.deepEqual(lastAmountFor(list, ' NETTO '), { amountInput: 89.2, currency: 'DKK' });
  assert.equal(lastAmountFor(list, 'Nuevo'), null);
});

test('gastos fijos: tocan desde su día y no se repiten en el mes', () => {
  const settings = { recurring: [{ id: 'a', concept: 'Alquiler', day: 1 }, { id: 'b', concept: 'Gimnasio', day: 31 }], recurringDone: {} };
  assert.deepEqual(dueRecurring(settings, '2026-12-16').map((t) => t.id), ['a']);
  assert.equal(dueRecurring(settings, '2026-12-16')[0].date, '2026-12-01');
  assert.equal(recurringDate({ day: 31 }, '2027-02'), '2027-02-28');
  assert.deepEqual(dueRecurring({ ...settings, recurringDone: { a: '2026-12' } }, '2026-12-16'), []);
  assert.deepEqual(dueRecurring({ ...settings, recurringDone: { a: '2026-11' } }, '2026-12-16').map((t) => t.id), ['a']);
});

test('resumen del mes con presupuesto y comparación', () => {
  const list = [
    tx('2026-11-10', 'a', 100, 'supermercado'),
    tx('2026-10-10', 'a', 300, 'supermercado'),
    tx('2026-12-10', 'a', 250, 'supermercado'),
  ];
  const sum = monthSummary(list, { budgets: { supermercado: 200 } }, '2026-12-16');
  assert.equal(sum.spent, 250);
  assert.equal(sum.avgMonths, 2);
  assert.equal(sum.avgSpent, 200);
  assert.equal(sum.change, 0.25);
  assert.equal(sum.budgets.length, 1);
  assert.equal(sum.budgets[0].ratio, 1.25);
});

test('gasto del año frente al mismo periodo anterior', () => {
  const list = [tx('2025-03-01', 'a', 100, 'supermercado'), tx('2025-12-01', 'b', 900, 'supermercado'), tx('2026-03-01', 'c', 150, 'supermercado')];
  const ytd = yearToDate(list, 2026, '2026-06-30');
  assert.equal(ytd.previousSpent, 100);
  assert.equal(ytd.change, 0.5);
  assert.equal(yearToDate(list, 2025, '2026-06-30').change, null);
});

test('filtrar movimientos', () => {
  const list = [tx('2026-12-01', 'Netto Aarhus', 10, 'supermercado'), tx('2026-11-01', 'Uber', 5, 'viajes')];
  assert.deepEqual(filterTransactions(list, { text: 'netto' }).map((t) => t.concept), ['Netto Aarhus']);
  assert.deepEqual(filterTransactions(list, { category: 'viajes' }).map((t) => t.concept), ['Uber']);
  assert.deepEqual(filterTransactions(list, { from: '2026-11-01', to: lastDayOfMonth('2026-11') }).map((t) => t.concept), ['Uber']);
  assert.equal(filterTransactions(list).length, 2);
});

test('entradas pendientes y antigüedad', () => {
  const list = [
    tx('2026-12-01', 'Excel', 1, 'supermercado', { id: 1 }),
    tx('2026-12-02', 'Exportada', 1, 'supermercado', { id: 2, origin: 'app', exported: true }),
    tx('2026-12-03', 'Pendiente', 1, 'supermercado', { id: 3, origin: 'app', exported: false, createdAt: 0 }),
  ];
  assert.deepEqual(pendingInfo(list, 3 * 86400000), { count: 1, oldestDays: 3 });
});

test('yearRows compara años por gasto medio mensual y el año en curso por periodo', () => {
  const list = [
    tx('2024-07-10', 'a', 600, 'supermercado'), tx('2024-08-10', 's', 1000, 'salary'),
    tx('2025-03-10', 'b', 1200, 'supermercado'),
    tx('2026-02-10', 'c', 300, 'supermercado'), tx('2025-01-20', 'd', 100, 'supermercado'),
  ];
  const rows = yearRows(list, '2026-02-15');
  assert.deepEqual(rows.map((r) => [r.year, r.months, r.items]), [[2024, 6, 2], [2025, 12, 2], [2026, 2, 1]]);
  assert.equal(rows[0].change, null);
  assert.equal(rows[0].rate, 0.4);
  // 2025: 1300/12 frente a 600/6 al mes.
  assert.ok(Math.abs(rows[1].change - (1300 / 12 / 100 - 1)) < 1e-9);
  assert.equal(rows[1].partial, false);
  // 2026 hasta el 15 de febrero frente al mismo periodo de 2025 (100).
  assert.equal(rows[2].partial, true);
  assert.equal(rows[2].change, 2);
});
