import test from 'node:test';
import assert from 'node:assert/strict';
import {
  mergeData, mergeSettings, reconcileReimport, makeDataFile, readDataFile, redundantApps, visibleTransactions, exportPlan,
} from '../sync.js';

const xlsxA = new Uint8Array([1, 2, 3]).buffer;
const xlsxB = new Uint8Array([4, 5, 6]).buffer;
const imp = (date, concept, amountEur) => ({ date, concept, amountEur, amountInput: amountEur, currency: 'EUR', category: 'supermercado', origin: 'import', exported: true });
const app = (uid, concept, extra = {}) => ({
  uid, date: '2026-12-10', concept, amountEur: 10, amountInput: 10, currency: 'EUR', category: 'supermercado',
  origin: 'app', exported: false, createdAt: 100, updatedAt: 100, ...extra,
});
const base = [imp('2026-12-01', 'Netto', 5), imp('2026-12-02', 'Fakta', 7)];
const device = (apps, extra = {}) => ({ txs: [...base, ...apps], xlsx: xlsxA, info: { at: 1000 }, settings: {}, deleted: {}, ...extra });
const appsOf = (result) => result.txs.filter((tx) => tx.origin === 'app');

test('junta lo añadido en dos dispositivos', () => {
  const a = device([app('a1', 'Uno', { id: 5 })]);
  const b = device([app('b1', 'Dos')]);
  const merged = mergeData(a, b, 5000);
  assert.deepEqual(appsOf(merged).map((tx) => tx.uid).sort(), ['a1', 'b1']);
  assert.equal(merged.txs.filter((tx) => tx.origin === 'import').length, 2);
  assert.equal(appsOf(merged).some((tx) => 'id' in tx), false);
  assert.equal(merged.report.added, 1);
  assert.equal(merged.report.remoteBehind, true);
  assert.equal(merged.xlsx, xlsxA);
});

test('sincronizar dos veces lo mismo no cambia nada', () => {
  const a = device([app('a1', 'Uno')]);
  const merged = mergeData(a, structuredClone(a), 5000);
  assert.deepEqual(merged.report, { added: 0, updated: 0, removed: 0, baseFromRemote: false, remoteBehind: false });
  assert.equal(merged.txs.length, 3);
});

test('gana la edición más reciente y se juntan las marcas de exportado', () => {
  const a = device([app('x', 'Viejo', { updatedAt: 100 }), app('y', 'Igual', { exported: true, exportedAt: 150 })]);
  const b = device([app('x', 'Nuevo', { updatedAt: 200 }), app('y', 'Igual')]);
  const merged = mergeData(a, b, 5000);
  const byUid = Object.fromEntries(appsOf(merged).map((tx) => [tx.uid, tx]));
  assert.equal(byUid.x.concept, 'Nuevo');
  assert.equal(byUid.y.exported, true);
  assert.equal(byUid.y.exportedAt, 150);
  assert.equal(merged.report.updated, 1);
});

test('los borrados se propagan, y deshacer gana al borrado', () => {
  const a = device([], { deleted: { x: 300 } });
  const b = device([app('x', 'Borrado en A', { updatedAt: 200 }), app('z', 'Recuperado', { updatedAt: 400 })], { deleted: {} });
  const merged = mergeData(a, { ...b, deleted: { z: 350 } }, 5000);
  assert.deepEqual(appsOf(merged).map((tx) => tx.uid), ['z']);
  assert.deepEqual(merged.deleted, { x: 300, z: 350 });
  assert.equal(merged.report.remoteBehind, true);
});

test('usa el Excel importado más recientemente y quita lo que ya está en él', () => {
  const inExcel = app('e', 'Fakta', { date: '2026-12-02', amountEur: 7, exported: true, exportedAt: 900 });
  const exportedLater = app('l', 'Fakta', { date: '2026-12-02', amountEur: 7, exported: true, exportedAt: 1500 });
  const pending = app('p', 'Netto', { date: '2026-12-01', amountEur: 5 });
  const a = device([inExcel, exportedLater, pending]);
  const b = { ...device([]), xlsx: xlsxB, info: { at: 2000 } };
  const merged = mergeData(a, b, 5000);
  assert.equal(merged.xlsx, xlsxB);
  assert.equal(merged.report.baseFromRemote, true);
  // En el Excel hay un solo «Fakta» de 7 €: sobra una entrada, la otra se queda.
  assert.deepEqual(appsOf(merged).map((tx) => tx.uid).sort(), ['l', 'p']);
  assert.equal(merged.deleted.e, 5000);
  assert.equal(merged.deleted.l, undefined);
});

test('una entrada exportada después de importar el Excel no se toma por repetida', () => {
  const later = app('l', 'Fakta', { date: '2026-12-02', amountEur: 7, exported: true, exportedAt: 1500 });
  assert.equal(redundantApps([later], base, { exportedBefore: 1000 }).size, 0);
  assert.equal(redundantApps([later], base).size, 1);
});

test('un dispositivo nuevo empieza desde el archivo', () => {
  const empty = { txs: [], xlsx: null, info: null, settings: { lastBackupAt: 9 }, deleted: {} };
  const remote = device([app('a1', 'Uno')], { settings: { budgets: { luz: 50 }, updatedAt: 10 } });
  const merged = mergeData(empty, remote, 5000);
  assert.equal(merged.xlsx, xlsxA);
  assert.equal(merged.txs.length, 3);
  assert.deepEqual(merged.settings, { budgets: { luz: 50 }, updatedAt: 10, lastBackupAt: 9 });
  assert.equal(merged.report.remoteBehind, false);
});

test('volver a importar conserva lo que no está en el Excel', () => {
  const list = [
    ...base,
    app('p', 'Pendiente', { id: 1 }),
    app('e', 'Fakta', { id: 2, date: '2026-12-02', amountEur: 7, exported: true }),
    app('o', 'Exportada a otro archivo', { id: 3, exported: true }),
  ];
  const { keep, deleted } = reconcileReimport(list, base, 777);
  assert.deepEqual(keep.map((tx) => tx.uid), ['p', 'o']);
  assert.equal('id' in keep[0], false);
  assert.deepEqual(deleted, { e: 777 });
});

test('ajustes: gana el más reciente, sin pisar los datos propios del dispositivo', () => {
  const local = { budgets: { luz: 10 }, updatedAt: 5, lastBackupAt: 1, syncedAt: 2, recurringDone: { a: '2026-11', b: '2026-12' } };
  const remote = { budgets: { luz: 99 }, updatedAt: 8, recurringDone: { a: '2026-12' } };
  const { settings, fromRemote } = mergeSettings(local, remote);
  assert.equal(fromRemote, true);
  assert.deepEqual(settings, { budgets: { luz: 99 }, updatedAt: 8, lastBackupAt: 1, syncedAt: 2, recurringDone: { a: '2026-12', b: '2026-12' } });
});

test('archivo de datos: ida y vuelta', () => {
  const xlsx = new Uint8Array([80, 75, 3, 4, 0, 255]);
  const text = makeDataFile({
    txs: [{ ...app('a1', 'Netto'), id: 7 }],
    xlsx,
    info: { name: 'a.xlsx', at: 3 },
    settings: { budgets: { luz: 50 }, lastBackupAt: 4, syncedAt: 5 },
    deleted: { z: 9 },
  }, new Date('2026-12-16T10:00:00Z'));
  const back = readDataFile(text);
  assert.deepEqual(new Uint8Array(back.xlsx), xlsx);
  assert.equal(back.txs[0].uid, 'a1');
  assert.equal('id' in back.txs[0], false);
  assert.deepEqual(back.settings, { budgets: { luz: 50 } });
  assert.deepEqual(back.deleted, { z: 9 });
  assert.equal(back.createdAt, '2026-12-16T10:00:00.000Z');

  const old = JSON.parse(text);
  old.version = 1;
  delete old.deleted;
  delete old.txs[0].uid;
  const upgraded = readDataFile(JSON.stringify(old));
  assert.ok(upgraded.txs[0].uid);
  assert.deepEqual(upgraded.deleted, {});

  assert.throws(() => readDataFile('{}'), /no es un archivo de datos/);
  assert.throws(() => readDataFile('nope'), /no es un archivo de datos/);
  assert.throws(() => readDataFile(JSON.stringify({ app: 'control-gastos', version: 9, xlsx: 'AA==', txs: [] })), /más nueva/);
  assert.throws(() => readDataFile(JSON.stringify({ app: 'control-gastos', version: 2, xlsx: 'AA==', txs: [{ date: 'x' }] })), /dañados/);
});

test('correcciones y borrados de filas del Excel', () => {
  const rows = [{ ...imp('2026-12-01', 'Netto', 5), excelRow: 2 }, { ...imp('2026-12-02', 'Fakta', 7), excelRow: 3 }];
  const fix = app('f', 'Netto Aarhus', { date: '2026-12-01', amountEur: 6, replaces: { row: 2, baseAt: 1000 } });
  const gone = app('g', 'Fakta', { date: '2026-12-02', amountEur: 7, replaces: { row: 3, baseAt: 1000 }, voided: true });
  const all = [...rows, fix, gone];
  assert.deepEqual(visibleTransactions(all, { at: 1000 }).map((tx) => tx.concept), ['Netto Aarhus']);
  assert.deepEqual(exportPlan(all, { at: 1000 }), { entries: [fix], clearRows: [2, 3] });
  // Con otro Excel base, la corrección queda como entrada normal y el borrado deja de aplicarse.
  assert.deepEqual(visibleTransactions(all, { at: 2000 }).map((tx) => tx.concept), ['Netto', 'Fakta', 'Netto Aarhus']);
  assert.deepEqual(exportPlan(all, { at: 2000 }).clearRows, []);
  // Un borrado exportado no cuenta como movimiento repetido.
  assert.equal(redundantApps([{ ...gone, exported: true }], rows).size, 0);
  // Al volver a importar, los borrados de filas se descartan.
  const { keep, deleted } = reconcileReimport(all, rows, 5);
  assert.deepEqual(keep.map((tx) => tx.uid), ['f']);
  assert.deepEqual(deleted, { g: 5 });
});

test('sincronizar: los borrados de filas de un Excel antiguo se descartan', () => {
  const gone = app('g', 'Fakta', { replaces: { row: 3, baseAt: 1000 }, voided: true });
  const a = device([gone]);
  const b = { ...device([]), xlsx: xlsxB, info: { at: 2000 } };
  const merged = mergeData(a, b, 5000);
  assert.deepEqual(appsOf(merged), []);
  assert.equal(merged.deleted.g, 5000);
  const same = mergeData(a, device([]), 5000);
  assert.deepEqual(appsOf(same).map((tx) => tx.uid), ['g']);
});
