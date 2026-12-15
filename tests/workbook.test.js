import test from 'node:test';
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { existsSync, mkdtempSync, readFileSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { buildIndex, keywordCategory, observeTransaction, suggestCategory } from '../categories.js';
import { dateToSerial, exportWorkbook, isoWeek, parseWorkbook, serialToDate, unzipXlsx } from '../excel.js';
import { strFromU8 } from '../vendor/fflate.js';

const SAMPLE = [
  process.env.SAMPLE_XLSX,
  '/home/ubuntu/.cursor/projects/workspace/uploads/muestra_6c10.xlsx',
].find((path) => path && existsSync(path));

function bytesEqual(a, b) {
  return Buffer.from(a).equals(Buffer.from(b));
}

function rowXml(xml, row) {
  const match = xml.match(new RegExp(`<row r="${row}"[\\s\\S]*?</row>`));
  assert.ok(match, `falta la fila ${row}`);
  return match[0];
}

function cellXml(row, col, r) {
  const match = row.match(new RegExp(`<c r="${col}${r}"[^>]*(?:/>|>[\\s\\S]*?</c>)`));
  return match ? match[0] : null;
}

function sheetOf(buffer) {
  return strFromU8(unzipXlsx(buffer)['xl/worksheets/sheet1.xml']);
}

function assertWellFormed(xml) {
  execFileSync('python3', ['-c', 'import sys\nfrom xml.etree import ElementTree as ET\nET.fromstring(sys.stdin.buffer.read())\n'], {
    input: xml,
  });
}

function columnOrder(row) {
  const cols = [...row.matchAll(/<c r="([A-Z]+)\d+"/g)].map((match) => match[1]);
  const index = (col) => [...col].reduce((n, ch) => n * 26 + (ch.charCodeAt(0) - 64), 0);
  for (let i = 1; i < cols.length; i++) assert.ok(index(cols[i]) > index(cols[i - 1]), `columnas desordenadas ${cols.join(',')}`);
}

test('fechas ISO y reglas de palabras', () => {
  assert.equal(dateToSerial('2021-02-01'), 44228);
  assert.equal(dateToSerial('2026-12-14'), 46370);
  assert.equal(dateToSerial('2026-12-15'), 46371);
  assert.equal(serialToDate(44228), '2021-02-01');
  assert.equal(serialToDate(46370), '2026-12-14');
  assert.deepEqual(isoWeek('2026-12-14'), { year: 2026, week: 51, monday: '2026-12-14', sunday: '2026-12-20' });
  assert.deepEqual(isoWeek('2021-01-01'), { year: 2020, week: 53, monday: '2020-12-28', sunday: '2021-01-03' });
  assert.equal(keywordCategory('Fakta'), 'supermercado');
  assert.equal(keywordCategory('fakta'), 'supermercado');
  assert.equal(keywordCategory('Al Hadi'), 'supermercado');
  assert.equal(keywordCategory('Brød de mañana'), 'supermercado');
  assert.equal(keywordCategory('Too Good To Go'), 'tgtg');
  assert.equal(keywordCategory('Pedido Amazon'), 'amazon');
  assert.equal(keywordCategory('Gasolina 95'), 'gasolina');
  assert.equal(keywordCategory('Norlys'), 'luz');
  assert.equal(keywordCategory('Agua'), 'agua');
  assert.equal(keywordCategory('Coche taller'), 'coche');
  assert.equal(keywordCategory('Alquiler marzo'), 'alquiler');
  assert.equal(keywordCategory('Hotel centro'), 'viajes');
  assert.equal(keywordCategory('Payslip'), 'salary');
  assert.equal(keywordCategory('Bizum primo'), 'otros');
  assert.equal(keywordCategory('Deporte'), null);
  assert.equal(keywordCategory('SGRE'), null);
});

test('importa el Registro y acierta la categoría', { skip: !SAMPLE }, () => {
  const parsed = parseWorkbook(readFileSync(SAMPLE));
  assert.equal(parsed.stats.count, 3829);
  assert.equal(parsed.stats.multiFlag, 0);
  assert.equal(parsed.stats.byCategory.deporte, 310);
  assert.equal(parsed.stats.excluded, 102);
  assert.equal(parsed.transactions[0].date, '2021-02-01');
  assert.equal(parsed.transactions.at(-1).date, '2026-12-14');
  assert.equal(parsed.transactions.at(-1).category, 'supermercado');
  assert.ok(parsed.transactions.every((tx) => Number.isFinite(tx.amountEur)));

  const index = buildIndex(parsed.transactions);
  let matched = 0;
  for (const tx of parsed.transactions) {
    observeTransaction(index, tx, -1);
    if (suggestCategory(tx.concept, index) === tx.category) matched++;
    observeTransaction(index, tx, 1);
  }
  const accuracy = matched / parsed.transactions.length;
  console.log(`Precisión auto-categoría (leave-one-out): ${(accuracy * 100).toFixed(2)}% (${matched}/${parsed.transactions.length})`);
  assert.ok(accuracy >= 0.95, `precisión ${accuracy}`);
});

test('exportar conserva el libro y escribe las filas nuevas', { skip: !SAMPLE }, () => {
  const original = readFileSync(SAMPLE);
  const entries = [
    { date: '2026-12-15', concept: 'Fakta', amountInput: 743.3, currency: 'DKK', category: 'supermercado', createdAt: 1 },
    { date: '2026-12-15', concept: 'ZZZ Manual', amountInput: 40, currency: 'EUR', category: 'amazon', createdAt: 2 },
    { date: '2026-12-15', concept: 'Deporte piscina', amountInput: 15, currency: 'EUR', category: 'deporte', createdAt: 3 },
  ];
  const exported = exportWorkbook(original, entries);
  const before = unzipXlsx(original);
  const after = unzipXlsx(exported);
  assert.equal(after['xl/calcChain.xml'], undefined);
  const allowed = new Set([
    'xl/worksheets/sheet1.xml',
    '[Content_Types].xml',
    'xl/_rels/workbook.xml.rels',
  ]);
  for (const name of Object.keys(before)) {
    if (name === 'xl/calcChain.xml') continue;
    assert.ok(after[name], `falta ${name}`);
    if (!allowed.has(name)) assert.ok(bytesEqual(before[name], after[name]), `${name} cambió`);
  }
  const ct = strFromU8(after['[Content_Types].xml']);
  assert.equal(ct.includes('calcChain'), false);
  assert.equal(
    ct.replace('<Override PartName="/customXml/itemProps1.xml"', '<Override PartName="/xl/calcChain.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"/><Override PartName="/customXml/itemProps1.xml"'),
    strFromU8(before['[Content_Types].xml']),
  );
  const rels = strFromU8(after['xl/_rels/workbook.xml.rels']);
  assert.equal(rels.includes('calcChain'), false);
  assert.equal(
    rels.replace('<Relationship Id="rId3"', '<Relationship Id="rId8" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain" Target="calcChain.xml"/><Relationship Id="rId3"'),
    strFromU8(before['xl/_rels/workbook.xml.rels']),
  );
  assert.ok(strFromU8(after['xl/workbook.xml']).includes('fullCalcOnLoad="1"'));

  const sheet = strFromU8(after['xl/worksheets/sheet1.xml']);
  const source = strFromU8(before['xl/worksheets/sheet1.xml']);
  assertWellFormed(sheet);
  assert.equal(rowXml(sheet, 2), rowXml(source, 2));
  assert.equal(rowXml(sheet, 3800), rowXml(source, 3800));
  const numbers = [...sheet.matchAll(/<row r="(\d+)"/g)].map((match) => Number(match[1]));
  for (let i = 1; i < numbers.length; i++) assert.ok(numbers[i] > numbers[i - 1]);

  const fakta = rowXml(sheet, 3831);
  columnOrder(fakta);
  assert.match(cellXml(fakta, 'B', 3831), /<v>46371<\/v>/);
  assert.match(cellXml(fakta, 'E', 3831), /<t>Fakta<\/t>/);
  assert.match(cellXml(fakta, 'G', 3831), /<v>743\.3<\/v>/);
  assert.match(cellXml(fakta, 'H', 3831), /t="shared"/);
  assert.match(cellXml(fakta, 'K', 3831), /<f /);
  assert.match(cellXml(fakta, 'Y', 3831), /<v>0<\/v>/);

  const manual = rowXml(sheet, 3832);
  columnOrder(manual);
  assert.match(cellXml(manual, 'H', 3832), /<v>40<\/v>/);
  assert.equal(cellXml(manual, 'G', 3832), null);
  assert.match(cellXml(manual, 'O', 3832), /<v>1<\/v>/);
  assert.doesNotMatch(cellXml(manual, 'O', 3832), /<v>[\s\S]*<f|<f[\s\S]*<v>/);

  const sport = rowXml(sheet, 3833);
  columnOrder(sport);
  assert.match(cellXml(sport, 'H', 3833), /<v>15<\/v>/);
  assert.match(cellXml(sport, 'Y', 3833), /<v>1<\/v>/);
  assert.match(rowXml(sheet, 3828), /ref="H3828:H3831"/);
  assert.match(rowXml(sheet, 3834), /ref="H3834:H3859"/);
  assert.match(rowXml(sheet, 3834), /G3834\/7\.433/);

  const empty = exportWorkbook(original, []);
  const emptySheet = sheetOf(empty);
  assert.equal(emptySheet, source);
});

test('clona filas plantilla cuando se acaba el hueco', { skip: !SAMPLE }, () => {
  const original = readFileSync(SAMPLE);
  const entries = Array.from({ length: 180 }, (_, i) => ({
    date: '2026-12-15',
    concept: i === 179 ? 'Fila clonada' : 'Fakta',
    amountInput: 7.433,
    currency: 'DKK',
    category: 'supermercado',
    createdAt: i + 1,
  }));
  const exported = exportWorkbook(original, entries);
  const before = unzipXlsx(original);
  const after = unzipXlsx(exported);
  const sheet = strFromU8(after['xl/worksheets/sheet1.xml']);
  assertWellFormed(sheet);
  assert.match(sheet, /<dimension ref="A1:AQ4010"\/>/);
  const clone = rowXml(sheet, 4008);
  columnOrder(clone);
  assert.match(clone, /YEAR\(B4008\)/);
  assert.match(clone, /MONTH\(B4008\)/);
  assert.match(clone, /ISOWEEKNUM\(B4008\)/);
  assert.match(clone, /G4008\/7\.433/);
  assert.match(rowXml(sheet, 4010), /<t>Fila clonada<\/t>/);
  const monthly = strFromU8(after['xl/worksheets/sheet3.xml']);
  assert.match(monthly, /<c r="Y72"><v>4010<\/v><\/c>/);
  assert.equal(monthly.replace('<c r="Y72"><v>4010</v></c>', '<c r="Y72"><v>4000</v></c>'), strFromU8(before['xl/worksheets/sheet3.xml']));
  for (const name of Object.keys(before)) {
    if (['xl/calcChain.xml', 'xl/worksheets/sheet1.xml', 'xl/worksheets/sheet3.xml', '[Content_Types].xml', 'xl/_rels/workbook.xml.rels'].includes(name)) continue;
    assert.ok(after[name] && bytesEqual(before[name], after[name]), name);
  }
});

function libreOffice(inputPath) {
  const outDir = mkdtempSync(join(tmpdir(), 'lo-out-'));
  const profile = mkdtempSync(join(tmpdir(), 'lo-profile-'));
  execFileSync('soffice', [
    '--headless',
    '--norestore',
    '--nolockcheck',
    '--nologo',
    `-env:UserInstallation=file://${profile}`,
    '--convert-to',
    'xlsx',
    '--outdir',
    outDir,
    inputPath,
  ], {
    timeout: 180000,
    env: { ...process.env, HOME: '/tmp', SAL_USE_VCLPLUGIN: 'svp' },
    stdio: ['ignore', 'pipe', 'pipe'],
  });
  return join(outDir, inputPath.split('/').pop());
}

function cachedAmount(sheetXml, row, amountColumn) {
  const rowText = rowXml(sheetXml, row);
  const cells = [...rowText.matchAll(/<c r="([A-Z]+)\d+"[^>]*>([\s\S]*?)<\/c>/g)];
  const found = cells.find((cell) => cell[2].includes(`$${amountColumn}$`));
  assert.ok(found, `no hay SUMIF de ${amountColumn} en la fila ${row}`);
  const value = found[2].match(/<v>([^<]*)<\/v>/);
  assert.ok(value, `sin valor calculado en ${found[1]}${row}`);
  return Number(value[1]);
}

test('LibreOffice recalcula el resumen con las filas nuevas', { skip: !SAMPLE, timeout: 180000 }, () => {
  const original = readFileSync(SAMPLE);
  const entries = [
    { date: '2026-12-15', concept: 'Fakta', amountInput: 743.3, currency: 'DKK', category: 'supermercado', createdAt: 1 },
    { date: '2026-12-15', concept: 'ZZZ Manual', amountInput: 40, currency: 'EUR', category: 'amazon', createdAt: 2 },
    { date: '2026-12-15', concept: 'Deporte piscina', amountInput: 15, currency: 'EUR', category: 'deporte', createdAt: 3 },
  ];
  const dir = mkdtempSync(join(tmpdir(), 'gastos-'));
  const sourcePath = join(dir, 'original.xlsx');
  const exportPath = join(dir, 'export.xlsx');
  writeFileSync(sourcePath, original);
  writeFileSync(exportPath, exportWorkbook(original, entries));
  const base = strFromU8(unzipXlsx(readFileSync(libreOffice(sourcePath)))['xl/worksheets/sheet3.xml']);
  const next = strFromU8(unzipXlsx(readFileSync(libreOffice(exportPath)))['xl/worksheets/sheet3.xml']);
  const deltas = { L: 100, P: 40, Z: 15 };
  const report = {};
  for (const [column, expected] of Object.entries(deltas)) {
    const before = cachedAmount(base, 83, column);
    const after = cachedAmount(next, 83, column);
    report[column] = { before, after, delta: after - before };
    assert.ok(Math.abs(after - before - expected) < 0.05, `${column}: ${after - before} != ${expected}`);
  }
  console.log('LibreOffice deltas diciembre 2026', report);
});
