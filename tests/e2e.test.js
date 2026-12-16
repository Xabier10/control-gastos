// Recorre la app en Chromium a tamaño de iPhone con el libro sintético.
// Necesita el paquete playwright (npm install) y su Chromium; si no está, se salta.
import test from 'node:test';
import assert from 'node:assert/strict';
import { createServer } from 'node:http';
import { createRequire } from 'node:module';
import { mkdirSync, mkdtempSync, readFileSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { extname, join, normalize } from 'node:path';
import { makeWorkbook } from './fixtures/workbook.js';
import { parseWorkbook } from '../excel.js';
import { readBackup } from '../stats.js';

let chromium = null;
try {
  ({ chromium } = createRequire(import.meta.url)('playwright'));
} catch {
  chromium = null;
}

const ROOT = new URL('..', import.meta.url).pathname;
const SHOTS = process.env.SCREENSHOTS_DIR || null;
const TYPES = {
  '.html': 'text/html; charset=utf-8',
  '.js': 'text/javascript; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.json': 'application/json; charset=utf-8',
  '.png': 'image/png',
};

function startServer() {
  const server = createServer((req, res) => {
    let path = decodeURIComponent(new URL(req.url, 'http://127.0.0.1').pathname);
    if (path.endsWith('/')) path += 'index.html';
    const file = normalize(join(ROOT, path));
    if (!file.startsWith(ROOT) || file.includes('/.git/')) {
      res.writeHead(403);
      res.end();
      return;
    }
    try {
      const body = readFileSync(file);
      res.writeHead(200, { 'content-type': TYPES[extname(file)] || 'application/octet-stream' });
      res.end(body);
    } catch {
      res.writeHead(404);
      res.end('missing');
    }
  });
  return new Promise((resolve) => server.listen(0, '127.0.0.1', () => resolve(server)));
}

async function shot(page, name) {
  if (!SHOTS) return;
  mkdirSync(SHOTS, { recursive: true });
  await page.screenshot({ path: join(SHOTS, `${name}.png`), fullPage: true });
}

async function download(page, click) {
  const pending = page.waitForEvent('download');
  await click();
  const file = await pending;
  const path = join(mkdtempSync(join(tmpdir(), 'gastos-dl-')), file.suggestedFilename());
  await file.saveAs(path);
  return { path, name: file.suggestedFilename() };
}

test('la PWA funciona de principio a fin', { timeout: 120000, skip: !chromium && 'falta playwright' }, async () => {
  const dir = mkdtempSync(join(tmpdir(), 'gastos-e2e-'));
  const xlsxPath = join(dir, 'Registro.xlsx');
  writeFileSync(xlsxPath, makeWorkbook());
  const server = await startServer();
  const { port } = server.address();
  const browser = await chromium.launch();
  const context = await browser.newContext({
    locale: 'es-ES',
    timezoneId: 'Europe/Copenhagen',
    viewport: { width: 390, height: 844 },
    acceptDownloads: true,
  });
  const page = await context.newPage();
  const errors = [];
  const external = [];
  page.on('pageerror', (error) => errors.push(String(error)));
  page.on('console', (msg) => { if (msg.type() === 'error') errors.push(msg.text()); });
  page.on('request', (request) => {
    const url = request.url();
    if (url.startsWith('blob:') || url.startsWith('data:')) return;
    if (!['127.0.0.1', 'localhost'].includes(new URL(url).hostname)) external.push(url);
  });
  page.on('dialog', (dialog) => dialog.accept());
  const base = `http://127.0.0.1:${port}/`;
  try {
    await page.goto(base, { waitUntil: 'networkidle' });
    await page.setInputFiles('#archivo', xlsxPath);
    await page.waitForFunction(() => /5 movimientos/.test(document.querySelector('#resumen').textContent));

    // Conceptos frecuentes y último importe.
    const chips = await page.locator('#frecuentes .chip').allInnerTexts();
    assert.ok(chips.includes('Fakta') && chips.includes('Netto'), chips.join(','));
    await page.locator('#frecuentes .chip', { hasText: 'Fakta' }).click();
    assert.equal(await page.inputValue('#concepto'), 'Fakta');
    assert.equal(await page.inputValue('#importe'), '148,66');
    assert.equal(await page.inputValue('#categoria'), 'supermercado');
    await page.fill('#importe', '74,33');
    await page.fill('#fecha', '2025-03-10');
    await page.click('#guardar');
    await page.waitForSelector('#recientes .entry');
    assert.match(await page.locator('#recientes').innerText(), /Fakta/);
    await shot(page, '01-anadir');

    // Borrar y deshacer.
    await page.locator('#recientes .entry .btn.danger').first().click();
    await page.waitForFunction(() => !document.querySelector('#recientes .entry'));
    await page.locator('#toast .btn', { hasText: 'Deshacer' }).click();
    await page.waitForSelector('#recientes .entry');

    // Buscar movimientos.
    await page.click('#tab-movimientos');
    await page.fill('#buscar', 'netto');
    await page.waitForFunction(() => document.querySelectorAll('#lista-movs .entry').length === 1);
    await page.fill('#buscar', '');
    await page.selectOption('#filtro-categoria', 'supermercado');
    await page.waitForFunction(() => document.querySelectorAll('#lista-movs .entry').length === 3);
    await shot(page, '02-movimientos');

    // Semanas (con semanas vacías) y meses.
    await page.click('#tab-semanas');
    await page.selectOption('#anio-semanas', '2025');
    await page.waitForSelector('#lista-semanas .week.quiet');
    assert.match(await page.locator('#resumen-semanas').innerText(), /Media semanal \(51 sem\.\)/);
    await page.click('#tab-meses');
    await page.selectOption('#anio-meses', '2025');
    assert.match(await page.locator('#resumen-meses').innerText(), /Media mensual \(12 meses\)/);
    await page.locator('#tabla-meses tr.clickable', { hasText: 'marzo' }).click();
    await page.waitForFunction(() => document.querySelector('#filtro-desde').value === '2025-03-01' && document.querySelector('#filtro-hasta').value === '2025-03-31');
    assert.equal(await page.locator('#lista-movs .entry').count(), 2);

    // Gráficos con valores al tocar.
    await page.click('#tab-graficos');
    await page.waitForSelector('#chart-mensual svg');
    await page.locator('#chart-mensual .hit').last().click();
    await page.waitForSelector('#chart-mensual .tip:not(.hidden)');
    await shot(page, '03-graficos');

    // Ajustes: presupuesto y gasto fijo.
    await page.click('#ajustes');
    await page.locator('#presupuestos label', { hasText: 'Supermercado' }).locator('input').fill('100');
    await page.locator('#presupuestos label', { hasText: 'Supermercado' }).locator('input').press('Tab');
    await page.fill('#fijo-concepto', 'Alquiler');
    await page.fill('#fijo-importe', '7433');
    await page.selectOption('#fijo-categoria', 'alquiler');
    await page.fill('#fijo-dia', '1');
    await page.click('#form-fijo button[type="submit"]');
    await page.waitForSelector('#fijos-plantillas .entry');
    await shot(page, '04-ajustes');
    await page.click('#tab-anadir');
    await page.waitForSelector('#mes-presupuestos .budget');
    await page.waitForSelector('#fijos:not(.hidden)');
    await page.locator('#fijos .btn', { hasText: 'Apuntar' }).first().click();
    await page.waitForFunction(() => document.querySelector('#fijos').classList.contains('hidden'));
    assert.match(await page.locator('#recientes').innerText(), /Alquiler/);
    await shot(page, '05-mes');

    // Exportar: solo se marca como exportado al confirmar.
    const xlsx = await download(page, () => page.click('#exportar'));
    assert.match(xlsx.name, /^Gastos_\d{4}-\d{2}-\d{2}\.xlsx$/);
    const concepts = parseWorkbook(readFileSync(xlsx.path)).transactions.map((tx) => tx.concept);
    assert.ok(concepts.includes('Alquiler') && concepts.filter((c) => c === 'Fakta').length === 2);
    assert.match(await page.locator('#pendientes').innerText(), /2 entradas sin exportar/);
    await page.locator('#toast .btn', { hasText: 'Sí, guardado' }).click();
    await page.waitForFunction(() => document.querySelector('#pendientes').textContent === 'Todo exportado');

    // Copia de seguridad.
    await page.click('#ajustes');
    const backup = await download(page, () => page.click('#copia'));
    const data = readBackup(readFileSync(backup.path, 'utf8'));
    assert.equal(data.txs.length, 7);
    assert.equal(data.settings.budgets.supermercado, 100);
    await page.waitForFunction(() => /hoy/.test(document.querySelector('#ultima-copia').textContent));

    // Volver a importar conserva lo pendiente.
    await page.click('#tab-anadir');
    await page.fill('#concepto', 'Pendiente');
    await page.fill('#importe', '5');
    await page.click('#guardar');
    await page.click('#ajustes');
    await page.setInputFiles('#reimportar', xlsxPath);
    await page.waitForFunction(() => /6 movimientos/.test(document.querySelector('#resumen').textContent));
    assert.match(await page.locator('#recientes').innerText(), /Pendiente/);

    // Restaurar la copia.
    await page.click('#ajustes');
    await page.setInputFiles('#restaurar', backup.path);
    await page.waitForFunction(() => /7 movimientos/.test(document.querySelector('#resumen').textContent));

    // Acceso directo y service worker.
    await page.goto(`${base}?accion=movimientos`, { waitUntil: 'networkidle' });
    await page.waitForSelector('#panel-movimientos:not(.hidden)');
    const meta = await page.evaluate(async () => {
      const manifest = await fetch(document.querySelector('link[rel="manifest"]').href).then((r) => r.json());
      const ready = await navigator.serviceWorker.ready;
      return { manifest, active: Boolean(ready.active) };
    });
    assert.equal(meta.active, true);
    assert.equal(meta.manifest.shortcuts.length, 2);
    assert.ok(meta.manifest.icons.some((icon) => icon.purpose === 'maskable'));

    // Sin red: la app sigue cargando desde la caché.
    await context.setOffline(true);
    await page.reload({ waitUntil: 'load' });
    await page.waitForFunction(() => /7 movimientos/.test(document.querySelector('#resumen').textContent));
    await context.setOffline(false);

    assert.deepEqual(external, []);
    assert.deepEqual(errors, []);
  } finally {
    await browser.close();
    await new Promise((resolve) => server.close(resolve));
  }
});
