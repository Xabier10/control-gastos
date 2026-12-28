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
import { readDataFile } from '../sync.js';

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

/** Pulsa y guarda las `count` descargas que provoca (sin hoja de compartir, la app descarga). */
async function downloads(page, click, count = 1) {
  const files = [];
  const done = new Promise((resolve) => {
    const onDownload = async (file) => {
      const path = join(mkdtempSync(join(tmpdir(), 'gastos-dl-')), file.suggestedFilename());
      await file.saveAs(path);
      files.push({ path, name: file.suggestedFilename() });
      if (files.length === count) {
        page.off('download', onDownload);
        resolve();
      }
    };
    page.on('download', onDownload);
  });
  await click();
  await done;
  return files;
}

async function download(page, click) {
  return (await downloads(page, click, 1))[0];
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
    const marzo = page.locator('#lista-semanas .week', { hasText: 'Semana 11' });
    await marzo.locator('summary').click();
    assert.match(await marzo.locator('.week-movs').innerText(), /Fakta[\s\S]*74,33 kr/);
    await shot(page, '02b-semana');
    assert.match(await page.locator('#resumen-semanas').innerText(), /Media semanal \(51 sem\.\)/);
    await page.click('#tab-meses');
    await page.selectOption('#anio-meses', '2025');
    assert.match(await page.locator('#resumen-meses').innerText(), /Media mensual \(12 meses\)/);
    await page.locator('#tabla-meses tr.clickable', { hasText: 'marzo' }).click();
    await page.waitForFunction(() => document.querySelector('#filtro-desde').value === '2025-03-01' && document.querySelector('#filtro-hasta').value === '2025-03-31');
    assert.equal(await page.locator('#lista-movs .entry').count(), 2);

    // La columna fija tapa por completo lo que pasa por debajo al deslizar la tabla.
    await page.click('#tab-meses');
    const hueco = await page.evaluate(() => {
      const wrap = document.querySelector('#tabla-meses').closest('.table-wrap');
      wrap.scrollLeft = 200;
      const box = wrap.getBoundingClientRect();
      const fails = [];
      for (const row of wrap.querySelectorAll('tbody tr')) {
        const first = row.firstElementChild;
        const y = first.getBoundingClientRect().top + 4;
        for (let x = box.left + 1; x < first.getBoundingClientRect().right - 1; x += 2) {
          const hit = document.elementFromPoint(x, y);
          if (hit && hit.closest('td, th') && hit.closest('td, th') !== first) fails.push(`${first.textContent} en x=${Math.round(x - box.left)}`);
        }
      }
      wrap.scrollLeft = 0;
      return { scrolled: wrap.scrollLeft === 0, fails };
    });
    assert.deepEqual(hueco.fails, []);

    // Años: una fila por año, total, media anual y filtro al tocar.
    await page.click('#tab-anios');
    await page.waitForSelector('#tabla-anios tr.clickable');
    const anios = await page.locator('#tabla-anios').innerText();
    assert.match(anios, /Vs\. año ant\./);
    assert.match(anios, /Total/);
    assert.match(anios, /Media anual/);
    assert.match(await page.locator('#resumen-anios').innerText(), /Gasto medio anual/);
    await shot(page, '02c-anios');
    await page.locator('#tabla-anios tr.clickable', { hasText: '2025' }).click();
    await page.waitForFunction(() => document.querySelector('#filtro-desde').value === '2025-01-01' && document.querySelector('#filtro-hasta').value === '2025-12-31');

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

    // Exportar: Excel y archivo de datos; solo se marca como exportado al confirmar.
    const exported = await downloads(page, () => page.click('#exportar'), 2);
    const xlsx = exported.find((file) => file.name.endsWith('.xlsx'));
    const dataFile = exported.find((file) => file.name === 'Gastos_datos.json');
    assert.ok(dataFile, exported.map((file) => file.name).join(','));
    assert.match(xlsx.name, /^Gastos_\d{4}-\d{2}-\d{2}\.xlsx$/);
    assert.equal(readDataFile(readFileSync(dataFile.path, 'utf8')).txs.length, 7);
    const concepts = parseWorkbook(readFileSync(xlsx.path)).transactions.map((tx) => tx.concept);
    assert.ok(concepts.includes('Alquiler') && concepts.filter((c) => c === 'Fakta').length === 2);
    assert.match(await page.locator('#pendientes').innerText(), /2 entradas sin exportar/);
    await page.locator('#toast .btn', { hasText: 'Sí, guardados' }).click();
    await page.waitForFunction(() => document.querySelector('#pendientes').textContent === 'Todo exportado');

    // Copia de seguridad.
    await page.click('#ajustes');
    const backup = await download(page, () => page.click('#copia'));
    const data = readDataFile(readFileSync(backup.path, 'utf8'));
    assert.equal(data.txs.length, 7);
    assert.equal(data.settings.budgets.supermercado, 100);
    await page.waitForFunction(() => /hoy/.test(document.querySelector('#ultima-copia').textContent));

    // Otro dispositivo: empieza desde el archivo de datos, añade algo y lo devuelve.
    const other = await browser.newContext({ locale: 'es-ES', timezoneId: 'Europe/Copenhagen', viewport: { width: 390, height: 844 }, acceptDownloads: true });
    const pageB = await other.newPage();
    pageB.on('pageerror', (error) => errors.push(`B: ${error}`));
    await pageB.goto(base, { waitUntil: 'networkidle' });
    await pageB.setInputFiles('#sync-inicial', dataFile.path);
    await pageB.waitForFunction(() => /7 movimientos/.test(document.querySelector('#resumen').textContent));
    await pageB.fill('#concepto', 'Desde el iPad');
    await pageB.fill('#importe', '9');
    await pageB.click('#guardar');
    await pageB.locator('#recientes .entry', { hasText: 'Alquiler' }).locator('.btn.danger').click();
    await pageB.waitForFunction(() => !/Alquiler/.test(document.querySelector('#recientes').textContent));
    await pageB.click('#ajustes');
    const fromB = await download(pageB, () => pageB.click('#guardar-datos'));
    await shot(pageB, '06-ipad-ajustes');

    // De vuelta en el primero: ⇅ junta los cambios (alta y borrado) sin duplicar.
    await page.click('#tab-anadir');
    await page.fill('#concepto', 'Solo en el iPhone');
    await page.fill('#importe', '3');
    await page.click('#guardar');
    await page.waitForFunction(() => /8 movimientos/.test(document.querySelector('#resumen').textContent));
    await page.setInputFiles('#sync-file', fromB.path);
    await page.waitForFunction(() => /Desde el iPad/.test(document.querySelector('#recientes').textContent));
    assert.match(await page.locator('#resumen').innerText(), /8 movimientos/);
    const recientes = await page.locator('#recientes').innerText();
    assert.match(recientes, /Desde el iPad/);
    assert.match(recientes, /Solo en el iPhone/);
    assert.doesNotMatch(recientes, /Alquiler/);
    assert.match(await page.locator('#toast').innerText(), /1 nuevo, 1 borrado/);
    await page.locator('#toast .btn', { hasText: 'Luego' }).click();
    await shot(page, '07-sincronizado');

    // Y al revés: el segundo recibe lo que solo tenía el primero.
    const fromA = await download(page, async () => { await page.click('#ajustes'); await page.click('#guardar-datos'); });
    await pageB.setInputFiles('#sync-file', fromA.path);
    await pageB.waitForFunction(() => /Solo en el iPhone/.test(document.querySelector('#recientes').textContent));
    assert.match(await pageB.locator('#toast').innerText(), /Sincronizado: 1 nuevo, 1 cambiado\./);
    await other.close();

    // Volver a importar conserva las entradas de la app que no están en el Excel.
    await page.click('#ajustes');
    await page.setInputFiles('#reimportar', xlsxPath);
    await page.waitForFunction(() => /Se han conservado 3 /.test(document.querySelector('#toast').textContent));
    assert.match(await page.locator('#resumen').innerText(), /8 movimientos/);
    assert.match(await page.locator('#recientes').innerText(), /Solo en el iPhone/);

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
    assert.match(await page.getAttribute('meta[name="viewport"]', 'content'), /maximum-scale=1, user-scalable=no/);
    assert.equal(meta.manifest.shortcuts.length, 3);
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

test('se corrigen y borran movimientos del Excel desde Movimientos', { timeout: 120000, skip: !chromium && 'falta playwright' }, async () => {
  const dir = mkdtempSync(join(tmpdir(), 'gastos-e2e-'));
  const xlsxPath = join(dir, 'Registro.xlsx');
  writeFileSync(xlsxPath, makeWorkbook());
  const server = await startServer();
  const browser = await chromium.launch();
  const context = await browser.newContext({ locale: 'es-ES', timezoneId: 'Europe/Copenhagen', viewport: { width: 390, height: 844 }, acceptDownloads: true });
  const page = await context.newPage();
  const errors = [];
  page.on('pageerror', (error) => errors.push(String(error)));
  page.on('console', (msg) => { if (msg.type() === 'error') errors.push(msg.text()); });
  try {
    await page.goto(`http://127.0.0.1:${server.address().port}/`, { waitUntil: 'networkidle' });
    await page.setInputFiles('#archivo', xlsxPath);
    await page.waitForFunction(() => /5 movimientos/.test(document.querySelector('#resumen').textContent));
    await page.click('#tab-movimientos');

    // Corregir una fila del Excel sin salir de la pestaña.
    await page.fill('#buscar', 'payslip');
    await page.waitForFunction(() => document.querySelectorAll('#lista-movs .entry').length === 1);
    await page.locator('#lista-movs .entry .btn', { hasText: 'Editar' }).click();
    await page.waitForSelector('#editor[open]');
    assert.match(await page.locator('#ed-origen').innerText(), /fila 4/);
    assert.equal(await page.inputValue('#ed-importe'), '3000');
    await page.fill('#ed-importe', '3100');
    await page.fill('#ed-concepto', 'Payslip febrero');
    await shot(page, '08-editar');
    await page.click('#ed-guardar');
    await page.waitForFunction(() => !document.querySelector('#editor').open);
    await page.fill('#buscar', 'payslip');
    await page.waitForFunction(() => /Payslip febrero[\s\S]*3100,00\s€[\s\S]*corregido/.test(document.querySelector('#lista-movs').textContent));
    assert.equal(await page.locator('#lista-movs .entry').count(), 1);
    assert.equal(await page.locator('#tab-movimientos').getAttribute('aria-selected'), 'true');

    // Borrar una fila del Excel, deshacer y volver a borrar.
    await page.fill('#buscar', 'amazon');
    await page.waitForFunction(() => document.querySelectorAll('#lista-movs .entry').length === 1);
    await page.locator('#lista-movs .entry .btn.danger').click();
    await page.waitForFunction(() => /4 movimientos/.test(document.querySelector('#resumen').textContent));
    await page.locator('#toast .btn', { hasText: 'Deshacer' }).click();
    await page.waitForFunction(() => /5 movimientos/.test(document.querySelector('#resumen').textContent));
    await page.locator('#lista-movs .entry .btn', { hasText: 'Editar' }).click();
    await page.click('#ed-borrar');
    await page.waitForFunction(() => /4 movimientos/.test(document.querySelector('#resumen').textContent));

    // En Añadir quedan como cambios pendientes, con «Recuperar» para el borrado.
    await page.click('#tab-anadir');
    const recientes = await page.locator('#recientes').innerText();
    assert.match(recientes, /Payslip febrero[\s\S]*corregido · pendiente/);
    assert.match(recientes, /Amazon pedido[\s\S]*borrado del Excel · pendiente/);
    assert.match(await page.locator('#pendientes').innerText(), /2 entradas sin exportar/);
    await shot(page, '09-pendientes');

    // El Excel exportado lleva la corrección y ya no tiene la fila borrada.
    const files = await downloads(page, () => page.click('#exportar'), 2);
    const xlsx = files.find((file) => file.name.endsWith('.xlsx'));
    const rows = parseWorkbook(readFileSync(xlsx.path)).transactions;
    assert.deepEqual(rows.map((tx) => tx.concept), ['Netto', 'Alquiler', 'Payslip febrero', 'Fakta']);
    assert.equal(rows[2].amountEur, 3100);

    // Volver al original del Excel.
    await page.locator('#toast .btn', { hasText: 'Todavía no' }).click();
    await page.locator('#recientes .entry', { hasText: 'Payslip febrero' }).locator('.btn', { hasText: 'Editar' }).click();
    await page.click('#ed-restaurar');
    await page.click('#tab-movimientos');
    await page.fill('#buscar', 'payslip');
    await page.waitForFunction(() => /Payslip[\s\S]*3000,00\s€[\s\S]*Excel/.test(document.querySelector('#lista-movs').textContent));
    assert.deepEqual(errors, []);
  } finally {
    await browser.close();
    await new Promise((resolve) => server.close(resolve));
  }
});

test('gasto rápido al abrir la app', { timeout: 120000, skip: !chromium && 'falta playwright' }, async () => {
  const dir = mkdtempSync(join(tmpdir(), 'gastos-e2e-'));
  const xlsxPath = join(dir, 'Registro.xlsx');
  writeFileSync(xlsxPath, makeWorkbook());
  const server = await startServer();
  const base = `http://127.0.0.1:${server.address().port}/`;
  const browser = await chromium.launch();
  const context = await browser.newContext({ locale: 'es-ES', timezoneId: 'Europe/Copenhagen', viewport: { width: 390, height: 844 } });
  const page = await context.newPage();
  const errors = [];
  page.on('pageerror', (error) => errors.push(String(error)));
  try {
    await page.goto(base, { waitUntil: 'networkidle' });
    assert.equal(await page.evaluate(() => document.querySelector('#rapido').open), false, 'sin datos no aparece');
    await page.setInputFiles('#archivo', xlsxPath);
    await page.waitForFunction(() => /5 movimientos/.test(document.querySelector('#resumen').textContent));

    // Al abrir la app aparece la ventana, con el importe listo para escribir.
    await page.reload({ waitUntil: 'networkidle' });
    await page.waitForFunction(() => document.querySelector('#rapido').open);
    assert.equal(await page.evaluate(() => document.activeElement.id), 'rp-importe');
    await page.keyboard.type('45');
    await page.locator('#rp-frecuentes .chip', { hasText: 'Fakta' }).click();
    assert.equal(await page.inputValue('#rp-importe'), '45', 'el importe escrito no se sustituye');
    assert.match(await page.locator('#rp-info').innerText(), /Supermercado · hoy · ≈ 6,05/);
    await shot(page, '10-rapido');
    await page.click('#rp-guardar');
    await page.waitForFunction(() => /6 movimientos/.test(document.querySelector('#resumen').textContent));
    assert.equal(await page.evaluate(() => document.querySelector('#rapido').open), false);
    assert.match(await page.locator('#recientes').innerText(), /Fakta[\s\S]*Supermercado · 45,00 kr/);

    // Desde ⚡, con el último importe del concepto; Deshacer lo quita.
    await page.click('#rapido-btn');
    await page.fill('#rp-concepto', 'Alquiler');
    assert.equal(await page.inputValue('#rp-importe'), '7433,00');
    await page.click('#rp-guardar');
    await page.waitForFunction(() => /7 movimientos/.test(document.querySelector('#resumen').textContent));
    await page.locator('#toast .btn', { hasText: 'Deshacer' }).click();
    await page.waitForFunction(() => /6 movimientos/.test(document.querySelector('#resumen').textContent));

    // Sin importe no se guarda.
    await page.click('#rapido-btn');
    await page.fill('#rp-concepto', 'Nuevo sitio');
    await page.click('#rp-guardar');
    assert.equal(await page.evaluate(() => document.querySelector('#rapido').open), true);
    assert.match(await page.locator('#resumen').innerText(), /6 movimientos/);
    await page.click('#rp-cerrar');

    // Se puede desactivar; el acceso directo lo abre igualmente.
    await page.click('#ajustes');
    await page.uncheck('#rapido-inicio');
    await page.waitForFunction(() => new Promise((resolve) => {
      const open = indexedDB.open('control-gastos');
      open.onsuccess = () => {
        const req = open.result.transaction('meta').objectStore('meta').get('settings');
        req.onsuccess = () => {
          open.result.close();
          resolve(req.result?.quickOnLaunch === false);
        };
      };
    }));
    await page.reload({ waitUntil: 'networkidle' });
    await page.waitForFunction(() => /6 movimientos/.test(document.querySelector('#resumen').textContent));
    assert.equal(await page.evaluate(() => document.querySelector('#rapido').open), false);
    await page.goto(`${base}?accion=rapido`, { waitUntil: 'networkidle' });
    await page.waitForFunction(() => document.querySelector('#rapido').open);
    assert.deepEqual(errors, []);
  } finally {
    await browser.close();
    await new Promise((resolve) => server.close(resolve));
  }
});

test('nada se sale de la pantalla en móviles estrechos', { timeout: 120000, skip: !chromium && 'falta playwright' }, async () => {
  const dir = mkdtempSync(join(tmpdir(), 'gastos-e2e-'));
  const xlsxPath = join(dir, 'Registro.xlsx');
  writeFileSync(xlsxPath, makeWorkbook());
  const server = await startServer();
  const browser = await chromium.launch();
  try {
    for (const width of [320, 375, 390, 401, 440, 520, 600]) {
      const context = await browser.newContext({ locale: 'es-ES', viewport: { width, height: 800 } });
      const page = await context.newPage();
      await page.goto(`http://127.0.0.1:${server.address().port}/`, { waitUntil: 'networkidle' });
      await page.setInputFiles('#archivo', xlsxPath);
      await page.waitForFunction(() => /5 movimientos/.test(document.querySelector('#resumen').textContent));
      if (await page.evaluate(() => document.querySelector('#rapido').open)) await page.click('#rp-cerrar');
      const overflow = () => page.evaluate(() => {
        const bad = [];
        if (document.documentElement.scrollWidth > innerWidth) bad.push(`página ${document.documentElement.scrollWidth} > ${innerWidth}`);
        const scroller = document.querySelector('#scroller');
        if (scroller.scrollWidth > scroller.clientWidth) bad.push(`contenido ${scroller.scrollWidth} > ${scroller.clientWidth}`);
        for (const node of document.querySelectorAll('input, select, button, .btn, h1, .brand p')) {
          const box = node.getBoundingClientRect();
          if (!box.width || node.closest('.hidden, .chips, .table-wrap, dialog:not([open])')) continue;
          const card = node.closest('.card, dialog, .top') || document.body;
          const limit = card.getBoundingClientRect();
          if (box.right > Math.min(limit.right, innerWidth) + 0.5 || box.left < Math.max(limit.left, 0) - 0.5) {
            bad.push(`${node.id || node.className || node.tagName} ${Math.round(box.left)}-${Math.round(box.right)}`);
          }
        }
        const brand = document.querySelector('.brand').getBoundingClientRect();
        const actions = document.querySelector('.top-actions').getBoundingClientRect();
        if (brand.right > actions.left + 0.5) bad.push(`el título (${Math.round(brand.right)}) pisa los botones (${Math.round(actions.left)})`);
        for (const text of document.querySelectorAll('.brand h1, .brand p')) {
          const range = document.createRange();
          range.selectNodeContents(text);
          const visible = getComputedStyle(text).overflow === 'hidden' ? text.getBoundingClientRect().right : range.getBoundingClientRect().right;
          if (visible > actions.left + 0.5) bad.push(`«${text.textContent}» llega a ${Math.round(visible)} y los botones empiezan en ${Math.round(actions.left)}`);
        }
        for (const button of document.querySelectorAll('#tabs button')) {
          if (button.scrollWidth > button.clientWidth + 0.5) bad.push(`la pestaña «${button.textContent}» no cabe (${button.scrollWidth} > ${button.clientWidth})`);
        }
        const top = document.querySelector('.top');
        if (top.getBoundingClientRect().height > 90) bad.push(`cabecera de ${Math.round(top.getBoundingClientRect().height)} px`);
        return bad;
      });
      for (const tab of ['anadir', 'movimientos', 'semanas', 'meses', 'anios', 'graficos']) {
        await page.click(`#tab-${tab}`);
        assert.deepEqual(await overflow(), [], `${width}px, ${tab}`);
      }
      // Solo se desplaza el contenido: la página no y la barra sigue pegada abajo.
      await page.click('#tab-semanas');
      const fija = await page.evaluate(() => {
        const scroller = document.querySelector('#scroller');
        scroller.scrollTop = scroller.scrollHeight;
        const bar = document.querySelector('#tabs').getBoundingClientRect();
        return {
          scrolled: scroller.scrollTop > 0,
          page: document.documentElement.scrollHeight - innerHeight,
          bottom: Math.round(bar.bottom), height: innerHeight,
          last: Math.round(document.querySelector('#lista-semanas').lastElementChild.getBoundingClientRect().bottom),
          top: Math.round(bar.top),
          // En la app de inicio de iOS, «fixed» se ancla a una zona más corta que la pantalla.
          position: getComputedStyle(document.querySelector('#tabs')).position,
        };
      });
      assert.ok(fija.scrolled, `${width}px: el contenido no se desplaza`);
      assert.ok(fija.page <= 0, `${width}px: la página se desplaza ${fija.page} px`);
      assert.equal(fija.bottom, fija.height, `${width}px: la barra no está abajo`);
      assert.notEqual(fija.position, 'fixed', `${width}px: la barra no debe flotar`);
      assert.ok(fija.last <= fija.top, `${width}px: la última semana queda bajo la barra (${fija.last} > ${fija.top})`);
      await page.click('#ajustes');
      assert.deepEqual(await overflow(), [], `${width}px, ajustes`);
      await page.click('#rapido-btn');
      await page.click('#rp-mas summary');
      assert.deepEqual(await overflow(), [], `${width}px, gasto rápido`);
      await page.click('#rp-cerrar');
      await page.click('#tab-movimientos');
      await page.locator('#lista-movs .btn', { hasText: 'Editar' }).first().click();
      assert.deepEqual(await overflow(), [], `${width}px, editar`);
      await shot(page, `11-ancho-${width}`);
      await context.close();
    }
  } finally {
    await browser.close();
    await new Promise((resolve) => server.close(resolve));
  }
});
