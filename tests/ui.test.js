import test from 'node:test';
import assert from 'node:assert/strict';
import { createServer } from 'node:http';
import { existsSync, mkdtempSync, readFileSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { extname, join, normalize } from 'node:path';
import { execFileSync } from 'node:child_process';
import { unzipXlsx } from '../excel.js';
import { strFromU8 } from '../vendor/fflate.js';

let webkit = null;
try {
  ({ webkit } = await import('/tmp/node_modules/playwright-core/index.mjs'));
} catch {
  webkit = null;
}

const ROOT = new URL('..', import.meta.url).pathname;
const SAMPLE = process.env.SAMPLE_XLSX || '/home/ubuntu/.cursor/projects/workspace/uploads/muestra_6c10.xlsx';
const ARTIFACTS = '/opt/cursor/artifacts';
const TYPES = {
  '.html': 'text/html; charset=utf-8',
  '.js': 'text/javascript; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.json': 'application/json; charset=utf-8',
  '.png': 'image/png',
  '.txt': 'text/plain; charset=utf-8',
};

function startServer() {
  const server = createServer((req, res) => {
    const url = new URL(req.url, 'http://127.0.0.1');
    let path = decodeURIComponent(url.pathname);
    if (path.endsWith('/')) path += 'index.html';
    const file = normalize(join(ROOT, path));
    if (!file.startsWith(ROOT)) {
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
  return new Promise((resolve) => {
    server.listen(0, '127.0.0.1', () => resolve(server));
  });
}

test('la PWA funciona en WebKit a tamaño de iPhone', { timeout: 180000, skip: !webkit || !existsSync(SAMPLE) }, async () => {
  const server = await startServer();
  const { port } = server.address();
  const external = [];
  const browser = await webkit.launch();
  const context = await browser.newContext({
    locale: 'es-ES',
    viewport: { width: 390, height: 844 },
    deviceScaleFactor: 2,
    serviceWorkers: 'allow',
  });
  const page = await context.newPage();
  const pageErrors = [];
  page.on('pageerror', (error) => pageErrors.push(String(error)));
  page.on('console', (msg) => { if (msg.type() === 'error') pageErrors.push(msg.text()); });
  page.on('request', (request) => {
    const host = new URL(request.url()).hostname;
    if (request.url().startsWith('blob:')) return;
    if (host !== '127.0.0.1' && host !== 'localhost') external.push(request.url());
  });
  try {
    await page.goto(`http://127.0.0.1:${port}/`, { waitUntil: 'networkidle' });
    await page.screenshot({ path: join(ARTIFACTS, '01-vacio.png') });
    await page.setInputFiles('#archivo', SAMPLE);
    await page.waitForSelector('#resumen', { timeout: 30000 });
    await page.waitForFunction(() => /3\.829|3829/.test(document.querySelector('#resumen').textContent));
    await page.fill('#concepto', 'Fakta');
    await page.waitForFunction(() => document.querySelector('#categoria').value === 'supermercado');
    await page.fill('#fecha', '2026-12-15');
    await page.fill('#importe', '74,33');
    await page.click('#guardar');
    await page.waitForSelector('.entry');
    assert.match(await page.locator('.entry').innerText(), /Fakta/);
    await page.screenshot({ path: join(ARTIFACTS, '02-anadir.png') });

    await page.click('#tab-semanas');
    await page.waitForSelector('#lista-semanas article');
    assert.match(await page.locator('#lista-semanas').innerText(), /Semana/);
    await page.screenshot({ path: join(ARTIFACTS, '03-semanas.png') });

    await page.click('#tab-meses');
    await page.waitForSelector('#tabla-meses tr');
    assert.match(await page.locator('#tabla-meses').innerText(), /Total/);
    assert.match(await page.locator('#tabla-meses').innerText(), /Media/);
    await page.screenshot({ path: join(ARTIFACTS, '04-meses.png') });

    await page.click('#tab-graficos');
    const chartState = await page.evaluate(() => ({
      panel: document.getElementById('panel-graficos')?.className,
      html: document.getElementById('chart-mensual')?.innerHTML?.slice(0, 180) || '',
      error: document.getElementById('error')?.textContent || '',
    }));
    if (!chartState.html.includes('svg')) throw new Error(chartState.error || 'El gráfico mensual no se ha dibujado');
    await page.waitForSelector('#chart-mensual svg');
    await page.waitForSelector('#chart-categoria svg');
    await page.screenshot({ path: join(ARTIFACTS, '05-graficos.png') });
    await page.locator('#chart-acumulado').scrollIntoViewIfNeeded();
    await page.waitForSelector('#chart-acumulado svg');
    await page.waitForSelector('#chart-semanal svg');
    await page.screenshot({ path: join(ARTIFACTS, '06-graficos-abajo.png') });

    const downloadPromise = page.waitForEvent('download');
    await page.click('#exportar');
    const download = await downloadPromise;
    const dir = mkdtempSync(join(tmpdir(), 'ui-xlsx-'));
    const saved = join(dir, download.suggestedFilename());
    await download.saveAs(saved);
    const sheet = strFromU8(unzipXlsx(readFileSync(saved))['xl/worksheets/sheet1.xml']);
    assert.match(sheet, /<t>Fakta<\/t>/);
    const profile = mkdtempSync(join(tmpdir(), 'lo-ui-'));
    const outDir = mkdtempSync(join(tmpdir(), 'lo-ui-out-'));
    execFileSync('soffice', [
      '--headless', '--norestore', '--nolockcheck', '--nologo',
      `-env:UserInstallation=file://${profile}`,
      '--convert-to', 'xlsx', '--outdir', outDir, saved,
    ], { timeout: 180000, env: { ...process.env, HOME: '/tmp', SAL_USE_VCLPLUGIN: 'svp' }, stdio: ['ignore', 'pipe', 'pipe'] });
    const opened = strFromU8(unzipXlsx(readFileSync(join(outDir, download.suggestedFilename())))['xl/worksheets/sheet3.xml']);
    assert.match(opened, /<v>/);

    const meta = await page.evaluate(async () => {
      const href = document.querySelector('link[rel="manifest"]').href;
      const json = await fetch(href).then((response) => response.json());
      const ready = await navigator.serviceWorker.ready;
      return { json, active: Boolean(ready.active) };
    });
    assert.equal(meta.json.name, 'Control de Gastos');
    assert.equal(meta.json.short_name, 'Gastos');
    assert.equal(meta.json.display, 'standalone');
    assert.equal(meta.json.start_url, './');
    assert.equal(meta.json.scope, './');
    assert.equal(meta.active, true);
    assert.deepEqual(external, []);
    writeFileSync(join(ARTIFACTS, 'ui-result.json'), JSON.stringify({ filename: download.suggestedFilename(), manifest: meta.json }, null, 2));
  } finally {
    await browser.close();
    await new Promise((resolve) => server.close(resolve));
  }
});
