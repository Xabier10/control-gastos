import test from 'node:test';
import assert from 'node:assert/strict';
import { existsSync, readdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';

const ROOT = new URL('..', import.meta.url).pathname;

test('el service worker guarda todo lo que la app necesita sin red', () => {
  const source = readFileSync(join(ROOT, 'sw.js'), 'utf8');
  const listed = [...source.match(/const ASSETS = \[([\s\S]*?)\];/)[1].matchAll(/'\.\/([^']*)'/g)].map((m) => m[1]);
  for (const path of listed.filter(Boolean)) assert.ok(existsSync(join(ROOT, path)), `sw.js lista ${path}, que no existe`);
  const needed = [
    ...readdirSync(ROOT).filter((name) => /\.(js|css|html|png|json)$/.test(name) && !['sw.js', 'package.json', 'package-lock.json'].includes(name)),
    'vendor/fflate.js',
  ];
  for (const name of needed) assert.ok(listed.includes(name), `falta ${name} en ASSETS de sw.js`);
  const manifest = JSON.parse(readFileSync(join(ROOT, 'manifest.json'), 'utf8'));
  for (const icon of manifest.icons) assert.ok(listed.includes(icon.src.replace('./', '')), `falta ${icon.src} en ASSETS`);
});
