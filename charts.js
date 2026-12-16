const SVG = 'http://www.w3.org/2000/svg';
const H = 220;

function node(name, attrs, text) {
  const el = document.createElementNS(SVG, name);
  for (const [key, value] of Object.entries(attrs || {})) el.setAttribute(key, String(value));
  if (text != null) el.textContent = text;
  return el;
}

const axisFormat = new Intl.NumberFormat('es-ES', { maximumFractionDigits: 0 });
function moneyAxis(value) {
  return axisFormat.format(Math.round(value));
}

function widthOf(container) {
  return Math.max(300, Math.round(container.clientWidth || 360));
}

function mount(container, height = H) {
  container.replaceChildren();
  container.classList.add('chart-box');
  const w = widthOf(container);
  const svg = node('svg', { class: 'chart', viewBox: `0 0 ${w} ${height}`, width: w, height, role: 'img' });
  container.appendChild(svg);
  return { svg, w };
}

function empty(container, message) {
  container.replaceChildren();
  const p = document.createElement('p');
  p.className = 'muted';
  p.textContent = message;
  container.appendChild(p);
}

/**
 * Zonas táctiles: al tocar una se resalta y aparece una etiqueta con sus valores.
 * items: [{ x, y, width, height, lines: [texto...], onPick? }]
 */
function interactive(container, svg, w, items) {
  const tip = document.createElement('div');
  tip.className = 'tip hidden';
  tip.setAttribute('role', 'status');
  container.appendChild(tip);
  const highlight = node('rect', { class: 'hl', x: 0, y: 0, width: 0, height: 0, rx: 4 });
  svg.insertBefore(highlight, svg.firstChild);
  let active = -1;
  const hide = () => {
    active = -1;
    tip.classList.add('hidden');
    highlight.setAttribute('width', 0);
  };
  items.forEach((item, i) => {
    const hit = node('rect', { class: 'hit', x: item.x, y: item.y, width: Math.max(item.width, 1), height: item.height });
    hit.addEventListener('click', (event) => {
      event.stopPropagation();
      if (active === i && item.onPick) {
        item.onPick();
        return;
      }
      active = i;
      for (const key of ['x', 'y', 'width', 'height']) highlight.setAttribute(key, item[key]);
      tip.replaceChildren();
      item.lines.forEach((line, n) => {
        const el = document.createElement(n ? 'div' : 'strong');
        el.textContent = line;
        tip.appendChild(el);
      });
      if (item.onPick) {
        const more = document.createElement('div');
        more.className = 'tip-more';
        more.textContent = 'Toca otra vez para ver los movimientos';
        tip.appendChild(more);
      }
      tip.classList.remove('hidden');
      const center = ((item.x + item.width / 2) / w) * 100;
      tip.style.left = `${Math.min(80, Math.max(20, center))}%`;
      // El SVG se dibuja a escala 1:1 con su caja, así que las coordenadas valen como píxeles.
      tip.style.top = `${item.height < 60 ? item.y + item.height + 2 : item.y}px`;
    });
    svg.appendChild(hit);
  });
  svg.addEventListener('click', hide);
  tip.addEventListener('click', hide);
}

/** rows: [{ label, full, expense, income, net, lines }] */
export function drawMonthly(container, rows, opts = {}) {
  if (!rows.length) return empty(container, 'Sin datos.');
  const { svg, w } = mount(container);
  const pad = { l: 44, r: 8, t: 16, b: 28 };
  const innerW = w - pad.l - pad.r;
  const innerH = H - pad.t - pad.b;
  const max = Math.max(1, ...rows.flatMap((row) => [row.expense, row.income, row.net]));
  const min = Math.min(0, ...rows.map((row) => row.net));
  const span = max - min || 1;
  const y = (value) => pad.t + (1 - (value - min) / span) * innerH;
  const zero = y(0);
  for (const tick of new Set([min, 0, max / 2, max])) {
    const yy = y(tick);
    svg.appendChild(node('line', { class: 'grid', x1: pad.l, x2: w - pad.r, y1: yy, y2: yy }));
    svg.appendChild(node('text', { x: pad.l - 4, y: yy + 3, 'text-anchor': 'end' }, moneyAxis(tick)));
  }
  const slot = innerW / rows.length;
  const bar = Math.max(2, slot * 0.3);
  const labelEvery = Math.ceil(rows.length / Math.max(4, Math.floor(innerW / 52)));
  const net = [];
  const hits = [];
  rows.forEach((row, i) => {
    const cx = pad.l + slot * i + slot / 2;
    svg.appendChild(node('rect', { x: cx - bar - 1, y: y(Math.max(row.expense, 0)), width: bar, height: Math.max(0, zero - y(row.expense)), class: 'bar-expense' }));
    svg.appendChild(node('rect', { x: cx + 1, y: y(Math.max(row.income, 0)), width: bar, height: Math.max(0, zero - y(row.income)), class: 'bar-income' }));
    net.push([cx, y(row.net)]);
    if (i % labelEvery === 0) svg.appendChild(node('text', { x: cx, y: H - 8, 'text-anchor': 'middle' }, row.label));
    hits.push({ x: pad.l + slot * i, y: pad.t, width: slot, height: innerH, lines: row.lines, onPick: opts.onPick && (() => opts.onPick(row)) });
  });
  const path = net.map((p, i) => `${i ? 'L' : 'M'}${p[0].toFixed(1)},${p[1].toFixed(1)}`).join(' ');
  svg.appendChild(node('path', { d: path, class: 'line-net' }));
  for (const [cx, cy] of net) svg.appendChild(node('circle', { cx, cy, r: 2, class: 'dot-net' }));
  interactive(container, svg, w, hits);
  svg.setAttribute('aria-label', `Barras de gasto e ingresos y línea de neto de los últimos ${rows.length} meses`);
}

/** rows: [{ label, value, color, text, lines, id }] */
export function drawCategories(container, rows, opts = {}) {
  const data = rows.filter((row) => row.value > 0.004);
  if (!data.length) return empty(container, 'Sin gasto en ese año.');
  const rowH = 28;
  const { svg, w } = mount(container, 16 + data.length * rowH);
  const max = Math.max(...data.map((row) => row.value));
  const labelW = 84;
  const valueW = 92;
  const barMax = Math.max(60, w - labelW - valueW - 8);
  const hits = [];
  data.forEach((row, i) => {
    const y = 8 + i * rowH;
    svg.appendChild(node('text', { x: 0, y: y + 16 }, row.label));
    const width = Math.max(2, (row.value / max) * barMax);
    svg.appendChild(node('rect', { x: labelW, y: y + 4, width, height: 14, rx: 4, fill: row.color }));
    svg.appendChild(node('text', { x: labelW + width + 4, y: y + 16 }, row.text));
    hits.push({ x: 0, y, width: w, height: rowH, lines: row.lines, onPick: opts.onPick && (() => opts.onPick(row)) });
  });
  interactive(container, svg, w, hits);
  svg.setAttribute('aria-label', 'Gasto por categoría');
}

/** rows: [{ label, value, lines }] */
export function drawCumulative(container, rows) {
  if (rows.length < 2) return empty(container, 'Hace falta más historial.');
  const { svg, w } = mount(container);
  const pad = { l: 48, r: 8, t: 16, b: 28 };
  const min = Math.min(0, ...rows.map((row) => row.value));
  const max = Math.max(1, ...rows.map((row) => row.value));
  const span = max - min || 1;
  const x = (i) => pad.l + (i / (rows.length - 1)) * (w - pad.l - pad.r);
  const y = (value) => pad.t + (1 - (value - min) / span) * (H - pad.t - pad.b);
  const zero = y(0);
  svg.appendChild(node('line', { class: 'grid', x1: pad.l, x2: w - pad.r, y1: zero, y2: zero }));
  svg.appendChild(node('text', { x: pad.l - 4, y: y(max) + 4, 'text-anchor': 'end' }, moneyAxis(max)));
  if (min < 0) svg.appendChild(node('text', { x: pad.l - 4, y: y(min) + 4, 'text-anchor': 'end' }, moneyAxis(min)));
  svg.appendChild(node('text', { x: pad.l - 4, y: zero + 4, 'text-anchor': 'end' }, '0'));
  const line = rows.map((row, i) => `${i ? 'L' : 'M'}${x(i).toFixed(1)},${y(row.value).toFixed(1)}`).join(' ');
  const area = `${line} L${x(rows.length - 1).toFixed(1)},${zero.toFixed(1)} L${x(0).toFixed(1)},${zero.toFixed(1)} Z`;
  svg.appendChild(node('path', { d: area, class: 'area-save' }));
  svg.appendChild(node('path', { d: line, class: 'line-save' }));
  svg.appendChild(node('text', { x: x(0), y: H - 8 }, rows[0].label));
  svg.appendChild(node('text', { x: x(rows.length - 1), y: H - 8, 'text-anchor': 'end' }, rows[rows.length - 1].label));
  const step = (w - pad.l - pad.r) / (rows.length - 1);
  interactive(container, svg, w, rows.map((row, i) => ({
    x: x(i) - step / 2, y: pad.t, width: step, height: H - pad.t - pad.b, lines: row.lines,
  })));
  svg.setAttribute('aria-label', 'Ahorro acumulado');
}

/** rows: [{ label, value, avg, lines }] */
export function drawWeekly(container, rows, opts = {}) {
  if (!rows.length) return empty(container, 'Sin semanas.');
  const { svg, w } = mount(container);
  const pad = { l: 44, r: 8, t: 16, b: 28 };
  const avg = rows[0].avg || 0;
  const max = Math.max(1, ...rows.map((row) => row.value), avg);
  const innerW = w - pad.l - pad.r;
  const innerH = H - pad.t - pad.b;
  const slot = innerW / rows.length;
  const y = (value) => pad.t + innerH - (value / max) * innerH;
  svg.appendChild(node('text', { x: pad.l - 4, y: y(max) + 4, 'text-anchor': 'end' }, moneyAxis(max)));
  svg.appendChild(node('line', { class: 'grid', x1: pad.l, x2: w - pad.r, y1: y(0), y2: y(0) }));
  const labelEvery = Math.ceil(rows.length / Math.max(4, Math.floor(innerW / 60)));
  const hits = [];
  rows.forEach((row, i) => {
    const x = pad.l + slot * i + slot * 0.2;
    svg.appendChild(node('rect', { x, y: y(row.value), width: slot * 0.6, height: Math.max((row.value / max) * innerH, 0), class: 'bar-expense' }));
    if (i % labelEvery === 0) svg.appendChild(node('text', { x, y: H - 8 }, row.label));
    hits.push({ x: pad.l + slot * i, y: pad.t, width: slot, height: innerH, lines: row.lines, onPick: opts.onPick && (() => opts.onPick(row)) });
  });
  svg.appendChild(node('line', { class: 'avg', x1: pad.l, x2: w - pad.r, y1: y(avg), y2: y(avg) }));
  svg.appendChild(node('text', { x: w - pad.r, y: Math.max(12, y(avg) - 4), 'text-anchor': 'end' }, `Media ${moneyAxis(avg)}`));
  interactive(container, svg, w, hits);
  svg.setAttribute('aria-label', `Gasto semanal de las últimas ${rows.length} semanas y su media`);
}
