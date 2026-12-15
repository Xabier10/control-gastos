const SVG = 'http://www.w3.org/2000/svg';

function node(name, attrs, text) {
  const el = document.createElementNS(SVG, name);
  for (const [key, value] of Object.entries(attrs || {})) el.setAttribute(key, String(value));
  if (text != null) el.textContent = text;
  return el;
}

function moneyAxis(value) {
  const abs = Math.abs(value);
  const digits = abs >= 1000 ? 0 : abs >= 100 ? 0 : 0;
  return new Intl.NumberFormat('es-ES', { maximumFractionDigits: digits }).format(Math.round(value));
}

function mount(container) {
  container.replaceChildren();
  const svg = node('svg', { class: 'chart', viewBox: '0 0 360 220', width: '360', height: '220', role: 'img' });
  container.appendChild(svg);
  return svg;
}

function empty(container, message) {
  container.replaceChildren();
  const p = document.createElement('p');
  p.className = 'muted';
  p.textContent = message;
  container.appendChild(p);
}

export function drawMonthly(container, rows) {
  if (!rows.length) return empty(container, 'Sin datos.');
  const svg = mount(container);
  const w = 360;
  const h = 220;
  const pad = { l: 42, r: 8, t: 16, b: 28 };
  const innerW = w - pad.l - pad.r;
  const innerH = h - pad.t - pad.b;
  const max = Math.max(1, ...rows.flatMap((row) => [row.expense, row.income, row.net]));
  const min = Math.min(0, ...rows.map((row) => row.net));
  const span = max - min || 1;
  const y = (value) => pad.t + (1 - (value - min) / span) * innerH;
  const zero = y(0);
  svg.appendChild(node('line', { class: 'grid', x1: pad.l, x2: w - pad.r, y1: zero, y2: zero }));
  for (const tick of [min, 0, max]) {
    const yy = y(tick);
    svg.appendChild(node('line', { class: 'grid', x1: pad.l, x2: w - pad.r, y1: yy, y2: yy }));
    svg.appendChild(node('text', { x: pad.l - 4, y: yy + 3, 'text-anchor': 'end' }, moneyAxis(tick)));
  }
  const slot = innerW / rows.length;
  const bar = Math.max(2, slot * 0.28);
  const net = [];
  rows.forEach((row, i) => {
    const cx = pad.l + slot * i + slot / 2;
    const eh = Math.max(0, zero - y(row.expense));
    const ih = Math.max(0, zero - y(row.income));
    svg.appendChild(node('rect', { x: cx - bar - 1, y: y(Math.max(row.expense, 0)), width: bar, height: eh, class: 'bar-expense' }));
    svg.appendChild(node('rect', { x: cx + 1, y: y(Math.max(row.income, 0)), width: bar, height: ih, class: 'bar-income' }));
    net.push([cx, y(row.net)]);
    if (i % Math.ceil(rows.length / 6) === 0) {
      svg.appendChild(node('text', { x: cx, y: h - 8, 'text-anchor': 'middle' }, row.label));
    }
  });
  const path = net.map((p, i) => `${i ? 'L' : 'M'}${p[0].toFixed(1)},${p[1].toFixed(1)}`).join(' ');
  svg.appendChild(node('path', { d: path, class: 'line-net' }));
  svg.setAttribute('aria-label', 'Barras de gasto e ingresos y línea de neto de los últimos 24 meses');
}

export function drawCategories(container, rows) {
  const data = rows.filter((row) => row.value > 0.004);
  if (!data.length) return empty(container, 'Sin gasto en ese año.');
  container.replaceChildren();
  const rowH = 28;
  const h = 16 + data.length * rowH;
  const svg = node('svg', { class: 'chart', viewBox: `0 0 360 ${h}`, width: '360', height: String(h), role: 'img' });
  const max = Math.max(...data.map((row) => row.value));
  data.forEach((row, i) => {
    const y = 8 + i * rowH;
    svg.appendChild(node('text', { x: 0, y: y + 16 }, row.label));
    const width = Math.max(2, (row.value / max) * 168);
    svg.appendChild(node('rect', { x: 92, y: y + 4, width, height: 14, rx: 4, fill: row.color }));
    svg.appendChild(node('text', { x: 96 + width, y: y + 16 }, row.text));
  });
  svg.setAttribute('aria-label', 'Gasto por categoría');
  container.appendChild(svg);
}

export function drawCumulative(container, rows) {
  if (rows.length < 2) return empty(container, 'Hace falta más historial.');
  const svg = mount(container);
  const w = 360;
  const h = 220;
  const pad = { l: 46, r: 8, t: 16, b: 28 };
  const min = Math.min(0, ...rows.map((row) => row.value));
  const max = Math.max(1, ...rows.map((row) => row.value));
  const span = max - min || 1;
  const x = (i) => pad.l + (i / (rows.length - 1)) * (w - pad.l - pad.r);
  const y = (value) => pad.t + (1 - (value - min) / span) * (h - pad.t - pad.b);
  const zero = y(0);
  svg.appendChild(node('line', { class: 'grid', x1: pad.l, x2: w - pad.r, y1: zero, y2: zero }));
  svg.appendChild(node('text', { x: pad.l - 4, y: y(max) + 4, 'text-anchor': 'end' }, moneyAxis(max)));
  svg.appendChild(node('text', { x: pad.l - 4, y: y(min) + 4, 'text-anchor': 'end' }, moneyAxis(min)));
  const line = rows.map((row, i) => `${i ? 'L' : 'M'}${x(i).toFixed(1)},${y(row.value).toFixed(1)}`).join(' ');
  const area = `${line} L${x(rows.length - 1).toFixed(1)},${zero.toFixed(1)} L${x(0).toFixed(1)},${zero.toFixed(1)} Z`;
  svg.appendChild(node('path', { d: area, class: 'area-save' }));
  svg.appendChild(node('path', { d: line, class: 'line-save' }));
  svg.appendChild(node('text', { x: x(0), y: h - 8 }, rows[0].label));
  svg.appendChild(node('text', { x: x(rows.length - 1), y: h - 8, 'text-anchor': 'end' }, rows[rows.length - 1].label));
  svg.setAttribute('aria-label', 'Ahorro acumulado');
}

export function drawWeekly(container, rows) {
  if (!rows.length) return empty(container, 'Sin semanas.');
  const svg = mount(container);
  const w = 360;
  const h = 220;
  const pad = { l: 42, r: 8, t: 16, b: 28 };
  const max = Math.max(1, ...rows.map((row) => row.value), rows[0].avg || 0);
  const innerW = w - pad.l - pad.r;
  const innerH = h - pad.t - pad.b;
  const slot = innerW / rows.length;
  const y = (value) => pad.t + innerH - (value / max) * innerH;
  svg.appendChild(node('line', { class: 'grid', x1: pad.l, x2: w - pad.r, y1: y(rows[0].avg), y2: y(rows[0].avg), 'stroke-dasharray': '4 3' }));
  svg.appendChild(node('text', { x: w - pad.r, y: Math.max(12, y(rows[0].avg) - 4), 'text-anchor': 'end' }, 'Media'));
  rows.forEach((row, i) => {
    const bh = (row.value / max) * innerH;
    const x = pad.l + slot * i + slot * 0.2;
    svg.appendChild(node('rect', { x, y: y(row.value), width: slot * 0.6, height: Math.max(bh, 0), class: 'bar-expense' }));
    if (i % Math.ceil(rows.length / 5) === 0) {
      svg.appendChild(node('text', { x: x, y: h - 8 }, row.label));
    }
  });
  svg.setAttribute('aria-label', 'Gasto semanal de las últimas 26 semanas y su media');
}
