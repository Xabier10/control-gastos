import { openDatabase, loadState, replaceAll, saveTransaction, deleteTransaction, markExported } from './db.js';
import { parseWorkbook, exportWorkbook, isoWeek, DKK_PER_EUR } from './excel.js';
import { CATEGORIES, buildIndex, suggestCategory, isExpense, isIncome, categoryById } from './categories.js';
import { drawMonthly, drawCategories, drawCumulative, drawWeekly } from './charts.js';

const MESES = ['ene', 'feb', 'mar', 'abr', 'may', 'jun', 'jul', 'ago', 'sep', 'oct', 'nov', 'dic'];
const MESES_LARGOS = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre'];
const COLORS = {
  alquiler: '#0f766e', supermercado: '#0284c7', tgtg: '#7c3aed', amazon: '#d97706',
  gasolina: '#dc2626', luz: '#ca8a04', agua: '#0891b2', coche: '#64748b',
  deporte: '#16a34a', viajes: '#db2777', puntuales: '#57534e',
};
const eur = new Intl.NumberFormat('es-ES', { style: 'currency', currency: 'EUR' });
const num = new Intl.NumberFormat('es-ES', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
const entero = new Intl.NumberFormat('es-ES');

const $ = (id) => document.getElementById(id);

let db;
let txs = [];
let index = buildIndex([]);
let xlsx = null;
let info = null;
let currency = 'DKK';
let manual = false;
let editingId = null;
let suppress = false;
let tab = 'anadir';

function todayISO() {
  const d = new Date();
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
}

function money(value) {
  return eur.format(value || 0);
}

function parseAmount(raw) {
  const text = String(raw || '').trim().replace(/\s/g, '');
  if (!text) return NaN;
  let normalized = text;
  if (text.includes(',') && text.includes('.')) normalized = text.replace(/\./g, '').replace(',', '.');
  else if (text.includes(',')) normalized = text.replace(',', '.');
  return Number(normalized);
}

function round4(value) {
  return Math.round((value + Number.EPSILON) * 10000) / 10000;
}

function showError(message) {
  const el = $('error');
  if (!message) {
    el.classList.add('hidden');
    el.textContent = '';
    return;
  }
  el.textContent = message;
  el.classList.remove('hidden');
}

function setStatus(message) {
  $('estado').textContent = message || '';
}

function expenseCategories() {
  return CATEGORIES.filter((cat) => cat.kind === 'expense');
}

function fillCategorySelect() {
  const select = $('categoria');
  select.replaceChildren();
  for (const group of [['Gastos', 'expense'], ['Ingresos', 'income'], ['Otros', 'excluded']]) {
    const optgroup = document.createElement('optgroup');
    optgroup.label = group[0];
    for (const cat of CATEGORIES.filter((item) => item.kind === group[1])) {
      const option = document.createElement('option');
      option.value = cat.id;
      option.textContent = cat.name;
      optgroup.appendChild(option);
    }
    select.appendChild(optgroup);
  }
}

function applySuggestion() {
  if (manual) return;
  suppress = true;
  $('categoria').value = suggestCategory($('concepto').value, index);
  suppress = false;
  updatePreview();
}

function updatePreview() {
  const amount = parseAmount($('importe').value);
  if (!Number.isFinite(amount)) {
    $('preview').textContent = currency === 'DKK' ? 'DKK se convierte a € dividiendo entre 7,433.' : '';
    return;
  }
  const euros = currency === 'DKK' ? amount / DKK_PER_EUR : amount;
  $('preview').textContent = currency === 'DKK'
    ? `${num.format(amount)} kr ≈ ${money(euros)}`
    : money(euros);
}

function setCurrency(next) {
  currency = next;
  $('moneda-dkk').setAttribute('aria-pressed', String(next === 'DKK'));
  $('moneda-eur').setAttribute('aria-pressed', String(next === 'EUR'));
  updatePreview();
}

function resetForm() {
  editingId = null;
  manual = false;
  $('form').reset();
  $('fecha').value = todayISO();
  setCurrency('DKK');
  $('guardar').textContent = 'Guardar';
  $('cancelar').classList.add('hidden');
  applySuggestion();
}

function yearsOf(mode) {
  const years = new Set();
  for (const tx of txs) {
    if (mode === 'iso') years.add(isoWeek(tx.date).year);
    else years.add(Number(tx.date.slice(0, 4)));
  }
  return [...years].sort((a, b) => b - a);
}

function fillYearSelect(select, years, current) {
  const previous = current || select.value;
  select.replaceChildren();
  for (const year of years) {
    const option = document.createElement('option');
    option.value = String(year);
    option.textContent = String(year);
    select.appendChild(option);
  }
  if (previous && years.map(String).includes(String(previous))) select.value = String(previous);
  else if (years.length) select.value = String(years[0]);
}

function totals(list) {
  let spent = 0;
  let income = 0;
  const byCat = {};
  for (const tx of list) {
    if (isExpense(tx.category)) {
      spent += tx.amountEur;
      byCat[tx.category] = (byCat[tx.category] || 0) + tx.amountEur;
    } else if (isIncome(tx.category)) income += tx.amountEur;
  }
  const net = income - spent;
  return { spent, income, net, byCat, rate: income > 0 ? net / income : null };
}

function renderRecent() {
  const apps = txs.filter((tx) => tx.origin === 'app').sort((a, b) => (b.createdAt || 0) - (a.createdAt || 0)).slice(0, 40);
  const pending = txs.filter((tx) => tx.origin === 'app' && !tx.exported).length;
  $('pendientes').textContent = pending ? `${pendiente(pending)} sin exportar` : (apps.length ? 'Todo exportado' : '');
  const box = $('recientes');
  box.replaceChildren();
  if (!apps.length) {
    const p = document.createElement('p');
    p.className = 'muted';
    p.textContent = 'Todavía no has añadido ningún movimiento en la app.';
    box.appendChild(p);
    return;
  }
  for (const tx of apps) {
    const row = document.createElement('article');
    row.className = 'entry';
    const text = document.createElement('div');
    const cat = categoryById(tx.category);
    text.innerHTML = `<strong></strong><div class="muted"></div>`;
    text.querySelector('strong').textContent = tx.concept;
    const original = tx.currency === 'DKK' ? `${num.format(tx.amountInput)} kr · ` : '';
    text.querySelector('div').textContent = `${tx.date} · ${cat?.name || tx.category} · ${original}${money(tx.amountEur)}${tx.exported ? '' : ' · pendiente'}`;
    const btns = document.createElement('div');
    btns.className = 'btns';
    const edit = document.createElement('button');
    edit.className = 'btn';
    edit.type = 'button';
    edit.textContent = 'Editar';
    edit.addEventListener('click', () => startEdit(tx));
    const remove = document.createElement('button');
    remove.className = 'btn danger';
    remove.type = 'button';
    remove.textContent = 'Borrar';
    remove.addEventListener('click', () => removeTx(tx));
    btns.append(edit, remove);
    row.append(text, btns);
    box.appendChild(row);
  }
}

function pendiente(n) {
  return `${n} ${n === 1 ? 'entrada' : 'entradas'}`;
}

function startEdit(tx) {
  editingId = tx.id;
  manual = true;
  $('fecha').value = tx.date;
  $('concepto').value = tx.concept;
  setCurrency(tx.currency === 'EUR' ? 'EUR' : 'DKK');
  $('importe').value = String(tx.amountInput).replace('.', ',');
  suppress = true;
  $('categoria').value = tx.category;
  suppress = false;
  $('guardar').textContent = 'Guardar cambios';
  $('cancelar').classList.remove('hidden');
  updatePreview();
  showTab('anadir');
  $('concepto').focus();
}

async function removeTx(tx) {
  if (!confirm('¿Eliminar este movimiento?')) return;
  await deleteTransaction(db, tx.id);
  await refresh();
}

function renderConcepts() {
  const latest = new Map();
  for (const tx of txs) {
    const prev = latest.get(tx.concept);
    if (!prev || tx.date > prev) latest.set(tx.concept, tx.date);
  }
  const list = [...latest.entries()].sort((a, b) => b[1].localeCompare(a[1]) || a[0].localeCompare(b[0], 'es')).slice(0, 400);
  const datalist = $('conceptos');
  datalist.replaceChildren();
  for (const [concept] of list) {
    const option = document.createElement('option');
    option.value = concept;
    datalist.appendChild(option);
  }
}

function renderWeeks() {
  const years = yearsOf('iso');
  fillYearSelect($('anio-semanas'), years);
  const year = Number($('anio-semanas').value);
  const buckets = new Map();
  for (const tx of txs) {
    const iso = isoWeek(tx.date);
    if (iso.year !== year) continue;
    const key = `${iso.year}-${String(iso.week).padStart(2, '0')}`;
    if (!buckets.has(key)) buckets.set(key, { ...iso, items: [] });
    buckets.get(key).items.push(tx);
  }
  const weeks = [...buckets.values()].sort((a, b) => b.week - a.week);
  const all = totals(weeks.flatMap((week) => week.items));
  const box = $('resumen-semanas');
  const avg = weeks.length ? all.spent / weeks.length : 0;
  box.innerHTML = `
    <div><span class="muted">Gastado</span><b>${money(all.spent)}</b></div>
    <div><span class="muted">Media semanal</span><b>${money(avg)}</b></div>
    <div><span class="muted">Ingresos</span><b>${money(all.income)}</b></div>
    <div><span class="muted">Neto</span><b class="${all.net >= 0 ? 'good' : 'bad'}">${money(all.net)}</b></div>`;
  const list = $('lista-semanas');
  list.replaceChildren();
  for (const week of weeks) {
    const sum = totals(week.items);
    const card = document.createElement('article');
    card.className = 'card week';
    const sameMonth = week.monday.slice(0, 7) === week.sunday.slice(0, 7);
    const range = sameMonth
      ? `${Number(week.monday.slice(8))}–${Number(week.sunday.slice(8))} ${MESES[Number(week.monday.slice(5, 7)) - 1]}`
      : `${Number(week.monday.slice(8))} ${MESES[Number(week.monday.slice(5, 7)) - 1]} – ${Number(week.sunday.slice(8))} ${MESES[Number(week.sunday.slice(5, 7)) - 1]}`;
    card.innerHTML = `<header><strong>Semana ${week.week}</strong><span class="muted">${range}</span></header>
      <div class="nums"><div><span>Gastado</span>${money(sum.spent)}</div><div><span>Ingresos</span>${money(sum.income)}</div><div><span>Neto</span>${money(sum.net)}</div></div>`;
    const details = document.createElement('details');
    const summary = document.createElement('summary');
    summary.textContent = 'Ver categorías';
    const ul = document.createElement('ul');
    ul.className = 'cats';
    for (const cat of expenseCategories()) {
      const value = sum.byCat[cat.id] || 0;
      if (!value) continue;
      const li = document.createElement('li');
      li.innerHTML = `<span></span><span></span>`;
      li.firstChild.textContent = cat.name;
      li.lastChild.textContent = money(value);
      ul.appendChild(li);
    }
    if (!ul.childElementCount) {
      const li = document.createElement('li');
      li.textContent = 'Sin gasto';
      ul.appendChild(li);
    }
    details.append(summary, ul);
    card.appendChild(details);
    list.appendChild(card);
  }
  if (!weeks.length) {
    const p = document.createElement('p');
    p.className = 'muted';
    p.textContent = 'No hay semanas en ese año.';
    list.appendChild(p);
  }
}

function renderMonths() {
  const years = yearsOf('cal');
  fillYearSelect($('anio-meses'), years);
  const year = Number($('anio-meses').value);
  const months = [];
  for (let month = 1; month <= 12; month++) {
    const items = txs.filter((tx) => Number(tx.date.slice(0, 4)) === year && Number(tx.date.slice(5, 7)) === month);
    months.push({ month, ...totals(items), salary: items.filter((tx) => tx.category === 'salary').reduce((s, tx) => s + tx.amountEur, 0), otros: items.filter((tx) => tx.category === 'otros').reduce((s, tx) => s + tx.amountEur, 0) });
  }
  const yearItems = txs.filter((tx) => Number(tx.date.slice(0, 4)) === year);
  const yearSum = totals(yearItems);
  $('resumen-meses').innerHTML = `
    <div><span class="muted">Gastado</span><b>${money(yearSum.spent)}</b></div>
    <div><span class="muted">Media mensual</span><b>${money(yearSum.spent / 12)}</b></div>
    <div><span class="muted">Ingresos</span><b>${money(yearSum.income)}</b></div>
    <div><span class="muted">Ahorro</span><b>${yearSum.rate == null ? '—' : new Intl.NumberFormat('es-ES', { style: 'percent', maximumFractionDigits: 1 }).format(yearSum.rate)}</b></div>`;
  const cats = expenseCategories();
  const table = $('tabla-meses');
  const head = ['Mes', ...cats.map((cat) => cat.short), 'Total', 'Salary', 'Otros', 'Ingresos', 'Neto', 'Ahorro'];
  const html = [`<thead><tr>${head.map((label) => `<th>${label}</th>`).join('')}</tr></thead><tbody>`];
  const acc = { byCat: {}, spent: 0, salary: 0, otros: 0, income: 0, net: 0 };
  for (const row of months) {
    acc.spent += row.spent;
    acc.salary += row.salary;
    acc.otros += row.otros;
    acc.income += row.income;
    acc.net += row.net;
    html.push(`<tr><td>${MESES_LARGOS[row.month - 1]}</td>${cats.map((cat) => {
      acc.byCat[cat.id] = (acc.byCat[cat.id] || 0) + (row.byCat[cat.id] || 0);
      return `<td>${num.format(row.byCat[cat.id] || 0)}</td>`;
    }).join('')}<td>${num.format(row.spent)}</td><td>${num.format(row.salary)}</td><td>${num.format(row.otros)}</td><td>${num.format(row.income)}</td><td>${num.format(row.net)}</td><td>${row.rate == null ? '—' : new Intl.NumberFormat('es-ES', { style: 'percent', maximumFractionDigits: 1 }).format(row.rate)}</td></tr>`);
  }
  const avgRate = acc.income > 0 ? acc.net / acc.income : null;
  html.push(`<tr class="total"><td>Total</td>${cats.map((cat) => `<td>${num.format(acc.byCat[cat.id] || 0)}</td>`).join('')}<td>${num.format(acc.spent)}</td><td>${num.format(acc.salary)}</td><td>${num.format(acc.otros)}</td><td>${num.format(acc.income)}</td><td>${num.format(acc.net)}</td><td>${avgRate == null ? '—' : new Intl.NumberFormat('es-ES', { style: 'percent', maximumFractionDigits: 1 }).format(avgRate)}</td></tr>`);
  html.push(`<tr class="total"><td>Media</td>${cats.map((cat) => `<td>${num.format((acc.byCat[cat.id] || 0) / 12)}</td>`).join('')}<td>${num.format(acc.spent / 12)}</td><td>${num.format(acc.salary / 12)}</td><td>${num.format(acc.otros / 12)}</td><td>${num.format(acc.income / 12)}</td><td>${num.format(acc.net / 12)}</td><td></td></tr>`);
  html.push('</tbody>');
  table.innerHTML = html.join('');
}

function monthKey(date) {
  return date.slice(0, 7);
}

function shiftMonth(key, delta) {
  const [y, m] = key.split('-').map(Number);
  const d = new Date(Date.UTC(y, m - 1 + delta, 1));
  return `${d.getUTCFullYear()}-${String(d.getUTCMonth() + 1).padStart(2, '0')}`;
}

function labelMonth(key) {
  const [y, m] = key.split('-').map(Number);
  return `${MESES[m - 1]} ${String(y).slice(2)}`;
}

function renderCharts() {
  if (!txs.length) return;
  try {
    renderChartsNow();
  } catch (error) {
    showError(error && error.message ? error.message : String(error));
  }
}

function renderChartsNow() {
  const keys = txs.map((tx) => monthKey(tx.date)).sort();
  const end = keys[keys.length - 1];
  const months = [];
  for (let i = 23; i >= 0; i--) months.push(shiftMonth(end, -i));
  const byMonth = new Map(months.map((key) => [key, []]));
  for (const tx of txs) if (byMonth.has(monthKey(tx.date))) byMonth.get(monthKey(tx.date)).push(tx);
  drawMonthly($('chart-mensual'), months.map((key) => {
    const sum = totals(byMonth.get(key));
    return { label: labelMonth(key), expense: Math.max(sum.spent, 0), income: Math.max(sum.income, 0), net: sum.net };
  }));

  const years = yearsOf('cal');
  fillYearSelect($('anio-categoria'), years);
  const year = Number($('anio-categoria').value);
  const yearSum = totals(txs.filter((tx) => Number(tx.date.slice(0, 4)) === year));
  drawCategories($('chart-categoria'), expenseCategories().map((cat) => ({
    label: cat.short,
    value: yearSum.byCat[cat.id] || 0,
    color: COLORS[cat.id] || '#0f766e',
    text: money(yearSum.byCat[cat.id] || 0),
  })).sort((a, b) => b.value - a.value));

  const first = keys[0];
  const allMonths = [];
  for (let key = first; key <= end; key = shiftMonth(key, 1)) allMonths.push(key);
  const grouped = new Map(allMonths.map((key) => [key, []]));
  for (const tx of txs) grouped.get(monthKey(tx.date))?.push(tx);
  let running = 0;
  const cumulative = allMonths.map((key) => {
    running += totals(grouped.get(key)).net;
    return { label: labelMonth(key), value: running };
  });
  drawCumulative($('chart-acumulado'), cumulative);

  const weekMap = new Map();
  for (const tx of txs) {
    const iso = isoWeek(tx.date);
    const key = `${iso.year}-${String(iso.week).padStart(2, '0')}`;
    if (!weekMap.has(key)) weekMap.set(key, { key, ...iso, items: [] });
    weekMap.get(key).items.push(tx);
  }
  const ordered = [...weekMap.values()].sort((a, b) => a.key.localeCompare(b.key));
  const last = ordered.slice(-26);
  const spent = last.map((week) => Math.max(totals(week.items).spent, 0));
  const avg = spent.reduce((s, n) => s + n, 0) / (spent.length || 1);
  drawWeekly($('chart-semanal'), last.map((week, i) => ({ label: `S${week.week}`, value: spent[i], avg })));
}

function renderShell() {
  const ready = Boolean(xlsx && txs.length);
  $('vacio').classList.toggle('hidden', ready);
  $('app').classList.toggle('hidden', !ready);
  $('tabs').classList.toggle('hidden', !ready);
  $('exportar').classList.toggle('hidden', !ready);
  $('resumen').textContent = ready ? `${entero.format(txs.length)} movimientos` : 'En este iPhone';
  if (!ready) return;
  renderConcepts();
  renderRecent();
  if (tab === 'semanas') renderWeeks();
  if (tab === 'meses') renderMonths();
  if (tab === 'graficos') requestAnimationFrame(renderCharts);
}

function showTab(next) {
  tab = next;
  for (const name of ['anadir', 'semanas', 'meses', 'graficos']) {
    $('panel-' + name).classList.toggle('hidden', name !== next);
    $('tab-' + name).setAttribute('aria-selected', String(name === next));
  }
  if (next === 'semanas') renderWeeks();
  if (next === 'meses') renderMonths();
  if (next === 'graficos') renderCharts();
  window.scrollTo(0, 0);
}

async function refresh() {
  const state = await loadState(db);
  txs = state.txs || [];
  xlsx = state.xlsx || null;
  info = state.info || null;
  index = buildIndex(txs);
  renderShell();
}

async function importFile(file, replacing) {
  if (!file) return;
  if (replacing && txs.length && !confirm('Se sustituirán todos los datos de este dispositivo, incluidas las entradas que aún no hayas exportado. ¿Continuar?')) return;
  showError('');
  setStatus('Importando…');
  await new Promise((resolve) => setTimeout(resolve, 30));
  try {
    const buffer = await file.arrayBuffer();
    const parsed = parseWorkbook(buffer);
    if (!parsed.transactions.length) throw new Error('No hay movimientos en la hoja Registro.');
    await replaceAll(db, parsed.transactions, buffer, { name: file.name, at: Date.now(), count: parsed.transactions.length });
    setStatus('');
    await refresh();
    showTab('anadir');
  } catch (error) {
    setStatus('');
    showError(error.message || 'No se ha podido leer el Excel.');
  }
}

async function onSubmit(event) {
  event.preventDefault();
  showError('');
  const date = $('fecha').value;
  const concept = $('concepto').value.trim().replace(/\s+/g, ' ');
  const amountInput = parseAmount($('importe').value);
  const category = $('categoria').value;
  if (!date || !concept || !Number.isFinite(amountInput) || amountInput === 0) {
    showError('Revisa la fecha, el concepto y un importe distinto de cero.');
    return;
  }
  const row = {
    date,
    concept,
    amountInput,
    currency,
    amountEur: round4(currency === 'DKK' ? amountInput / DKK_PER_EUR : amountInput),
    category,
    origin: 'app',
    exported: false,
    createdAt: Date.now(),
    updatedAt: Date.now(),
  };
  if (editingId != null) {
    const previous = txs.find((tx) => tx.id === editingId);
    row.id = editingId;
    row.createdAt = previous?.createdAt || row.createdAt;
  }
  await saveTransaction(db, row);
  resetForm();
  await refresh();
}

function filename() {
  return `Gastos_${todayISO()}.xlsx`;
}

async function exportFile() {
  if (!xlsx) return;
  showError('');
  setStatus('Preparando Excel…');
  await new Promise((resolve) => setTimeout(resolve, 30));
  try {
    const apps = txs.filter((tx) => tx.origin === 'app');
    const bytes = exportWorkbook(xlsx, apps);
    const blob = new Blob([bytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const name = filename();
    const file = new File([blob], name, { type: blob.type });
    let shared = false;
    if (navigator.canShare && navigator.canShare({ files: [file] })) {
      try {
        await navigator.share({ files: [file], title: name });
        shared = true;
      } catch (error) {
        if (error && error.name === 'AbortError') {
          setStatus('');
          return;
        }
      }
    }
    if (!shared) {
      const a = document.createElement('a');
      const url = URL.createObjectURL(blob);
      a.href = url;
      a.download = name;
      document.body.appendChild(a);
      a.click();
      a.remove();
      setTimeout(() => URL.revokeObjectURL(url), 4000);
    }
    await markExported(db, apps.map((tx) => tx.id));
    setStatus('Excel listo. Guárdalo en iCloud Drive.');
    await refresh();
  } catch (error) {
    setStatus('');
    showError(error.message || 'No se ha podido exportar.');
  }
}

function bind() {
  fillCategorySelect();
  $('fecha').value = todayISO();
  applySuggestion();
  $('concepto').addEventListener('input', () => {
    manual = false;
    applySuggestion();
  });
  $('importe').addEventListener('input', updatePreview);
  $('categoria').addEventListener('change', () => {
    if (!suppress) manual = true;
  });
  $('moneda-dkk').addEventListener('click', () => setCurrency('DKK'));
  $('moneda-eur').addEventListener('click', () => setCurrency('EUR'));
  $('form').addEventListener('submit', onSubmit);
  $('cancelar').addEventListener('click', resetForm);
  $('archivo').addEventListener('change', (event) => importFile(event.target.files[0], false).finally(() => { event.target.value = ''; }));
  $('reimportar').addEventListener('change', (event) => importFile(event.target.files[0], true).finally(() => { event.target.value = ''; }));
  $('exportar').addEventListener('click', exportFile);
  for (const name of ['anadir', 'semanas', 'meses', 'graficos']) {
    $('tab-' + name).addEventListener('click', () => showTab(name));
  }
  $('anio-semanas').addEventListener('change', renderWeeks);
  $('anio-meses').addEventListener('change', renderMonths);
  $('anio-categoria').addEventListener('change', renderCharts);
}

async function main() {
  bind();
  try {
    db = await openDatabase();
    await refresh();
  } catch (error) {
    showError('Este navegador no permite guardar los datos en el dispositivo.');
  }
  if ('serviceWorker' in navigator) {
    navigator.serviceWorker.register('./sw.js').catch(() => {});
  }
}

main();
