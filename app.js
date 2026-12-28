import {
  openDatabase, loadState, replaceAll, saveTransaction, deleteTransaction, markExported, saveSettings, addTransactions,
  setDeleted, assignUids,
} from './db.js';
import { parseWorkbook, exportWorkbook, isoWeek, DKK_PER_EUR } from './excel.js';
import { CATEGORIES, buildIndex, suggestCategory, categoryById } from './categories.js';
import { drawMonthly, drawCategories, drawCumulative, drawWeekly } from './charts.js';
import {
  todayISO, parseAmount, round4, totals, monthKey, shiftMonth, lastDayOfMonth, monthSpan, weeksOfYear, yearRows,
  frequentConcepts, lastAmountFor, dueRecurring, monthSummary, yearToDate, filterTransactions, pendingInfo,
} from './stats.js';
import {
  newUid, reconcileReimport, mergeData, makeDataFile, readDataFile, visibleTransactions, exportPlan, SYNC_FILENAME,
} from './sync.js';

const MESES = ['ene', 'feb', 'mar', 'abr', 'may', 'jun', 'jul', 'ago', 'sep', 'oct', 'nov', 'dic'];
const MESES_LARGOS = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre'];
const COLORS = {
  alquiler: '#0f766e', supermercado: '#0284c7', tgtg: '#7c3aed', amazon: '#d97706',
  gasolina: '#dc2626', luz: '#ca8a04', agua: '#0891b2', coche: '#64748b',
  deporte: '#16a34a', viajes: '#db2777', puntuales: '#57534e',
};
const TABS = ['anadir', 'movimientos', 'semanas', 'meses', 'anios', 'graficos'];
const XLSX_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const LOCAL_SETTINGS = ['lastBackupAt', 'syncedAt', 'quickOnLaunch'];
const QUICK_RESUME_MS = 10 * 60 * 1000;
const MOV_PAGE = 100;
const BACKUP_WARN_DAYS = 30;
const PENDING_WARN_DAYS = 7;

const eur = new Intl.NumberFormat('es-ES', { style: 'currency', currency: 'EUR' });
const num = new Intl.NumberFormat('es-ES', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
const entero = new Intl.NumberFormat('es-ES');
const percent = new Intl.NumberFormat('es-ES', { style: 'percent', maximumFractionDigits: 1 });
const signedPercent = new Intl.NumberFormat('es-ES', { style: 'percent', maximumFractionDigits: 0, signDisplay: 'exceptZero' });

const $ = (id) => document.getElementById(id);

let db;
// allTxs: todo lo guardado (incluidas las correcciones y borrados de filas del Excel).
// txs: lo que se ve y se suma.
let allTxs = [];
let txs = [];
let index = buildIndex([]);
let xlsx = null;
let info = null;
let settings = {};
let deleted = {};
let currency = 'DKK';
let manual = false;
let autoAmount = false;
let editing = null;
let quickCurrency = 'DKK';
let quickManualCategory = false;
let quickAutoAmount = false;
let hiddenAt = null;
let editCurrency = 'DKK';
let suppress = false;
let tab = 'anadir';
let movLimit = MOV_PAGE;
let persisted = null;
let toastTimer = null;

// ---------- utilidades de interfaz ----------

function money(value) {
  return eur.format(value || 0);
}

function el(tag, className, text) {
  const node = document.createElement(tag);
  if (className) node.className = className;
  if (text != null) node.textContent = text;
  return node;
}

function button(label, className, onClick) {
  const b = el('button', `btn ${className || ''}`.trim(), label);
  b.type = 'button';
  b.addEventListener('click', onClick);
  return b;
}

function metric(label, value, extra, valueClass) {
  const box = el('div');
  box.append(el('span', 'muted', label), el('b', valueClass || '', value));
  if (extra) box.append(el('small', extra.className || 'muted', extra.text));
  return box;
}

function showError(message) {
  const box = $('error');
  box.textContent = message || '';
  box.classList.toggle('hidden', !message);
}

function setStatus(message) {
  $('estado').textContent = message || '';
}

function hideToast() {
  clearTimeout(toastTimer);
  $('toast').classList.add('hidden');
}

/** Aviso abajo con botones. actions: [{ label, primary, onClick }]. ms = 0 lo deja fijo. */
function toast(message, actions = [], ms = 6000) {
  clearTimeout(toastTimer);
  $('toast-texto').textContent = message;
  const box = $('toast-acciones');
  box.replaceChildren();
  for (const action of actions) {
    box.appendChild(button(action.label, action.primary ? 'primary' : '', async () => {
      hideToast();
      await action.onClick?.();
    }));
  }
  $('toast').classList.remove('hidden');
  if (ms) toastTimer = setTimeout(hideToast, ms);
}

function daysAgo(ms) {
  const days = Math.floor((Date.now() - ms) / 86400000);
  if (days <= 0) return 'hoy';
  if (days === 1) return 'ayer';
  return `hace ${days} días`;
}

function shortDate(iso) {
  return `${Number(iso.slice(8, 10))} ${MESES[Number(iso.slice(5, 7)) - 1]}`;
}

function rangeLabel(from, to) {
  if (from.slice(0, 7) === to.slice(0, 7)) return `${Number(from.slice(8))}–${Number(to.slice(8))} ${MESES[Number(from.slice(5, 7)) - 1]}`;
  return `${shortDate(from)} – ${shortDate(to)}`;
}

function labelMonth(key) {
  const [y, m] = key.split('-').map(Number);
  return `${MESES[m - 1]} ${String(y).slice(2)}`;
}

function changeText(change, against) {
  if (change == null) return null;
  return { text: `${signedPercent.format(change)} ${against}`, className: change > 0.05 ? 'bad' : change < -0.05 ? 'good' : 'muted' };
}

function expenseCategories() {
  return CATEGORIES.filter((cat) => cat.kind === 'expense');
}

function fillCategorySelect(select, { all = false } = {}) {
  select.replaceChildren();
  if (all) {
    const option = el('option', null, 'Todas');
    option.value = '';
    select.appendChild(option);
  }
  for (const [label, kind] of [['Gastos', 'expense'], ['Ingresos', 'income'], ['Otros', 'excluded']]) {
    const group = document.createElement('optgroup');
    group.label = label;
    for (const cat of CATEGORIES.filter((item) => item.kind === kind)) {
      const option = el('option', null, cat.name);
      option.value = cat.id;
      group.appendChild(option);
    }
    select.appendChild(group);
  }
}

/** Abre la hoja de compartir con los archivos (para «Guardar en Archivos» → iCloud Drive) o los descarga. */
async function shareOrDownload(items) {
  const files = items.map(({ blob, name }) => new File([blob], name, { type: blob.type }));
  if (navigator.canShare && navigator.canShare({ files })) {
    try {
      await navigator.share({ files });
      return 'shared';
    } catch (error) {
      if (error && error.name === 'AbortError') return 'cancelled';
    }
  }
  for (const { blob, name } of items) {
    const a = document.createElement('a');
    const url = URL.createObjectURL(blob);
    a.href = url;
    a.download = name;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 4000);
  }
  return 'downloaded';
}

function dataFileBlob() {
  return new Blob([makeDataFile({ txs: allTxs, xlsx, info, settings, deleted })], { type: 'application/json' });
}

async function updateSettings(change) {
  const shared = Object.keys(change).some((key) => !LOCAL_SETTINGS.includes(key));
  settings = { ...settings, ...change, ...(shared ? { updatedAt: Date.now() } : {}) };
  await saveSettings(db, settings);
}

async function requestPersistence() {
  if (!navigator.storage) return;
  try {
    persisted = await navigator.storage.persisted?.();
    if (!persisted && navigator.storage.persist) persisted = await navigator.storage.persist();
  } catch {
    persisted = null;
  }
  if (tab === 'ajustes') renderSettings();
}

// ---------- formulario ----------

function applySuggestion() {
  if (manual) return;
  suppress = true;
  $('categoria').value = suggestCategory($('concepto').value, index);
  suppress = false;
  updatePreview();
}

function applyLastAmount() {
  if ($('importe').value && !autoAmount) return;
  const last = lastAmountFor(txs, $('concepto').value);
  if (last) {
    $('importe').value = num.format(last.amountInput).replace(/\./g, '');
    setCurrency(last.currency);
    autoAmount = true;
  } else if (autoAmount) {
    $('importe').value = '';
    autoAmount = false;
  }
  updatePreview();
}

function onConceptChange() {
  manual = false;
  applySuggestion();
  applyLastAmount();
}

function updatePreview() {
  const amount = parseAmount($('importe').value);
  if (!Number.isFinite(amount)) {
    $('preview').textContent = currency === 'DKK' ? 'DKK se convierte a € dividiendo entre 7,433.' : '';
    return;
  }
  const euros = currency === 'DKK' ? amount / DKK_PER_EUR : amount;
  const hint = autoAmount ? ' · último importe de este concepto' : '';
  $('preview').textContent = (currency === 'DKK' ? `${num.format(amount)} kr ≈ ${money(euros)}` : money(euros)) + hint;
}

function setCurrency(next) {
  currency = next;
  $('moneda-dkk').setAttribute('aria-pressed', String(next === 'DKK'));
  $('moneda-eur').setAttribute('aria-pressed', String(next === 'EUR'));
  updatePreview();
}

function resetForm() {
  manual = false;
  autoAmount = false;
  $('form').reset();
  $('fecha').value = todayISO();
  setCurrency('DKK');
  applySuggestion();
}

function renderChips() {
  const box = $('frecuentes');
  box.replaceChildren();
  for (const concept of frequentConcepts(txs)) {
    const chip = el('button', 'chip', concept);
    chip.type = 'button';
    chip.addEventListener('click', () => {
      $('concepto').value = concept;
      autoAmount = false;
      $('importe').value = '';
      onConceptChange();
      $('importe').focus();
      $('importe').select();
    });
    box.appendChild(chip);
  }
}

// ---------- añadir: gastos fijos, mes en curso, recientes ----------

function recurringRow(tpl) {
  const amountEur = round4(tpl.currency === 'DKK' ? tpl.amountInput / DKK_PER_EUR : tpl.amountInput);
  return {
    date: tpl.date,
    concept: tpl.concept,
    amountInput: tpl.amountInput,
    currency: tpl.currency,
    amountEur,
    category: tpl.category,
    origin: 'app',
    uid: newUid(),
    exported: false,
    createdAt: Date.now(),
    updatedAt: Date.now(),
  };
}

function amountLabel(item) {
  return item.currency === 'DKK' ? `${num.format(item.amountInput)} kr` : money(item.amountInput);
}

async function markRecurring(list) {
  const done = { ...(settings.recurringDone || {}) };
  for (const tpl of list) done[tpl.id] = tpl.month;
  await updateSettings({ recurringDone: done });
}

async function applyRecurring(list) {
  if (!list.length) return;
  await addTransactions(db, list.map(recurringRow));
  await markRecurring(list);
  await refresh();
  toast(list.length === 1 ? `Apuntado: ${list[0].concept}` : `Apuntados ${list.length} gastos fijos`);
}

function renderDue() {
  const due = dueRecurring(settings);
  $('fijos').classList.toggle('hidden', !due.length);
  $('fijos-todos').classList.toggle('hidden', due.length < 2);
  const box = $('fijos-lista');
  box.replaceChildren();
  for (const tpl of due) {
    const row = el('article', 'entry');
    const text = el('div');
    text.append(el('strong', null, tpl.concept), el('div', 'muted', `${shortDate(tpl.date)} · ${categoryById(tpl.category)?.name || tpl.category} · ${amountLabel(tpl)}`));
    const btns = el('div', 'btns');
    btns.append(
      button('Apuntar', 'primary', () => applyRecurring([tpl])),
      button('Omitir', '', async () => {
        await markRecurring([tpl]);
        renderDue();
      }),
    );
    row.append(text, btns);
    box.appendChild(row);
  }
}

function renderMonthCard() {
  const sum = monthSummary(txs, settings);
  const [y, m] = sum.key.split('-').map(Number);
  $('mes-titulo').textContent = `${MESES_LARGOS[m - 1][0].toUpperCase()}${MESES_LARGOS[m - 1].slice(1)} ${y}`;
  const box = $('mes-resumen');
  box.replaceChildren(
    metric('Gastado', money(sum.spent), changeText(sum.change, 'vs. media')),
    metric(`Media ${sum.avgMonths || 12} meses`, sum.avgSpent == null ? '—' : money(sum.avgSpent)),
    metric('Ingresos', money(sum.income)),
    metric('Neto', money(sum.net), null, sum.net >= 0 ? 'good' : 'bad'),
  );
  const list = $('mes-presupuestos');
  list.replaceChildren();
  if (!sum.budgets.length) {
    const hint = el('p', 'muted small');
    hint.append('Sin presupuestos. ');
    const link = el('button', 'link', 'Ponlos en Ajustes');
    link.type = 'button';
    link.addEventListener('click', () => showTab('ajustes'));
    hint.append(link);
    list.appendChild(hint);
    return;
  }
  for (const row of sum.budgets) {
    const item = el('div', 'budget');
    const state = row.ratio > 1 ? 'over' : row.ratio > row.pace + 0.1 ? 'warn' : 'ok';
    const head = el('div', 'budget-head');
    head.append(el('span', null, row.name), el('span', state === 'ok' ? 'muted' : state === 'over' ? 'bad' : 'warn', `${money(row.spent)} de ${money(row.limit)}`));
    const bar = el('div', `meter ${state}`);
    bar.setAttribute('role', 'meter');
    bar.setAttribute('aria-label', row.name);
    bar.setAttribute('aria-valuemin', '0');
    bar.setAttribute('aria-valuemax', String(row.limit));
    bar.setAttribute('aria-valuenow', String(Math.round(row.spent)));
    const fill = el('i');
    fill.style.width = `${Math.min(100, row.ratio * 100)}%`;
    const pace = el('b');
    pace.style.left = `${Math.min(100, row.pace * 100)}%`;
    pace.title = 'Lo que llevarías gastado a ritmo constante';
    bar.append(fill, pace);
    item.append(head, bar);
    list.appendChild(item);
  }
}

function editsExcelRow(tx) {
  return tx.origin === 'app' && Boolean(tx.replaces) && tx.replaces.baseAt === (info?.at ?? null);
}

function entryState(tx) {
  if (tx.origin === 'import') return ' · Excel';
  const pending = tx.exported ? '' : ' · pendiente';
  if (tx.voided) return ` · borrado del Excel${pending}`;
  if (editsExcelRow(tx)) return ` · corregido${pending}`;
  return pending;
}

function entryRow(tx) {
  const row = el('article', `entry${tx.voided ? ' voided' : ''}`);
  const text = el('div');
  const cat = categoryById(tx.category);
  const original = tx.currency === 'DKK' && tx.amountInput != null ? `${num.format(tx.amountInput)} kr · ` : '';
  text.append(el('strong', null, tx.concept), el('div', 'muted', `${tx.date} · ${cat?.name || tx.category} · ${original}${money(tx.amountEur)}${entryState(tx)}`));
  row.appendChild(text);
  const btns = el('div', 'btns');
  if (tx.voided) btns.appendChild(button('Recuperar', '', () => restoreExcelRow(tx)));
  else btns.append(button('Editar', '', () => openEditor(tx)), button('Borrar', 'danger', () => removeTx(tx)));
  row.appendChild(btns);
  return row;
}

function pendientes(n) {
  return `${n} ${n === 1 ? 'entrada' : 'entradas'}`;
}

function renderRecent() {
  const apps = allTxs.filter((tx) => tx.origin === 'app')
    .sort((a, b) => b.date.localeCompare(a.date) || (b.createdAt || 0) - (a.createdAt || 0)).slice(0, 40);
  const pending = pendingInfo(allTxs);
  const badge = $('pendientes');
  badge.classList.toggle('alert-soft', pending.count > 0 && pending.oldestDays >= PENDING_WARN_DAYS);
  if (pending.count) {
    badge.textContent = `${pendientes(pending.count)} sin exportar${pending.oldestDays >= 1 ? ` · la más antigua, de ${daysAgo(Date.now() - pending.oldestDays * 86400000)}` : ''}`;
  } else badge.textContent = apps.length ? 'Todo exportado' : '';
  const box = $('recientes');
  box.replaceChildren();
  if (!apps.length) {
    box.appendChild(el('p', 'muted', 'Todavía no has añadido ningún movimiento en la app.'));
    return;
  }
  for (const tx of apps) box.appendChild(entryRow(tx));
}

// ---------- editar y borrar (cualquier movimiento) ----------

function inputAmount(value) {
  return value == null ? '' : String(value).replace('.', ',');
}

function setEditCurrency(next) {
  editCurrency = next;
  $('ed-dkk').setAttribute('aria-pressed', String(next === 'DKK'));
  $('ed-eur').setAttribute('aria-pressed', String(next === 'EUR'));
  updateEditPreview();
}

function updateEditPreview() {
  const amount = parseAmount($('ed-importe').value);
  $('ed-preview').textContent = Number.isFinite(amount) && editCurrency === 'DKK' ? `${num.format(amount)} kr ≈ ${money(amount / DKK_PER_EUR)}` : '';
}

function openEditor(tx) {
  editing = tx;
  $('ed-fecha').value = tx.date;
  $('ed-concepto').value = tx.concept;
  setEditCurrency(tx.currency === 'EUR' ? 'EUR' : 'DKK');
  $('ed-importe').value = inputAmount(tx.amountInput ?? tx.amountEur);
  $('ed-categoria').value = tx.category;
  $('ed-origen').textContent = tx.origin === 'import'
    ? `Viene del Excel (fila ${tx.excelRow}). Al exportar, esa fila se sustituye por la versión corregida.`
    : editsExcelRow(tx) ? `Corregido desde el Excel (fila ${tx.replaces.row}).` : 'Creado en la app.';
  $('ed-restaurar').classList.toggle('hidden', !editsExcelRow(tx));
  updateEditPreview();
  $('editor').showModal();
  updateEditPreview();
}

function closeEditor() {
  editing = null;
  if ($('editor').open) $('editor').close();
}

async function saveEditor(event) {
  event.preventDefault();
  const tx = editing;
  if (!tx) return;
  const date = $('ed-fecha').value;
  const concept = $('ed-concepto').value.trim().replace(/\s+/g, ' ');
  const amountInput = parseAmount($('ed-importe').value);
  if (!date || !concept || !Number.isFinite(amountInput) || amountInput === 0) {
    $('ed-error').textContent = 'Revisa la fecha, el concepto y un importe distinto de cero.';
    $('ed-error').classList.remove('hidden');
    return;
  }
  const values = {
    date,
    concept,
    amountInput,
    currency: editCurrency,
    amountEur: round4(editCurrency === 'DKK' ? amountInput / DKK_PER_EUR : amountInput),
    category: $('ed-categoria').value,
  };
  const unchanged = values.date === tx.date && values.concept === tx.concept && values.currency === tx.currency
    && values.amountInput === tx.amountInput && values.category === tx.category;
  if (unchanged) {
    closeEditor();
    return;
  }
  const now = Date.now();
  const row = tx.origin === 'import'
    ? { ...values, origin: 'app', uid: newUid(), replaces: { row: tx.excelRow, baseAt: info.at }, exported: false, createdAt: now, updatedAt: now }
    : { ...tx, ...values, exported: false, updatedAt: now };
  await saveTransaction(db, row);
  closeEditor();
  await refresh();
  toast(tx.origin === 'import' ? 'Corregido. El Excel se actualizará al exportar.' : 'Cambios guardados.', [], 3000);
}

/** Recupera la fila original del Excel: quita la corrección o el borrado hecho en la app. */
async function restoreExcelRow(tx) {
  await deleteTransaction(db, tx.id);
  await setDeleted(db, tx.uid, Date.now());
  closeEditor();
  await refresh();
  toast(`Recuperado del Excel: ${tx.concept}`, [], 3000);
}

async function removeTx(tx) {
  const now = Date.now();
  let undo;
  if (tx.origin === 'import') {
    // Borrar una fila del Excel: se apunta el borrado y la fila se vacía al exportar.
    const row = {
      date: tx.date, concept: tx.concept, amountInput: tx.amountInput, currency: tx.currency, amountEur: tx.amountEur, category: tx.category,
      origin: 'app', uid: newUid(), replaces: { row: tx.excelRow, baseAt: info.at }, voided: true, exported: false, createdAt: now, updatedAt: now,
    };
    const id = await saveTransaction(db, row);
    undo = async () => {
      await deleteTransaction(db, id);
      await setDeleted(db, row.uid, Date.now());
    };
  } else if (editsExcelRow(tx)) {
    await saveTransaction(db, { ...tx, voided: true, exported: false, updatedAt: now });
    undo = () => saveTransaction(db, { ...tx, updatedAt: Date.now() });
  } else {
    await deleteTransaction(db, tx.id);
    if (tx.uid) await setDeleted(db, tx.uid, now);
    undo = async () => {
      await saveTransaction(db, { ...tx, updatedAt: Date.now() });
      if (tx.uid) await setDeleted(db, tx.uid, null);
    };
  }
  closeEditor();
  await refresh();
  toast(`Borrado: ${tx.concept}`, [{
    label: 'Deshacer',
    primary: true,
    onClick: async () => {
      await undo();
      await refresh();
    },
  }], 7000);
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

// ---------- movimientos ----------

function currentFilter() {
  return {
    text: $('buscar').value,
    category: $('filtro-categoria').value,
    from: $('filtro-desde').value,
    to: $('filtro-hasta').value,
  };
}

function renderMovements() {
  const list = filterTransactions(txs, currentFilter());
  const sum = totals(list);
  $('resumen-movs').replaceChildren(
    metric('Movimientos', entero.format(list.length)),
    metric('Gastado', money(sum.spent)),
    metric('Ingresos', money(sum.income)),
    metric('Neto', money(sum.net), null, sum.net >= 0 ? 'good' : 'bad'),
  );
  const box = $('lista-movs');
  box.replaceChildren();
  if (!list.length) box.appendChild(el('p', 'muted', 'No hay movimientos con esos filtros.'));
  for (const tx of list.slice(0, movLimit)) box.appendChild(entryRow(tx));
  const more = $('movs-mas');
  more.classList.toggle('hidden', list.length <= movLimit);
  more.textContent = `Mostrar más (${entero.format(list.length - movLimit)} restantes)`;
}

function openMovements({ text = '', category = '', from = '', to = '' } = {}) {
  $('buscar').value = text;
  $('filtro-categoria').value = category;
  $('filtro-desde').value = from;
  $('filtro-hasta').value = to;
  movLimit = MOV_PAGE;
  showTab('movimientos');
}

// ---------- semanas y meses ----------

function yearsOf(mode) {
  const years = new Set();
  for (const tx of txs) years.add(mode === 'iso' ? isoWeek(tx.date).year : Number(tx.date.slice(0, 4)));
  return [...years].sort((a, b) => b - a);
}

function fillYearSelect(select, years) {
  const previous = select.value;
  select.replaceChildren();
  for (const year of years) {
    const option = el('option', null, String(year));
    option.value = String(year);
    select.appendChild(option);
  }
  if (previous && years.map(String).includes(previous)) select.value = previous;
  else if (years.length) select.value = String(years[0]);
}

function renderWeeks() {
  fillYearSelect($('anio-semanas'), yearsOf('iso'));
  const year = Number($('anio-semanas').value);
  const { weeks, span } = weeksOfYear(txs, year);
  const all = totals(weeks.flatMap((week) => week.items));
  $('resumen-semanas').replaceChildren(
    metric('Gastado', money(all.spent)),
    metric(`Media semanal (${span.count} sem.)`, money(all.spent / span.count)),
    metric('Ingresos', money(all.income)),
    metric('Neto', money(all.net), null, all.net >= 0 ? 'good' : 'bad'),
  );
  const list = $('lista-semanas');
  list.replaceChildren();
  for (const week of weeks) {
    const sum = totals(week.items);
    const card = el('article', `card week${week.items.length ? '' : ' quiet'}`);
    const header = el('header');
    header.append(el('strong', null, `Semana ${week.week}`), el('span', 'muted', rangeLabel(week.monday, week.sunday)));
    const nums = el('div', 'nums');
    for (const [label, value] of [['Gastado', sum.spent], ['Ingresos', sum.income], ['Neto', sum.net]]) {
      const cell = el('div');
      cell.append(el('span', null, label), money(value));
      nums.appendChild(cell);
    }
    card.append(header, nums);
    if (week.items.length) {
      const details = document.createElement('details');
      details.appendChild(el('summary', null, `Ver categorías y ${pendientesMov(week.items.length)}`));
      const ul = el('ul', 'cats');
      for (const cat of expenseCategories()) {
        const value = sum.byCat[cat.id] || 0;
        if (!value) continue;
        const li = el('li');
        li.append(el('span', null, cat.name), el('span', null, money(value)));
        ul.appendChild(li);
      }
      if (!ul.childElementCount) ul.appendChild(el('li', null, 'Sin gasto'));
      const movs = el('div', 'week-movs');
      const ordered = [...week.items].sort((x, y) => y.date.localeCompare(x.date) || (y.createdAt || 0) - (x.createdAt || 0));
      for (const tx of ordered) movs.appendChild(entryRow(tx));
      details.append(ul, el('h3', 'sub', 'Movimientos'), movs);
      card.appendChild(details);
    } else card.appendChild(el('p', 'muted small', 'Sin movimientos.'));
    list.appendChild(card);
  }
  if (!weeks.length) list.appendChild(el('p', 'muted', 'No hay semanas en ese año.'));
}

function pendientesMov(n) {
  return `${entero.format(n)} ${n === 1 ? 'movimiento' : 'movimientos'}`;
}

function renderMonths() {
  fillYearSelect($('anio-meses'), yearsOf('cal'));
  const year = Number($('anio-meses').value);
  const span = monthSpan(txs, year);
  const months = [];
  for (let month = 1; month <= 12; month++) {
    const items = txs.filter((tx) => Number(tx.date.slice(0, 4)) === year && Number(tx.date.slice(5, 7)) === month);
    const sum = totals(items);
    months.push({ month, items: items.length, ...sum, salary: sum.byCat.salary || 0, otros: sum.byCat.otros || 0 });
  }
  const yearSum = totals(txs.filter((tx) => Number(tx.date.slice(0, 4)) === year));
  const ytd = yearToDate(txs, year);
  $('resumen-meses').replaceChildren(
    metric('Gastado', money(yearSum.spent), changeText(ytd.change, ytd.partial ? 'vs. mismo periodo' : 'vs. año anterior')),
    metric(`Media mensual (${span.count} ${span.count === 1 ? 'mes' : 'meses'})`, money(yearSum.spent / span.count)),
    metric('Ingresos', money(yearSum.income)),
    metric('Ahorro', yearSum.rate == null ? '—' : percent.format(yearSum.rate)),
  );
  const cats = expenseCategories();
  const table = $('tabla-meses');
  const thead = el('thead');
  const headRow = el('tr');
  for (const label of ['Mes', ...cats.map((cat) => cat.short), 'Total', 'Salary', 'Otros', 'Ingresos', 'Neto', 'Ahorro']) headRow.appendChild(el('th', null, label));
  thead.appendChild(headRow);
  const tbody = el('tbody');
  const acc = { byCat: {}, spent: 0, salary: 0, otros: 0, income: 0, net: 0 };
  const cells = (tr, values) => values.forEach((value) => tr.appendChild(el('td', null, value)));
  for (const row of months) {
    for (const key of ['spent', 'salary', 'otros', 'income', 'net']) acc[key] += row[key];
    for (const cat of cats) acc.byCat[cat.id] = (acc.byCat[cat.id] || 0) + (row.byCat[cat.id] || 0);
    const tr = el('tr', row.items ? 'clickable' : '');
    const name = el('td', null, MESES_LARGOS[row.month - 1]);
    tr.appendChild(name);
    cells(tr, [
      ...cats.map((cat) => num.format(row.byCat[cat.id] || 0)),
      num.format(row.spent), num.format(row.salary), num.format(row.otros), num.format(row.income), num.format(row.net),
      row.rate == null ? '—' : percent.format(row.rate),
    ]);
    if (row.items) {
      const key = `${year}-${String(row.month).padStart(2, '0')}`;
      tr.tabIndex = 0;
      tr.setAttribute('aria-label', `Ver los movimientos de ${MESES_LARGOS[row.month - 1]}`);
      const open = () => openMovements({ from: `${key}-01`, to: lastDayOfMonth(key) });
      tr.addEventListener('click', open);
      tr.addEventListener('keydown', (event) => { if (event.key === 'Enter') open(); });
    }
    tbody.appendChild(tr);
  }
  const avgRate = acc.income > 0 ? acc.net / acc.income : null;
  const total = el('tr', 'total');
  total.appendChild(el('td', null, 'Total'));
  cells(total, [...cats.map((cat) => num.format(acc.byCat[cat.id] || 0)), num.format(acc.spent), num.format(acc.salary), num.format(acc.otros), num.format(acc.income), num.format(acc.net), avgRate == null ? '—' : percent.format(avgRate)]);
  const n = span.count;
  const avg = el('tr', 'total');
  avg.appendChild(el('td', null, `Media (${n})`));
  cells(avg, [...cats.map((cat) => num.format((acc.byCat[cat.id] || 0) / n)), num.format(acc.spent / n), num.format(acc.salary / n), num.format(acc.otros / n), num.format(acc.income / n), num.format(acc.net / n), '']);
  tbody.append(total, avg);
  table.replaceChildren(thead, tbody);
}

function renderYears() {
  const rows = yearRows(txs);
  const all = totals(txs);
  const months = rows.reduce((n, row) => n + row.months, 0) || 1;
  const best = rows.filter((row) => row.rate != null).sort((a, b) => b.rate - a.rate)[0];
  $('resumen-anios').replaceChildren(
    metric('Gasto medio anual', money(all.spent * 12 / months), { text: `${entero.format(rows.length)} ${rows.length === 1 ? 'año' : 'años'}, ${entero.format(months)} meses`, className: 'muted' }),
    metric('Media mensual', money(all.spent / months)),
    metric('Ahorro total', all.rate == null ? '—' : percent.format(all.rate), { text: money(all.net), className: 'muted' }),
    metric('Año con más ahorro', best ? String(best.year) : '—', best ? { text: percent.format(best.rate), className: 'muted' } : null),
  );
  const cats = expenseCategories();
  const table = $('tabla-anios');
  const thead = el('thead');
  const headRow = el('tr');
  for (const label of ['Año', ...cats.map((cat) => cat.short), 'Total', 'Media/mes', 'Vs. año ant.', 'Salary', 'Otros', 'Ingresos', 'Neto', 'Ahorro']) headRow.appendChild(el('th', null, label));
  thead.appendChild(headRow);
  const tbody = el('tbody');
  const acc = { byCat: {}, spent: 0, salary: 0, otros: 0, income: 0, net: 0 };
  const cells = (tr, values) => values.forEach((value) => tr.appendChild(value instanceof Node ? value : el('td', null, value)));
  for (const row of rows) {
    const salary = row.byCat.salary || 0;
    const otros = row.byCat.otros || 0;
    acc.spent += row.spent; acc.salary += salary; acc.otros += otros; acc.income += row.income; acc.net += row.net;
    for (const cat of cats) acc.byCat[cat.id] = (acc.byCat[cat.id] || 0) + (row.byCat[cat.id] || 0);
    const tr = el('tr', 'clickable');
    tr.appendChild(el('td', null, row.months < 12 ? `${row.year} (${row.months} m)` : String(row.year)));
    const change = changeText(row.change, '');
    const changeCell = el('td', change ? change.className : 'muted', change ? change.text.trim() + (row.partial ? '*' : '') : '—');
    cells(tr, [
      ...cats.map((cat) => num.format(row.byCat[cat.id] || 0)),
      num.format(row.spent), num.format(row.spent / row.months), changeCell,
      num.format(salary), num.format(otros), num.format(row.income), num.format(row.net),
      row.rate == null ? '—' : percent.format(row.rate),
    ]);
    tr.tabIndex = 0;
    tr.setAttribute('aria-label', `Ver los movimientos de ${row.year}`);
    const open = () => openMovements({ from: `${row.year}-01-01`, to: `${row.year}-12-31` });
    tr.addEventListener('click', open);
    tr.addEventListener('keydown', (event) => { if (event.key === 'Enter') open(); });
    tbody.appendChild(tr);
  }
  const total = el('tr', 'total');
  total.appendChild(el('td', null, 'Total'));
  cells(total, [...cats.map((cat) => num.format(acc.byCat[cat.id] || 0)), num.format(acc.spent), num.format(acc.spent / months), '', num.format(acc.salary), num.format(acc.otros), num.format(acc.income), num.format(acc.net), all.rate == null ? '—' : percent.format(all.rate)]);
  const f = 12 / months;
  const avg = el('tr', 'total');
  avg.appendChild(el('td', null, 'Media anual'));
  cells(avg, [...cats.map((cat) => num.format((acc.byCat[cat.id] || 0) * f)), num.format(acc.spent * f), '', '', num.format(acc.salary * f), num.format(acc.otros * f), num.format(acc.income * f), num.format(acc.net * f), '']);
  tbody.append(total, avg);
  table.replaceChildren(thead, tbody);
  $('nota-anios').classList.toggle('hidden', !rows.some((row) => row.partial));
}

// ---------- gráficos ----------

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
  for (const tx of txs) byMonth.get(monthKey(tx.date))?.push(tx);
  drawMonthly($('chart-mensual'), months.map((key) => {
    const sum = totals(byMonth.get(key));
    return {
      key,
      label: labelMonth(key),
      expense: Math.max(sum.spent, 0),
      income: Math.max(sum.income, 0),
      net: sum.net,
      lines: [labelMonth(key), `Gasto ${money(sum.spent)}`, `Ingresos ${money(sum.income)}`, `Neto ${money(sum.net)}`],
    };
  }), { onPick: (row) => openMovements({ from: `${row.key}-01`, to: lastDayOfMonth(row.key) }) });

  fillYearSelect($('anio-categoria'), yearsOf('cal'));
  const year = Number($('anio-categoria').value);
  const yearSum = totals(txs.filter((tx) => Number(tx.date.slice(0, 4)) === year));
  const span = monthSpan(txs, year);
  drawCategories($('chart-categoria'), expenseCategories().map((cat) => {
    const value = yearSum.byCat[cat.id] || 0;
    return {
      id: cat.id,
      label: cat.short,
      value,
      color: COLORS[cat.id] || '#0f766e',
      text: money(value),
      lines: [cat.name, `${money(value)} en ${year}`, `${money(value / span.count)} al mes`, yearSum.spent ? `${percent.format(value / yearSum.spent)} del gasto` : ''].filter(Boolean),
    };
  }).sort((a, b) => b.value - a.value), { onPick: (row) => openMovements({ category: row.id, from: `${year}-01-01`, to: `${year}-12-31` }) });

  const allMonths = [];
  for (let key = keys[0]; key <= end; key = shiftMonth(key, 1)) allMonths.push(key);
  const grouped = new Map(allMonths.map((key) => [key, []]));
  for (const tx of txs) grouped.get(monthKey(tx.date))?.push(tx);
  let running = 0;
  drawCumulative($('chart-acumulado'), allMonths.map((key) => {
    const net = totals(grouped.get(key)).net;
    running += net;
    return { label: labelMonth(key), value: running, lines: [labelMonth(key), `Acumulado ${money(running)}`, `Neto del mes ${money(net)}`] };
  }));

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
  drawWeekly($('chart-semanal'), last.map((week, i) => ({
    label: `S${week.week}`,
    value: spent[i],
    avg,
    monday: week.monday,
    sunday: week.sunday,
    lines: [`Semana ${week.week} · ${rangeLabel(week.monday, week.sunday)}`, `Gasto ${money(spent[i])}`, `${signedPercent.format(avg ? (spent[i] - avg) / avg : 0)} vs. media`],
  })), { onPick: (row) => openMovements({ from: row.monday, to: row.sunday }) });
}

// ---------- ajustes ----------

function renderSettings() {
  $('almacen').textContent = persisted === true
    ? 'Almacenamiento persistente: el navegador no borrará los datos para liberar espacio.'
    : persisted === false
      ? 'El navegador puede borrar los datos si le falta espacio. Instala la app en la pantalla de inicio y haz copias.'
      : 'No se sabe si el navegador conservará los datos. Haz copias de seguridad.';
  const last = settings.lastBackupAt;
  const old = !last || Date.now() - last > BACKUP_WARN_DAYS * 86400000;
  $('ultima-copia').textContent = last ? `Última copia: ${daysAgo(last)}.` : 'Todavía no has hecho ninguna copia.';
  $('ultima-copia').className = old ? 'warn' : 'muted';
  $('rapido-inicio').checked = quickEnabled();
  const synced = settings.syncedAt;
  $('sync-info').textContent = synced ? `Última vez: ${daysAgo(synced)}.` : 'Aún no has sincronizado este dispositivo.';
  $('excel-info').textContent = info ? `${info.name || 'Excel'} · importado ${daysAgo(info.at)} · ${entero.format(info.count || 0)} movimientos` : '';

  const form = $('presupuestos');
  form.replaceChildren();
  const budgets = settings.budgets || {};
  for (const cat of expenseCategories()) {
    const label = el('label', 'inline');
    label.append(el('span', null, cat.name));
    const input = document.createElement('input');
    input.type = 'text';
    input.inputMode = 'decimal';
    input.placeholder = '—';
    input.value = budgets[cat.id] ? num.format(budgets[cat.id]).replace(/\./g, '') : '';
    input.addEventListener('change', async () => {
      const value = parseAmount(input.value);
      const next = { ...(settings.budgets || {}) };
      if (Number.isFinite(value) && value > 0) next[cat.id] = round4(value);
      else delete next[cat.id];
      await updateSettings({ budgets: next });
      input.value = next[cat.id] ? num.format(next[cat.id]).replace(/\./g, '') : '';
      renderMonthCard();
    });
    label.appendChild(input);
    form.appendChild(label);
  }

  const list = $('fijos-plantillas');
  list.replaceChildren();
  const recurring = settings.recurring || [];
  if (!recurring.length) list.appendChild(el('p', 'muted small', 'Ninguno todavía.'));
  for (const tpl of recurring) {
    const row = el('article', 'entry');
    const text = el('div');
    text.append(el('strong', null, tpl.concept), el('div', 'muted', `Día ${tpl.day} · ${categoryById(tpl.category)?.name || tpl.category} · ${amountLabel(tpl)}`));
    const btns = el('div', 'btns');
    btns.appendChild(button('Quitar', 'danger', async () => {
      await updateSettings({ recurring: (settings.recurring || []).filter((item) => item.id !== tpl.id) });
      renderSettings();
      renderDue();
    }));
    row.append(text, btns);
    list.appendChild(row);
  }
}

async function onAddRecurring(event) {
  event.preventDefault();
  const concept = $('fijo-concepto').value.trim().replace(/\s+/g, ' ');
  const amountInput = parseAmount($('fijo-importe').value);
  const day = Math.round(Number($('fijo-dia').value));
  if (!concept || !Number.isFinite(amountInput) || amountInput === 0 || !(day >= 1 && day <= 31)) {
    toast('Revisa el concepto, el importe y el día (1 a 31).');
    return;
  }
  const tpl = {
    id: `f${Date.now().toString(36)}${Math.random().toString(36).slice(2, 6)}`,
    concept,
    amountInput,
    currency: $('fijo-moneda').value === 'EUR' ? 'EUR' : 'DKK',
    category: $('fijo-categoria').value,
    day,
  };
  await updateSettings({ recurring: [...(settings.recurring || []), tpl] });
  $('form-fijo').reset();
  $('fijo-dia').value = '1';
  renderSettings();
  renderDue();
  toast(`Gasto fijo añadido: ${concept}`);
}

async function createBackup() {
  showError('');
  try {
    const result = await shareOrDownload([{ blob: dataFileBlob(), name: `Gastos_copia_${todayISO()}.json` }]);
    if (result === 'cancelled') return;
    await updateSettings({ lastBackupAt: Date.now() });
    renderSettings();
    toast('Copia creada. Guárdala en iCloud Drive.');
  } catch (error) {
    showError(error.message || 'No se ha podido crear la copia.');
  }
}

async function restoreBackup(file) {
  if (!file) return;
  showError('');
  try {
    const backup = readDataFile(await file.text());
    const when = backup.createdAt ? ` del ${backup.createdAt.slice(0, 10)}` : '';
    if (!confirm(`Se sustituirán todos los datos de este dispositivo por la copia${when} (${entero.format(backup.txs.length)} movimientos). ¿Continuar?`)) return;
    await replaceAll(db, backup.txs, backup.xlsx, backup.info, { ...backup.settings, lastBackupAt: settings.lastBackupAt }, backup.deleted);
    await refresh();
    resetForm();
    showTab('anadir');
    toast('Copia restaurada.');
  } catch (error) {
    showError(error.message || 'No se ha podido restaurar la copia.');
  }
}

// ---------- estructura ----------

function renderShell() {
  const ready = Boolean(xlsx && txs.length);
  $('vacio').classList.toggle('hidden', ready);
  $('app').classList.toggle('hidden', !ready);
  $('tabs').classList.toggle('hidden', !ready);
  $('exportar').classList.toggle('hidden', !ready);
  $('ajustes').classList.toggle('hidden', !ready);
  $('rapido-btn').classList.toggle('hidden', !ready);
  $('sincronizar').classList.toggle('hidden', !ready);
  $('resumen').textContent = ready ? `${entero.format(txs.length)} movimientos` : 'En este iPhone';
  if (!ready) return;
  renderConcepts();
  renderChips();
  renderDue();
  renderMonthCard();
  renderRecent();
  renderTab();
}

function renderTab() {
  if (tab === 'movimientos') renderMovements();
  if (tab === 'semanas') renderWeeks();
  if (tab === 'meses') renderMonths();
  if (tab === 'anios') renderYears();
  if (tab === 'graficos') requestAnimationFrame(renderCharts);
  if (tab === 'ajustes') renderSettings();
}

function showTab(next) {
  tab = next;
  for (const name of [...TABS, 'ajustes']) $('panel-' + name).classList.toggle('hidden', name !== next);
  for (const name of TABS) $('tab-' + name).setAttribute('aria-selected', String(name === next));
  $('ajustes').setAttribute('aria-pressed', String(next === 'ajustes'));
  hideToastIfStale();
  renderTab();
  $('scroller').scrollTo(0, 0);
}

function hideToastIfStale() {
  if ($('toast-acciones').childElementCount === 0) hideToast();
}

async function refresh() {
  const state = await loadState(db);
  allTxs = state.txs || [];
  xlsx = state.xlsx || null;
  info = state.info || null;
  settings = state.settings || {};
  deleted = state.deleted || {};
  await assignUids(db, allTxs, newUid);
  txs = visibleTransactions(allTxs, info);
  index = buildIndex(txs);
  renderShell();
}

async function importFile(file, replacing) {
  if (!file) return;
  if (replacing && txs.length && !confirm('Los movimientos se sustituirán por los del Excel. Las entradas de la app que no estén en él se conservan. ¿Continuar?')) return;
  showError('');
  setStatus('Importando…');
  await new Promise((resolve) => setTimeout(resolve, 30));
  try {
    const buffer = await file.arrayBuffer();
    const parsed = parseWorkbook(buffer);
    if (!parsed.transactions.length) throw new Error('No hay movimientos en la hoja Registro.');
    const now = Date.now();
    const { keep, deleted: gone } = replacing ? reconcileReimport(allTxs, parsed.transactions, now) : { keep: [], deleted: {} };
    await replaceAll(db, [...parsed.transactions, ...keep], buffer, { name: file.name, at: now, count: parsed.transactions.length }, null, null, gone);
    setStatus('');
    await refresh();
    resetForm();
    showTab('anadir');
    requestPersistence();
    if (keep.length) toast(`Excel importado. Se han conservado ${pendientes(keep.length)} de la app que no estaban en él.`);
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
  await addExpense({ date, concept, amountInput, currency, category });
  resetForm();
}

/** Guarda un movimiento nuevo y avisa con «Deshacer». */
async function addExpense({ date, concept, amountInput, currency: cur, category }) {
  const now = Date.now();
  const row = {
    date,
    concept,
    amountInput,
    currency: cur,
    amountEur: round4(cur === 'DKK' ? amountInput / DKK_PER_EUR : amountInput),
    category,
    origin: 'app',
    uid: newUid(),
    exported: false,
    createdAt: now,
    updatedAt: now,
  };
  const id = await saveTransaction(db, row);
  await refresh();
  toast(`Guardado: ${concept} · ${money(row.amountEur)}`, [{
    label: 'Deshacer',
    onClick: async () => {
      await deleteTransaction(db, id);
      await setDeleted(db, row.uid, Date.now());
      await refresh();
    },
  }], 5000);
}

// ---------- gasto rápido ----------

function quickEnabled() {
  return settings.quickOnLaunch !== false;
}

function setQuickCurrency(next) {
  quickCurrency = next;
  $('rp-dkk').setAttribute('aria-pressed', String(next === 'DKK'));
  $('rp-eur').setAttribute('aria-pressed', String(next === 'EUR'));
  updateQuickInfo();
}

function updateQuickInfo() {
  const concept = $('rp-concepto').value;
  if (!quickManualCategory) $('rp-categoria').value = suggestCategory(concept, index);
  const amount = parseAmount($('rp-importe').value);
  const cat = categoryById($('rp-categoria').value);
  const date = $('rp-fecha').value;
  const parts = [cat?.name || ''];
  parts.push(date === todayISO() ? 'hoy' : shortDate(date || todayISO()));
  if (Number.isFinite(amount) && quickCurrency === 'DKK') parts.push(`≈ ${money(amount / DKK_PER_EUR)}`);
  if (quickAutoAmount) parts.push('último importe');
  $('rp-info').textContent = parts.filter(Boolean).join(' · ');
}

function quickConceptChanged() {
  quickManualCategory = false;
  if (!$('rp-importe').value || quickAutoAmount) {
    const last = lastAmountFor(txs, $('rp-concepto').value);
    if (last) {
      $('rp-importe').value = inputAmountFor(last.amountInput);
      setQuickCurrency(last.currency);
      quickAutoAmount = true;
    } else if (quickAutoAmount) {
      $('rp-importe').value = '';
      quickAutoAmount = false;
    }
  }
  updateQuickInfo();
}

function inputAmountFor(value) {
  return num.format(value).replace(/\./g, '');
}

function openQuick() {
  if (!(xlsx && txs.length) || $('rapido').open || $('editor').open) return;
  $('rp-form').reset();
  $('rp-error').classList.add('hidden');
  $('rp-mas').open = false;
  $('rp-fecha').value = todayISO();
  quickManualCategory = false;
  quickAutoAmount = false;
  setQuickCurrency('DKK');
  const chips = $('rp-frecuentes');
  chips.replaceChildren();
  for (const concept of frequentConcepts(txs, { limit: 6 })) {
    const chip = el('button', 'chip', concept);
    chip.type = 'button';
    chip.addEventListener('click', () => {
      $('rp-concepto').value = concept;
      quickConceptChanged();
      if (!$('rp-importe').value) $('rp-importe').focus();
    });
    chips.appendChild(chip);
  }
  updateQuickInfo();
  $('rapido').showModal();
  $('rp-importe').focus();
}

async function saveQuick(event) {
  event.preventDefault();
  const concept = $('rp-concepto').value.trim().replace(/\s+/g, ' ');
  const amountInput = parseAmount($('rp-importe').value);
  const date = $('rp-fecha').value || todayISO();
  if (!concept || !Number.isFinite(amountInput) || amountInput === 0) {
    $('rp-error').textContent = 'Escribe un importe distinto de cero y un concepto.';
    $('rp-error').classList.remove('hidden');
    return;
  }
  updateQuickInfo();
  const category = $('rp-categoria').value;
  $('rapido').close();
  await addExpense({ date, concept, amountInput, currency: quickCurrency, category });
}

async function exportFile() {
  if (!xlsx) return;
  showError('');
  setStatus('Preparando Excel…');
  await new Promise((resolve) => setTimeout(resolve, 30));
  try {
    const plan = exportPlan(allTxs, info);
    const bytes = exportWorkbook(xlsx, plan.entries, plan.clearRows);
    const apps = allTxs.filter((tx) => tx.origin === 'app');
    const result = await shareOrDownload([
      { blob: new Blob([bytes], { type: XLSX_TYPE }), name: `Gastos_${todayISO()}.xlsx` },
      { blob: dataFileBlob(), name: SYNC_FILENAME },
    ]);
    setStatus('');
    if (result === 'cancelled') return;
    const ids = apps.filter((tx) => !tx.exported).map((tx) => tx.id);
    toast(`¿Has guardado los dos archivos en iCloud Drive? Si ya estaba ${SYNC_FILENAME}, elige sustituirlo.`, [
      {
        label: 'Sí, guardados',
        primary: true,
        onClick: async () => {
          if (ids.length) await markExported(db, ids);
          await updateSettings({ syncedAt: Date.now() });
          await refresh();
          toast(ids.length ? `${pendientes(ids.length)} marcadas como exportadas.` : 'Listo.', [], 3000);
        },
      },
      { label: 'Todavía no' },
    ], 0);
  } catch (error) {
    setStatus('');
    showError(error.message || 'No se ha podido exportar.');
  }
}

// ---------- sincronizar con otros dispositivos ----------

async function saveDataFile() {
  showError('');
  try {
    const result = await shareOrDownload([{ blob: dataFileBlob(), name: SYNC_FILENAME }]);
    if (result === 'cancelled') return;
    await updateSettings({ syncedAt: Date.now() });
    if (tab === 'ajustes') renderSettings();
    toast(`Guárdalo en iCloud Drive como ${SYNC_FILENAME} (sustituye el anterior).`);
  } catch (error) {
    showError(error.message || 'No se ha podido preparar el archivo.');
  }
}

function syncSummary(report) {
  const parts = [];
  if (report.added) parts.push(`${entero.format(report.added)} ${report.added === 1 ? 'nuevo' : 'nuevos'}`);
  if (report.updated) parts.push(`${entero.format(report.updated)} ${report.updated === 1 ? 'cambiado' : 'cambiados'}`);
  if (report.removed) parts.push(`${entero.format(report.removed)} ${report.removed === 1 ? 'borrado' : 'borrados'}`);
  if (report.baseFromRemote) parts.push('Excel más reciente');
  return parts.length ? `Sincronizado: ${parts.join(', ')}.` : 'Ya estaba todo al día.';
}

async function syncFromFile(file) {
  if (!file) return;
  showError('');
  setStatus('Sincronizando…');
  try {
    const remote = readDataFile(await file.text());
    const merged = mergeData({ txs: allTxs, xlsx, info, settings, deleted }, remote);
    await replaceAll(db, merged.txs, merged.xlsx, merged.info, { ...merged.settings, syncedAt: Date.now() }, merged.deleted);
    setStatus('');
    closeEditor();
    await refresh();
    if (tab === 'ajustes') renderSettings();
    requestPersistence();
    const message = syncSummary(merged.report);
    if (merged.report.remoteBehind) {
      toast(`${message} Este dispositivo tiene cambios que el archivo no: guárdalo otra vez en iCloud.`, [
        { label: 'Guardar en iCloud', primary: true, onClick: saveDataFile },
        { label: 'Luego' },
      ], 0);
    } else toast(message);
  } catch (error) {
    setStatus('');
    showError(error.message || 'No se ha podido sincronizar.');
  }
}

// ---------- service worker y arranque ----------

function registerServiceWorker() {
  if (!('serviceWorker' in navigator)) return;
  let reloading = false;
  navigator.serviceWorker.register('./sw.js').then((reg) => {
    const offer = (worker) => {
      if (!worker || !navigator.serviceWorker.controller) return;
      $('actualizar').classList.remove('hidden');
      $('actualizar-btn').onclick = () => {
        reloading = true;
        worker.postMessage({ type: 'SKIP_WAITING' });
        setTimeout(() => location.reload(), 3000);
      };
    };
    if (reg.waiting) offer(reg.waiting);
    reg.addEventListener('updatefound', () => {
      const worker = reg.installing;
      worker?.addEventListener('statechange', () => {
        if (worker.state === 'installed') offer(worker);
      });
    });
    document.addEventListener('visibilitychange', () => {
      if (document.visibilityState === 'visible') reg.update().catch(() => {});
    });
  }).catch(() => {});
  navigator.serviceWorker.addEventListener('controllerchange', () => {
    if (reloading) location.reload();
  });
}

function handleLaunchAction() {
  const params = new URLSearchParams(location.search);
  const action = params.get('accion');
  if (!action) {
    if (quickEnabled()) openQuick();
    return;
  }
  history.replaceState(null, '', location.pathname);
  if (!(xlsx && txs.length)) return;
  if (action === 'anadir') {
    showTab('anadir');
    $('concepto').focus();
  } else if (action === 'movimientos') showTab('movimientos');
  else if (action === 'rapido') openQuick();
}

/** Safari en iOS ignora user-scalable=no: se bloquea también el pellizco (el doble toque lo quita touch-action en CSS). */
function preventZoom() {
  const stop = (event) => event.preventDefault();
  for (const name of ['gesturestart', 'gesturechange', 'gestureend']) document.addEventListener(name, stop, { passive: false });
  document.addEventListener('touchmove', (event) => {
    if (event.touches.length > 1 || (event.scale != null && event.scale !== 1)) event.preventDefault();
  }, { passive: false });
}

function bind() {
  preventZoom();
  fillCategorySelect($('categoria'));
  fillCategorySelect($('filtro-categoria'), { all: true });
  fillCategorySelect($('fijo-categoria'));
  $('fijo-categoria').value = 'alquiler';
  $('fecha').value = todayISO();
  applySuggestion();
  $('concepto').addEventListener('input', onConceptChange);
  $('importe').addEventListener('input', () => {
    autoAmount = false;
    updatePreview();
  });
  $('categoria').addEventListener('change', () => {
    if (!suppress) manual = true;
  });
  $('moneda-dkk').addEventListener('click', () => setCurrency('DKK'));
  $('moneda-eur').addEventListener('click', () => setCurrency('EUR'));
  $('form').addEventListener('submit', onSubmit);
  fillCategorySelect($('ed-categoria'));
  fillCategorySelect($('rp-categoria'));
  $('rapido-btn').addEventListener('click', openQuick);
  $('rp-form').addEventListener('submit', saveQuick);
  $('rp-cerrar').addEventListener('click', () => $('rapido').close());
  $('rp-dkk').addEventListener('click', () => setQuickCurrency('DKK'));
  $('rp-eur').addEventListener('click', () => setQuickCurrency('EUR'));
  $('rp-importe').addEventListener('input', () => {
    quickAutoAmount = false;
    updateQuickInfo();
  });
  $('rp-concepto').addEventListener('input', quickConceptChanged);
  $('rp-categoria').addEventListener('change', () => {
    quickManualCategory = true;
    updateQuickInfo();
  });
  $('rp-fecha').addEventListener('change', updateQuickInfo);
  $('rapido-inicio').addEventListener('change', async (event) => {
    await updateSettings({ quickOnLaunch: event.target.checked });
  });
  document.addEventListener('visibilitychange', () => {
    if (document.visibilityState === 'hidden') hiddenAt = Date.now();
    else if (hiddenAt && Date.now() - hiddenAt >= QUICK_RESUME_MS && quickEnabled()) openQuick();
  });
  $('ed-dkk').addEventListener('click', () => setEditCurrency('DKK'));
  $('ed-eur').addEventListener('click', () => setEditCurrency('EUR'));
  $('ed-importe').addEventListener('input', updateEditPreview);
  $('ed-form').addEventListener('submit', saveEditor);
  $('ed-cancelar').addEventListener('click', closeEditor);
  $('ed-borrar').addEventListener('click', () => editing && removeTx(editing));
  $('ed-restaurar').addEventListener('click', () => editing && restoreExcelRow(editing));
  $('editor').addEventListener('close', () => {
    editing = null;
    $('ed-error').classList.add('hidden');
  });
  $('archivo').addEventListener('change', (event) => importFile(event.target.files[0], false).finally(() => { event.target.value = ''; }));
  $('reimportar').addEventListener('change', (event) => importFile(event.target.files[0], true).finally(() => { event.target.value = ''; }));
  for (const id of ['sync-file', 'sync-inicial', 'sync-ajustes']) {
    $(id).addEventListener('change', (event) => syncFromFile(event.target.files[0]).finally(() => { event.target.value = ''; }));
  }
  $('guardar-datos').addEventListener('click', saveDataFile);
  $('restaurar').addEventListener('change', (event) => restoreBackup(event.target.files[0]).finally(() => { event.target.value = ''; }));
  $('exportar').addEventListener('click', exportFile);
  $('ajustes').addEventListener('click', () => showTab(tab === 'ajustes' ? 'anadir' : 'ajustes'));
  $('copia').addEventListener('click', createBackup);
  $('form-fijo').addEventListener('submit', onAddRecurring);
  $('fijos-todos').addEventListener('click', () => applyRecurring(dueRecurring(settings)));
  for (const name of TABS) $('tab-' + name).addEventListener('click', () => showTab(name));
  $('anio-semanas').addEventListener('change', renderWeeks);
  $('anio-meses').addEventListener('change', renderMonths);
  $('anio-categoria').addEventListener('change', renderCharts);
  $('filtros').addEventListener('submit', (event) => event.preventDefault());
  for (const id of ['buscar', 'filtro-categoria', 'filtro-desde', 'filtro-hasta']) {
    $(id).addEventListener(id === 'buscar' ? 'input' : 'change', () => {
      movLimit = MOV_PAGE;
      renderMovements();
    });
  }
  $('filtro-limpiar').addEventListener('click', () => openMovements());
  $('movs-mas').addEventListener('click', () => {
    movLimit += MOV_PAGE;
    renderMovements();
  });
  let resizeTimer = null;
  window.addEventListener('resize', () => {
    clearTimeout(resizeTimer);
    resizeTimer = setTimeout(() => { if (tab === 'graficos') renderCharts(); }, 200);
  });
}

async function main() {
  bind();
  try {
    db = await openDatabase();
    await refresh();
    if (xlsx && txs.length) requestPersistence();
    handleLaunchAction();
  } catch {
    showError('Este navegador no permite guardar los datos en el dispositivo.');
  }
  registerServiceWorker();
}

main();
