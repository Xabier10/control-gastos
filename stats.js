// Cálculos sin acceso a la página: se pueden probar con node --test.
import { isoWeek } from './excel.js';
import { CATEGORIES, isExpense, isIncome, normalizeConcept } from './categories.js';

export const BACKUP_APP = 'control-gastos';
export const BACKUP_VERSION = 1;

export function isoDate(d) {
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
}

export function todayISO(now = new Date()) {
  return isoDate(now);
}

export function parseAmount(raw) {
  const text = String(raw ?? '').trim().replace(/\s/g, '');
  if (!text) return NaN;
  let normalized = text;
  if (text.includes(',') && text.includes('.')) normalized = text.replace(/\./g, '').replace(',', '.');
  else if (text.includes(',')) normalized = text.replace(',', '.');
  return Number(normalized);
}

export function round4(value) {
  return Math.round((value + Number.EPSILON) * 10000) / 10000;
}

export function totals(list) {
  let spent = 0;
  let income = 0;
  const byCat = {};
  for (const tx of list) {
    if (isExpense(tx.category)) {
      spent += tx.amountEur;
      byCat[tx.category] = (byCat[tx.category] || 0) + tx.amountEur;
    } else if (isIncome(tx.category)) {
      income += tx.amountEur;
      byCat[tx.category] = (byCat[tx.category] || 0) + tx.amountEur;
    }
  }
  const net = income - spent;
  return { spent, income, net, byCat, rate: income > 0 ? net / income : null };
}

export function monthKey(date) {
  return String(date).slice(0, 7);
}

export function shiftMonth(key, delta) {
  const [y, m] = key.split('-').map(Number);
  const d = new Date(Date.UTC(y, m - 1 + delta, 1));
  return `${d.getUTCFullYear()}-${String(d.getUTCMonth() + 1).padStart(2, '0')}`;
}

export function daysInMonth(year, month) {
  return new Date(Date.UTC(year, month, 0)).getUTCDate();
}

export function lastDayOfMonth(key) {
  const [y, m] = key.split('-').map(Number);
  return `${key}-${String(daysInMonth(y, m)).padStart(2, '0')}`;
}

function addDays(iso, delta) {
  const [y, m, d] = iso.split('-').map(Number);
  const dt = new Date(Date.UTC(y, m - 1, d + delta));
  return `${dt.getUTCFullYear()}-${String(dt.getUTCMonth() + 1).padStart(2, '0')}-${String(dt.getUTCDate()).padStart(2, '0')}`;
}

export function isoWeeksInYear(year) {
  return isoWeek(`${year}-12-28`).week;
}

/**
 * Meses del año que cuentan para la media: desde el primer mes con datos (si el
 * historial empieza ese año) hasta el mes en curso (si es el año actual) o el
 * último mes con datos, si fuera posterior.
 */
export function monthSpan(txs, year, today = todayISO()) {
  const dates = txs.map((tx) => tx.date).sort();
  if (!dates.length) return { start: 1, end: 12, count: 12 };
  const first = dates[0];
  const last = dates[dates.length - 1];
  const firstYear = Number(first.slice(0, 4));
  const currentYear = Number(today.slice(0, 4));
  const start = year === firstYear ? Number(first.slice(5, 7)) : 1;
  let end = 12;
  if (year === currentYear) {
    end = Number(today.slice(5, 7));
    if (Number(last.slice(0, 4)) === year) end = Math.max(end, Number(last.slice(5, 7)));
  } else if (year > currentYear) {
    end = Number(last.slice(0, 4)) === year ? Number(last.slice(5, 7)) : 12;
  }
  return { start, end, count: Math.max(1, end - start + 1) };
}

/** Semanas ISO del año que cuentan: también las que no tienen movimientos. */
export function weekSpan(txs, year, today = todayISO()) {
  const weeks = txs.map((tx) => isoWeek(tx.date)).sort((a, b) => a.year - b.year || a.week - b.week);
  const total = isoWeeksInYear(year);
  if (!weeks.length) return { start: 1, end: total, count: total };
  const first = weeks[0];
  const last = weeks[weeks.length - 1];
  const now = isoWeek(today);
  const start = year === first.year ? first.week : 1;
  let end = total;
  if (year === now.year) {
    end = now.week;
    if (last.year === year) end = Math.max(end, last.week);
  } else if (year > now.year) {
    end = last.year === year ? last.week : total;
  }
  return { start, end, count: Math.max(1, end - start + 1) };
}

/** Semanas del año con sus movimientos, de la más reciente a la más antigua, incluidas las vacías. */
export function weeksOfYear(txs, year, today = todayISO()) {
  const span = weekSpan(txs, year, today);
  const buckets = new Map();
  for (const tx of txs) {
    const iso = isoWeek(tx.date);
    if (iso.year !== year) continue;
    if (!buckets.has(iso.week)) buckets.set(iso.week, { ...iso, items: [] });
    buckets.get(iso.week).items.push(tx);
  }
  const jan4 = `${year}-01-04`;
  const week1Monday = isoWeek(jan4).monday;
  const out = [];
  for (let week = span.end; week >= span.start; week--) {
    if (buckets.has(week)) out.push(buckets.get(week));
    else {
      const monday = addDays(week1Monday, (week - 1) * 7);
      out.push({ year, week, monday, sunday: addDays(monday, 6), items: [] });
    }
  }
  return { weeks: out, span };
}

export function frequentConcepts(txs, { today = todayISO(), days = 90, limit = 8 } = {}) {
  const since = addDays(today, -days);
  const pick = (list) => {
    const counts = new Map();
    for (const tx of list) {
      const norm = normalizeConcept(tx.concept);
      if (!norm) continue;
      const cur = counts.get(norm) || { concept: tx.concept, count: 0, latest: '' };
      cur.count++;
      if (tx.date >= cur.latest) {
        cur.latest = tx.date;
        cur.concept = tx.concept;
      }
      counts.set(norm, cur);
    }
    return [...counts.values()].sort((a, b) => b.count - a.count || b.latest.localeCompare(a.latest)).slice(0, limit);
  };
  const recent = pick(txs.filter((tx) => tx.date >= since && tx.date <= today && isExpense(tx.category)));
  if (recent.length >= Math.min(limit, 4)) return recent.map((item) => item.concept);
  return pick(txs.filter((tx) => isExpense(tx.category))).map((item) => item.concept);
}

/** Último importe apuntado para ese concepto (en su moneda), o null. */
export function lastAmountFor(txs, concept) {
  const norm = normalizeConcept(concept);
  if (!norm) return null;
  let best = null;
  for (const tx of txs) {
    if (normalizeConcept(tx.concept) !== norm || tx.amountInput == null) continue;
    const stamp = `${tx.date}#${String(tx.createdAt ?? 0).padStart(16, '0')}`;
    if (!best || stamp > best.stamp) best = { stamp, amountInput: tx.amountInput, currency: tx.currency === 'EUR' ? 'EUR' : 'DKK' };
  }
  return best && { amountInput: best.amountInput, currency: best.currency };
}

export function recurringDate(template, key) {
  const [y, m] = key.split('-').map(Number);
  const day = Math.min(Math.max(1, Number(template.day) || 1), daysInMonth(y, m));
  return `${key}-${String(day).padStart(2, '0')}`;
}

/** Gastos fijos que tocan este mes, ya pasado su día, y que aún no se han apuntado ni omitido. */
export function dueRecurring(settings, today = todayISO()) {
  const key = monthKey(today);
  const done = settings?.recurringDone || {};
  return (settings?.recurring || [])
    .filter((tpl) => done[tpl.id] !== key && recurringDate(tpl, key) <= today)
    .map((tpl) => ({ ...tpl, date: recurringDate(tpl, key), month: key }));
}

export function monthSummary(txs, settings, today = todayISO()) {
  const key = monthKey(today);
  const current = totals(txs.filter((tx) => monthKey(tx.date) === key));
  const previous = [];
  for (let i = 1; i <= 12; i++) previous.push(shiftMonth(key, -i));
  const firstKey = txs.length ? txs.map((tx) => monthKey(tx.date)).sort()[0] : key;
  const used = previous.filter((k) => k >= firstKey);
  const past = totals(txs.filter((tx) => used.includes(monthKey(tx.date))));
  const avgSpent = used.length ? past.spent / used.length : null;
  const budgets = settings?.budgets || {};
  const [y, m] = key.split('-').map(Number);
  const dayFraction = Number(today.slice(8, 10)) / daysInMonth(y, m);
  const budgetRows = CATEGORIES.filter((cat) => cat.kind === 'expense' && budgets[cat.id] > 0).map((cat) => {
    const spent = current.byCat[cat.id] || 0;
    const limit = budgets[cat.id];
    return { id: cat.id, name: cat.name, spent, limit, ratio: spent / limit, pace: dayFraction };
  });
  return {
    key,
    spent: current.spent,
    income: current.income,
    net: current.net,
    avgSpent,
    avgMonths: used.length,
    change: avgSpent ? (current.spent - avgSpent) / avgSpent : null,
    budgets: budgetRows,
  };
}

/** Gasto del año hasta hoy frente al mismo periodo del año anterior. */
export function yearToDate(txs, year, today = todayISO()) {
  const currentYear = Number(today.slice(0, 4));
  const cut = year === currentYear ? today.slice(5) : '12-31';
  const within = (tx, y) => Number(tx.date.slice(0, 4)) === y && tx.date.slice(5) <= cut;
  const now = totals(txs.filter((tx) => within(tx, year)));
  const before = totals(txs.filter((tx) => within(tx, year - 1)));
  const hasBefore = txs.some((tx) => Number(tx.date.slice(0, 4)) === year - 1);
  return {
    spent: now.spent,
    previousSpent: hasBefore ? before.spent : null,
    change: hasBefore && before.spent ? (now.spent - before.spent) / before.spent : null,
    partial: year === currentYear,
  };
}

export function filterTransactions(txs, { text = '', category = '', from = '', to = '' } = {}) {
  const needle = normalizeConcept(text);
  return txs
    .filter((tx) => (!needle || normalizeConcept(tx.concept).includes(needle))
      && (!category || tx.category === category)
      && (!from || tx.date >= from)
      && (!to || tx.date <= to))
    .sort((a, b) => b.date.localeCompare(a.date) || (b.createdAt || 0) - (a.createdAt || 0));
}

/** Entradas que hay que conservar al volver a importar: las creadas en la app y aún no exportadas. */
export function pendingForReimport(txs) {
  return txs
    .filter((tx) => tx.origin === 'app' && !tx.exported)
    .map(({ id, ...rest }) => rest);
}

export function pendingInfo(txs, now = Date.now()) {
  const pending = txs.filter((tx) => tx.origin === 'app' && !tx.exported);
  if (!pending.length) return { count: 0, oldestDays: 0 };
  const oldest = Math.min(...pending.map((tx) => tx.updatedAt ?? tx.createdAt ?? now));
  return { count: pending.length, oldestDays: Math.floor((now - oldest) / 86400000) };
}

function toBase64(bytes) {
  const u8 = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
  let binary = '';
  for (let i = 0; i < u8.length; i += 0x8000) binary += String.fromCharCode(...u8.subarray(i, i + 0x8000));
  return btoa(binary);
}

function fromBase64(text) {
  const binary = atob(text);
  const out = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) out[i] = binary.charCodeAt(i);
  return out;
}

export function makeBackup({ txs, xlsx, info, settings }, now = new Date()) {
  return JSON.stringify({
    app: BACKUP_APP,
    version: BACKUP_VERSION,
    createdAt: now.toISOString(),
    info: info || null,
    settings: settings || {},
    xlsx: xlsx ? toBase64(xlsx) : null,
    txs: txs.map(({ id, ...rest }) => rest),
  });
}

export function readBackup(text) {
  let data;
  try {
    data = JSON.parse(text);
  } catch {
    throw new Error('El archivo no es una copia de seguridad válida.');
  }
  if (!data || data.app !== BACKUP_APP || !Array.isArray(data.txs)) {
    throw new Error('El archivo no es una copia de seguridad de Control de Gastos.');
  }
  if (data.version > BACKUP_VERSION) throw new Error('La copia es de una versión más nueva de la app. Actualízala primero.');
  if (!data.xlsx) throw new Error('La copia no incluye el Excel original.');
  for (const tx of data.txs) {
    if (typeof tx.date !== 'string' || !/^\d{4}-\d{2}-\d{2}$/.test(tx.date) || typeof tx.concept !== 'string' || !Number.isFinite(tx.amountEur)) {
      throw new Error('La copia tiene movimientos dañados.');
    }
  }
  return {
    txs: data.txs,
    xlsx: fromBase64(data.xlsx).buffer,
    info: data.info || null,
    settings: data.settings || {},
    createdAt: data.createdAt || null,
  };
}
