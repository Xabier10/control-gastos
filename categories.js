// Categorías y reglas del libro (Registro). El orden de columnas es el de la hoja.

export const DKK_PER_EUR = 7.433;

export const CATEGORIES = [
  { id: 'alquiler', name: 'Alquiler', short: 'Alquiler', kind: 'expense', col: 'I' },
  { id: 'supermercado', name: 'Supermercado', short: 'Super', kind: 'expense', col: 'K' },
  { id: 'tgtg', name: '2 Good 2 Go', short: '2G2G', kind: 'expense', col: 'M' },
  { id: 'amazon', name: 'Amazon', short: 'Amazon', kind: 'expense', col: 'O' },
  { id: 'gasolina', name: 'Gasolina', short: 'Gasolina', kind: 'expense', col: 'Q' },
  { id: 'luz', name: 'Luz+Energía', short: 'Luz', kind: 'expense', col: 'S' },
  { id: 'agua', name: 'Agua', short: 'Agua', kind: 'expense', col: 'U' },
  { id: 'coche', name: 'Coche', short: 'Coche', kind: 'expense', col: 'W' },
  { id: 'deporte', name: 'Deporte', short: 'Deporte', kind: 'expense', col: 'Y', manual: true },
  { id: 'viajes', name: 'Viajes', short: 'Viajes', kind: 'expense', col: 'AA' },
  { id: 'puntuales', name: 'Puntuales (resto)', short: 'Puntuales', kind: 'expense', col: 'AC' },
  { id: 'salary', name: 'Salary', short: 'Salary', kind: 'income', col: 'AE' },
  { id: 'otros', name: 'Otros ingresos', short: 'Otros', kind: 'income', col: 'AG' },
  { id: 'excluido', name: 'Excluido', short: 'Excluido', kind: 'excluded', col: null },
];

export const FLAG_ORDER = CATEGORIES.filter((c) => c.col).map((c) => c.col);

const COL_TO_ID = Object.fromEntries(CATEGORIES.filter((c) => c.col).map((c) => [c.col, c.id]));
const ID_TO_COL = Object.fromEntries(CATEGORIES.filter((c) => c.col).map((c) => [c.id, c.col]));

export function categoryById(id) {
  return CATEGORIES.find((c) => c.id === id) || null;
}

export function categoryIdForColumn(col) {
  return COL_TO_ID[col] || null;
}

export function columnForCategory(id) {
  return ID_TO_COL[id] || null;
}

export function isExpense(id) {
  return categoryById(id)?.kind === 'expense';
}

export function isIncome(id) {
  return categoryById(id)?.kind === 'income';
}

export function normalizeConcept(value) {
  return String(value || '').trim().replace(/\s+/g, ' ').toLowerCase();
}

export function conceptTokens(norm) {
  const parts = String(norm || '').split(/[^\p{L}\p{N}]+/u).filter((t) => t.length >= 3 && !/^\p{N}+$/u.test(t));
  return [...new Set(parts)];
}

// Reglas vigentes en las filas plantilla (las más recientes del libro).
const SUPER_EXACT = ['Aldi', 'Al Hadi', 'Bilka', 'Eroski', 'Fakta', 'Føtex', 'Lidl', 'Meny', 'Netto', 'Rema 1000', 'Supermercado', 'Superbrugsen', 'Købe ind'];
const VIAJE_SEARCH = ['Uber', 'Parking Billund', 'Vuelo', 'Hotel', 'Tren', 'Bus', 'Viaje'];

function eq(concept, literal) {
  return concept.toLowerCase() === literal.toLowerCase();
}

function has(concept, needle) {
  return concept.toLowerCase().includes(needle.toLowerCase());
}

/** Categoría que darían las reglas de palabras de la plantilla actual, o null si ninguna encaja. */
export function keywordCategory(concept) {
  const c = String(concept || '');
  if (!c) return null;
  if (has(c, 'Alquiler')) return 'alquiler';
  if (SUPER_EXACT.some((name) => eq(c, name)) || has(c, 'Brød')) return 'supermercado';
  if (eq(c, 'Too Good To Go')) return 'tgtg';
  if (has(c, 'Amazon')) return 'amazon';
  if (has(c, 'Gasolina')) return 'gasolina';
  if (eq(c, 'Luz') || eq(c, 'Verdo') || eq(c, 'Norlys')) return 'luz';
  if (eq(c, 'Agua')) return 'agua';
  if (has(c, 'Coche')) return 'coche';
  if (VIAJE_SEARCH.some((name) => has(c, name))) return 'viajes';
  if (eq(c, 'Payslip')) return 'salary';
  if (has(c, 'Revolut') || has(c, 'Bizum')) return 'otros';
  return null;
}

function stripCellRefs(formula) {
  let out = '';
  let inStr = false;
  for (let i = 0; i < formula.length; i++) {
    const ch = formula[i];
    if (ch === '"') {
      inStr = !inStr;
      out += ch;
      continue;
    }
    if (!inStr) {
      const m = formula.slice(i).match(/^(\$?)([A-Z]{1,3})(\$?)(\d+)/);
      if (m) {
        out += m[2];
        i += m[0].length - 1;
        continue;
      }
    }
    out += ch;
  }
  return out;
}

function splitArgs(source) {
  const args = [];
  let depth = 0;
  let cur = '';
  let inStr = false;
  for (let i = 0; i < source.length; i++) {
    const ch = source[i];
    if (ch === '"') {
      inStr = !inStr;
      cur += ch;
      continue;
    }
    if (!inStr && ch === '(') depth++;
    else if (!inStr && ch === ')') depth--;
    else if (!inStr && ch === ',' && depth === 0) {
      args.push(cur.trim());
      cur = '';
      continue;
    }
    cur += ch;
  }
  if (cur.trim()) args.push(cur.trim());
  return args;
}

function evalAtom(atom, concept, flags) {
  const a = atom.trim();
  let m = a.match(/^ISNUMBER\(SEARCH\("([\s\S]*)",E\)\)$/);
  if (m) return concept.toLowerCase().includes(m[1].toLowerCase());
  m = a.match(/^E="([\s\S]*)"$/);
  if (m) return concept.toLowerCase() === m[1].toLowerCase();
  m = a.match(/^E<>"([\s\S]*)"$/);
  if (m) return concept.toLowerCase() !== m[1].toLowerCase();
  m = a.match(/^([A-Z]{1,3})=0$/);
  if (m) return (flags[m[1]] || 0) === 0;
  throw new Error(`Fórmula de categoría no reconocida: ${a}`);
}

/** Evalúa una fórmula de bandera ya desescapada (IF/OR/AND/SEARCH). Devuelve 0 o 1. */
export function evaluateFlagFormula(formula, concept, flags) {
  const flat = stripCellRefs(String(formula || '')).trim();
  if (!flat.startsWith('IF(') || !flat.endsWith(')')) {
    throw new Error(`Fórmula de categoría no reconocida: ${flat}`);
  }
  const parts = splitArgs(flat.slice(3, -1));
  if (parts.length !== 3 || parts[1] !== '1' || parts[2] !== '0') {
    throw new Error(`Fórmula de categoría no reconocida: ${flat}`);
  }
  const cond = parts[0];
  let ok = false;
  if (cond.startsWith('OR(') && cond.endsWith(')')) {
    ok = splitArgs(cond.slice(3, -1)).some((arg) => evalAtom(arg, concept, flags));
  } else if (cond.startsWith('AND(') && cond.endsWith(')')) {
    ok = splitArgs(cond.slice(4, -1)).every((arg) => evalAtom(arg, concept, flags));
  } else {
    ok = evalAtom(cond, concept, flags);
  }
  return ok ? 1 : 0;
}

export function categoryFromFlags(flags) {
  const on = FLAG_ORDER.filter((col) => flags[col] === 1);
  if (!on.length) return 'excluido';
  return COL_TO_ID[on[0]];
}

function stampOf(tx) {
  return `${tx.date || ''}#${String(tx.createdAt ?? 0).padStart(16, '0')}`;
}

function addCount(map, key, category, stamp, dir) {
  if (!key || !category) return;
  let bucket = map.get(key);
  if (!bucket) {
    if (dir < 0) return;
    bucket = new Map();
    map.set(key, bucket);
  }
  let info = bucket.get(category);
  if (!info) {
    if (dir < 0) return;
    info = { count: 0, latest: '' };
    bucket.set(category, info);
  }
  info.count += dir;
  if (dir > 0 && stamp > info.latest) info.latest = stamp;
  if (dir < 0) {
    if (info.count <= 0) bucket.delete(category);
    else if (stamp === info.latest) info.latest = '';
    if (!bucket.size) map.delete(key);
  }
}

export function createIndex() {
  return { byConcept: new Map(), byToken: new Map() };
}

export function observeTransaction(index, tx, dir) {
  const norm = normalizeConcept(tx.concept);
  if (!norm) return;
  const stamp = stampOf(tx);
  addCount(index.byConcept, norm, tx.category, stamp, dir);
  for (const token of conceptTokens(norm)) addCount(index.byToken, token, tx.category, stamp, dir);
}

export function buildIndex(transactions) {
  const index = createIndex();
  for (const tx of transactions) observeTransaction(index, tx, 1);
  return index;
}

function bestCategory(bucket) {
  let best = null;
  let infoBest = null;
  for (const [cat, info] of bucket) {
    if (info.count <= 0) continue;
    if (!infoBest || info.count > infoBest.count || (info.count === infoBest.count && info.latest > infoBest.latest)) {
      best = cat;
      infoBest = info;
    }
  }
  return best;
}

/**
 * 1. Concepto normalizado más frecuente (el más reciente si empatan).
 * 2. Reglas de palabras del Excel.
 * 3. Voto por palabras del historial.
 * 4. Puntuales (resto).
 */
export function suggestCategory(concept, index) {
  const norm = normalizeConcept(concept);
  if (!norm) return 'puntuales';
  if (index) {
    const exact = bestCategory(index.byConcept.get(norm) || new Map());
    if (exact) return exact;
  }
  const rule = keywordCategory(String(concept || '').trim());
  if (rule) return rule;
  if (index) {
    const votes = new Map();
    for (const token of conceptTokens(norm)) {
      const bucket = index.byToken.get(token);
      if (!bucket) continue;
      for (const [cat, info] of bucket) {
        if (info.count <= 0) continue;
        const cur = votes.get(cat) || { count: 0, latest: '' };
        cur.count += info.count;
        if (info.latest > cur.latest) cur.latest = info.latest;
        votes.set(cat, cur);
      }
    }
    const voted = bestCategory(votes);
    if (voted) return voted;
  }
  return 'puntuales';
}
