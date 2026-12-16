import { unzipSync, zipSync, strFromU8, strToU8 } from './vendor/fflate.js';
import {
  DKK_PER_EUR,
  FLAG_ORDER,
  categoryFromFlags,
  columnForCategory,
  evaluateFlagFormula,
} from './categories.js';

const SHEET = 'xl/worksheets/sheet1.xml';
const MONTHLY = 'xl/worksheets/sheet3.xml';
const CALC_REL = '<Relationship Id="rId8" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain" Target="calcChain.xml"/>';
const CALC_CT = '<Override PartName="/xl/calcChain.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"/>';

export { DKK_PER_EUR };

export function dateToSerial(iso) {
  const [y, m, d] = String(iso).split('-').map(Number);
  const utc = Date.UTC(y, m - 1, d);
  const epoch = Date.UTC(1899, 11, 30);
  return Math.round((utc - epoch) / 86400000);
}

export function serialToDate(serial) {
  const epoch = Date.UTC(1899, 11, 30);
  const dt = new Date(epoch + Math.round(Number(serial)) * 86400000);
  const y = dt.getUTCFullYear();
  const m = String(dt.getUTCMonth() + 1).padStart(2, '0');
  const d = String(dt.getUTCDate()).padStart(2, '0');
  return `${y}-${m}-${d}`;
}

export function isoWeek(isoDate) {
  const [y, m, d] = String(isoDate).split('-').map(Number);
  const date = new Date(Date.UTC(y, m - 1, d));
  const day = date.getUTCDay() || 7;
  const thursday = new Date(date);
  thursday.setUTCDate(date.getUTCDate() + 4 - day);
  const isoYear = thursday.getUTCFullYear();
  const jan4 = new Date(Date.UTC(isoYear, 0, 4));
  const jan4Day = jan4.getUTCDay() || 7;
  const week1Monday = new Date(jan4);
  week1Monday.setUTCDate(jan4.getUTCDate() - jan4Day + 1);
  const monday = new Date(date);
  monday.setUTCDate(date.getUTCDate() - day + 1);
  const week = Math.round((monday - week1Monday) / 86400000 / 7) + 1;
  const sunday = new Date(monday);
  sunday.setUTCDate(monday.getUTCDate() + 6);
  const fmt = (dt) => {
    const yy = dt.getUTCFullYear();
    const mm = String(dt.getUTCMonth() + 1).padStart(2, '0');
    const dd = String(dt.getUTCDate()).padStart(2, '0');
    return `${yy}-${mm}-${dd}`;
  };
  return { year: isoYear, week, monday: fmt(monday), sunday: fmt(sunday) };
}

function unescapeXml(value) {
  return String(value).replace(/&(#x?[0-9a-fA-F]+|[a-zA-Z]+);/g, (all, ent) => {
    if (ent[0] === '#') {
      const cp = ent[1] === 'x' || ent[1] === 'X' ? parseInt(ent.slice(2), 16) : parseInt(ent.slice(1), 10);
      return String.fromCodePoint(cp);
    }
    const named = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };
    return named[ent] || all;
  });
}

function escapeXml(value) {
  return String(value).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

function round4(n) {
  return Math.round((Number(n) + Number.EPSILON) * 10000) / 10000;
}

function formatExcelNumber(n) {
  if (!Number.isFinite(n)) throw new Error('Importe no válido');
  const rounded = Math.round(n * 1e8) / 1e8;
  if (Object.is(rounded, -0)) return '0';
  return String(rounded);
}

function colIndex(col) {
  let n = 0;
  for (let i = 0; i < col.length; i++) n = n * 26 + (col.charCodeAt(i) - 64);
  return n;
}

function shiftFormula(formula, fromRow, toRow) {
  const delta = toRow - fromRow;
  if (!delta) return formula;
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
        const num = m[4];
        const next = m[3] === '$' ? num : String(Number(num) + delta);
        out += `${m[1]}${m[2]}${m[3]}${next}`;
        i += m[0].length - 1;
        continue;
      }
    }
    out += ch;
  }
  return out;
}

function parseSharedStrings(xml) {
  const strings = [];
  const re = /<si\b[^>]*>([\s\S]*?)<\/si>/g;
  let m;
  while ((m = re.exec(xml))) {
    const parts = [...m[1].matchAll(/<t\b[^>]*>([\s\S]*?)<\/t>/g)].map((t) => unescapeXml(t[1]));
    strings.push(parts.join(''));
  }
  return strings;
}

function indexRows(xml) {
  const rows = [];
  const re = /<row r="(\d+)"[^>]*>[\s\S]*?<\/row>/g;
  let m;
  while ((m = re.exec(xml))) {
    rows.push({ row: Number(m[1]), start: m.index, end: m.index + m[0].length, text: m[0] });
  }
  return rows;
}

function parseMasters(xml) {
  const map = new Map();
  const re = /<f t="shared" ref="([A-Z]+)(\d+):([A-Z]+)(\d+)" si="(\d+)">([\s\S]*?)<\/f>/g;
  let m;
  while ((m = re.exec(xml))) {
    map.set(m[5], {
      col: m[1],
      r1: Number(m[2]),
      r2: Number(m[4]),
      si: m[5],
      formula: unescapeXml(m[6]),
      formulaRaw: m[6],
    });
  }
  return map;
}

function extractCell(rowXml, col, row) {
  const re = new RegExp(`<c r="${col}${row}"([^>]*?)(?:/>|>([\\s\\S]*?)</c>)`);
  const m = rowXml.match(re);
  if (!m) return null;
  const selfClosing = m[0].endsWith('/>');
  return { raw: m[0], attrs: m[1] || '', inner: selfClosing ? null : (m[2] ?? ''), selfClosing };
}

function replaceRaw(rowXml, raw, next) {
  const i = rowXml.indexOf(raw);
  if (i < 0) throw new Error('No se encontró la celda a sustituir');
  return rowXml.slice(0, i) + next + rowXml.slice(i + raw.length);
}

function cellSpans(rowXml) {
  const re = /<c r="([A-Z]+)(\d+)"([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g;
  const spans = [];
  let m;
  while ((m = re.exec(rowXml))) {
    const selfClosing = m[0].endsWith('/>');
    spans.push({
      col: m[1],
      row: Number(m[2]),
      attrs: m[3] || '',
      inner: selfClosing ? null : (m[4] ?? ''),
      raw: m[0],
      selfClosing,
    });
  }
  return spans;
}

function insertCell(rowXml, col, row, cellXml) {
  const spans = cellSpans(rowXml);
  const target = colIndex(col);
  let insertAt = rowXml.indexOf('>') + 1;
  for (const span of spans) {
    if (colIndex(span.col) < target) insertAt = rowXml.indexOf(span.raw) + span.raw.length;
    else break;
  }
  return rowXml.slice(0, insertAt) + cellXml + rowXml.slice(insertAt);
}

function upsertCell(rowXml, col, row, cellXml) {
  const existing = extractCell(rowXml, col, row);
  if (!existing) return insertCell(rowXml, col, row, cellXml);
  return replaceRaw(rowXml, existing.raw, cellXml);
}

function stripType(attrs) {
  return attrs.replace(/\s*t="[^"]*"/g, '');
}

function valueOf(cell) {
  if (!cell || cell.inner == null) return null;
  const m = cell.inner.match(/<v>([^<]*)<\/v>/);
  return m ? m[1] : null;
}

function formulaOf(cell) {
  if (!cell || cell.inner == null) return null;
  const m = cell.inner.match(/<f([^>]*)(?:\/>|>([\s\S]*?)<\/f>)/);
  if (!m) return null;
  return { attrs: m[1] || '', body: m[2] != null ? unescapeXml(m[2]) : null, bodyRaw: m[2] || null };
}

function conceptOf(cell, strings) {
  if (!cell) return null;
  const attrs = cell.attrs || '';
  if (attrs.includes('t="s"')) {
    const v = valueOf(cell);
    return v != null ? strings[Number(v)] ?? null : null;
  }
  if (attrs.includes('t="inlineStr"') || (cell.inner || '').includes('<is>')) {
    const parts = [...(cell.inner || '').matchAll(/<t\b[^>]*>([\s\S]*?)<\/t>/g)].map((m) => unescapeXml(m[1]));
    if (parts.length) return parts.join('');
  }
  return null;
}

function evalArith(expr) {
  if (!/^[\d.+\-*/()\s]+$/.test(expr)) return null;
  const tokens = expr.match(/\d+\.?\d*|\.\d+|[()+\-*/]/g);
  if (!tokens || tokens.join('') !== expr.replace(/\s+/g, '')) return null;
  let i = 0;
  function parseExpr() {
    let value = parseTerm();
    while (tokens[i] === '+' || tokens[i] === '-') {
      const op = tokens[i++];
      const rhs = parseTerm();
      value = op === '+' ? value + rhs : value - rhs;
    }
    return value;
  }
  function parseTerm() {
    let value = parseFactor();
    while (tokens[i] === '*' || tokens[i] === '/') {
      const op = tokens[i++];
      const rhs = parseFactor();
      value = op === '*' ? value * rhs : value / rhs;
    }
    return value;
  }
  function parseFactor() {
    if (tokens[i] === '+') {
      i++;
      return parseFactor();
    }
    if (tokens[i] === '-') {
      i++;
      return -parseFactor();
    }
    if (tokens[i] === '(') {
      i++;
      const value = parseExpr();
      if (tokens[i] !== ')') return NaN;
      i++;
      return value;
    }
    const num = Number(tokens[i++]);
    return num;
  }
  const value = parseExpr();
  if (i !== tokens.length || !Number.isFinite(value)) return null;
  return value;
}

class SheetEditor {
  constructor(xml) {
    this.xml = xml;
    this.rowList = indexRows(xml);
    this.rowMap = new Map(this.rowList.map((row) => [row.row, row]));
    this.working = new Map();
    this.masters = parseMasters(xml);
    this.originalMasters = parseMasters(xml);
    this.originalMax = this.rowList.length ? this.rowList[this.rowList.length - 1].row : 1;
    let maxSi = 0;
    for (const m of xml.matchAll(/\bsi="(\d+)"/g)) maxSi = Math.max(maxSi, Number(m[1]));
    this.nextSi = maxSi + 1;
  }

  text(row) {
    if (this.working.has(row)) return this.working.get(row);
    const info = this.rowMap.get(row);
    return info ? info.text : null;
  }

  set(row, text) {
    this.working.set(row, text);
  }

  findMaster(si) {
    const re = new RegExp(`<f t="shared" ref="([A-Z]+)(\\d+):([A-Z]+)(\\d+)" si="${si}">([\\s\\S]*?)</f>`);
    const rows = new Set([...this.rowMap.keys(), ...this.working.keys()]);
    for (const row of [...rows].sort((a, b) => a - b)) {
      const text = this.text(row);
      if (!text) continue;
      const m = text.match(re);
      if (m) {
        return {
          col: m[1],
          r1: Number(m[2]),
          r2: Number(m[4]),
          formulaRaw: m[5],
          formula: unescapeXml(m[5]),
        };
      }
    }
    return this.originalMasters.get(String(si)) || null;
  }

    expandedFormula(col, row) {
    const cell = extractCell(this.text(row), col, row);
    const formula = formulaOf(cell);
    if (!formula) return null;
    if (!formula.attrs.includes('t="shared"')) return formula.body;
    if (formula.body != null && formula.attrs.includes('ref="')) return formula.body;
    const si = (formula.attrs.match(/si="(\d+)"/) || [])[1];
    const master = si ? this.masters.get(si) : null;
    if (!master) return null;
    return shiftFormula(master.formula, master.r1, row);
  }

  rowHasShared(col, row, si) {
    const text = this.text(row);
    if (!text) return false;
    const cell = extractCell(text, col, row);
    if (!cell || !cell.inner) return false;
    return cell.inner.includes('t="shared"') && cell.inner.includes(`si="${si}"`);
  }

  detachShared(col, row) {
    const text = this.text(row);
    const cell = extractCell(text, col, row);
    const formula = formulaOf(cell);
    if (!formula || !formula.attrs.includes('t="shared"')) return;
    const si = (formula.attrs.match(/si="(\d+)"/) || [])[1];
    const refM = formula.attrs.match(/ref="([A-Z]+)(\d+):([A-Z]+)(\d+)"/);
    let r1;
    let r2;
    let formulaRaw;
    let colLetter = col;
    if (refM && formula.bodyRaw != null) {
      colLetter = refM[1];
      r1 = Number(refM[2]);
      r2 = Number(refM[4]);
      formulaRaw = formula.bodyRaw;
    } else {
      const master = this.findMaster(si);
      if (!master) throw new Error(`Falta la fórmula compartida ${si}`);
      colLetter = master.col;
      r1 = master.r1;
      r2 = master.r2;
      formulaRaw = master.formulaRaw;
    }
    const members = [];
    for (let r = r1; r <= r2; r++) {
      if (r === row) continue;
      if (this.rowHasShared(colLetter, r, si)) members.push(r);
    }
    const runs = [];
    for (const r of members) {
      const last = runs[runs.length - 1];
      if (last && last[last.length - 1] === r - 1) last.push(r);
      else runs.push([r]);
    }
    const oldRef = `${colLetter}${r1}:${colLetter}${r2}`;
    if (!runs.length) {
      this.masters.delete(si);
      return;
    }
    runs.forEach((run, index) => {
      const start = run[0];
      const end = run[run.length - 1];
      const newRef = `${colLetter}${start}:${colLetter}${end}`;
      const useSi = index === 0 ? si : String(this.nextSi++);
      const shifted = shiftFormula(formulaRaw, r1, start);
      this.masters.set(useSi, {
        col: colLetter,
        r1: start,
        r2: end,
        si: useSi,
        formula: unescapeXml(shifted),
        formulaRaw: shifted,
      });
      if (index === 0 && start === r1) {
        if (newRef !== oldRef) this.replaceRef(start, colLetter, oldRef, newRef);
        return;
      }
      this.promoteMaster(start, colLetter, useSi, newRef, shifted);
      if (useSi !== si) {
        for (const r of run.slice(1)) this.replaceSi(r, colLetter, si, useSi);
      }
    });
  }

  replaceRef(row, col, oldRef, newRef) {
    const text = this.text(row);
    const cell = extractCell(text, col, row);
    if (!cell || !cell.raw.includes(`ref="${oldRef}"`)) throw new Error(`No está la referencia ${oldRef}`);
    this.set(row, replaceRaw(text, cell.raw, cell.raw.replace(`ref="${oldRef}"`, `ref="${newRef}"`)));
  }

  replaceSi(row, col, oldSi, newSi) {
    const text = this.text(row);
    const cell = extractCell(text, col, row);
    if (!cell) return;
    const next = cell.raw.replace(`si="${oldSi}"`, `si="${newSi}"`);
    this.set(row, replaceRaw(text, cell.raw, next));
  }

  promoteMaster(row, col, si, ref, formulaRaw) {
    const text = this.text(row);
    const cell = extractCell(text, col, row);
    const attrs = cell ? cell.attrs : ' s="8"';
    const next = `<c r="${col}${row}"${attrs}><f t="shared" ref="${ref}" si="${si}">${formulaRaw}</f></c>`;
    this.set(row, cell ? replaceRaw(text, cell.raw, next) : insertCell(text, col, row, next));
  }

  setNumber(row, col, value, fallbackStyle) {
    const text = this.text(row);
    const existing = extractCell(text, col, row);
    let attrs = existing ? stripType(existing.attrs) : ` s="${fallbackStyle}"`;
    if (!/ s="/.test(attrs) && fallbackStyle) attrs += ` s="${fallbackStyle}"`;
    if (attrs && !attrs.startsWith(' ')) attrs = ` ${attrs}`;
    const cell = `<c r="${col}${row}"${attrs}><v>${formatExcelNumber(value)}</v></c>`;
    this.set(row, upsertCell(text, col, row, cell));
  }

  setInline(row, col, value) {
    const text = this.text(row);
    const preserve = /^\s|\s$|\s{2}|\n|\t/.test(value) ? ' xml:space="preserve"' : '';
    const cell = `<c r="${col}${row}" t="inlineStr"><is><t${preserve}>${escapeXml(value)}</t></is></c>`;
    this.set(row, upsertCell(text, col, row, cell));
  }

  setExplicitFormula(row, col, formula, fallbackStyle) {
    const text = this.text(row);
    const existing = extractCell(text, col, row);
    if (existing && formulaOf(existing)?.attrs.includes('t="shared"')) this.detachShared(col, row);
    const current = this.text(row);
    const cellNow = extractCell(current, col, row);
    let attrs = cellNow ? stripType(cellNow.attrs) : ` s="${fallbackStyle}"`;
    if (!/ s="/.test(attrs) && fallbackStyle) attrs += ` s="${fallbackStyle}"`;
    if (attrs && !attrs.startsWith(' ')) attrs = ` ${attrs}`;
    const cell = `<c r="${col}${row}"${attrs}><f>${escapeXml(formula)}</f></c>`;
    this.set(row, upsertCell(current, col, row, cell));
  }

  removeCell(row, col) {
    const text = this.text(row);
    const existing = extractCell(text, col, row);
    if (!existing) return;
    this.set(row, replaceRaw(text, existing.raw, ''));
  }

  writeFlag(row, col, value) {
    const cell = extractCell(this.text(row), col, row);
    const formula = formulaOf(cell);
    if (formula?.attrs.includes('t="shared"') || (formula && !formula.attrs.includes('t="shared"'))) {
      if (formula.attrs.includes('t="shared"')) this.detachShared(col, row);
    }
    this.setNumber(row, col, value, '8');
  }
}

function numericSpec(editor, col, row) {
  const cell = extractCell(editor.text(row), col, row);
  if (!cell) return { kind: 'absent' };
  const formula = formulaOf(cell);
  if (formula) {
    if (formula.body != null && !formula.attrs.includes('t="shared"')) return { kind: 'formula', formula: formula.body };
    const expanded = editor.expandedFormula(col, row);
    if (expanded) return { kind: 'formula', formula: expanded };
  }
  const attrs = cell.attrs || '';
  if (attrs.includes('t="s"') || attrs.includes('t="inlineStr"') || attrs.includes('t="str"')) return { kind: 'absent' };
  const raw = valueOf(cell);
  if (raw == null || raw === '') return { kind: 'empty' };
  const value = Number(raw);
  return Number.isFinite(value) ? { kind: 'number', value } : { kind: 'empty' };
}

function resolveNumeric(spec, refs) {
  if (!spec || spec.kind === 'absent' || spec.kind === 'empty') return null;
  if (spec.kind === 'number') return spec.value;
  if (evalArith(spec.formula) != null && !/[A-Z]/.test(spec.formula)) return evalArith(spec.formula);
  const replaced = spec.formula.replace(/(\$?)([A-Z]{1,3})(\$?)(\d+)/g, (all, _a, col) => {
    if (refs[col] == null) return all;
    return `(${refs[col]})`;
  });
  return evalArith(replaced);
}

function dependsOn(spec, col) {
  return spec?.kind === 'formula' && new RegExp(`\\b${col}\\d+`).test(spec.formula);
}

function amountOfRow(editor, row) {
  const fSpec = numericSpec(editor, 'F', row);
  const gSpec = numericSpec(editor, 'G', row);
  const hSpec = numericSpec(editor, 'H', row);
  const refs = {};
  refs.F = resolveNumeric(fSpec, refs);
  if (!dependsOn(gSpec, 'H')) refs.G = resolveNumeric(gSpec, refs);
  if (refs.G == null && dependsOn(hSpec, 'G')) refs.G = 0;
  refs.H = resolveNumeric(hSpec, refs);
  if (refs.G == null) refs.G = resolveNumeric(gSpec, refs);
  if (refs.H == null && dependsOn(hSpec, 'G')) {
    refs.G = 0;
    refs.H = resolveNumeric(hSpec, refs);
  }
  let currency = 'EUR';
  let amountInput = refs.H;
  if (hSpec.kind === 'formula' && /^G\d+\/7\.4/.test(hSpec.formula)) {
    currency = 'DKK';
    amountInput = refs.G ?? 0;
  } else if (refs.H == null && refs.G != null) {
    currency = 'DKK';
    amountInput = refs.G;
    refs.H = refs.G / DKK_PER_EUR;
  }
  return {
    amountEur: refs.H == null ? null : round4(refs.H),
    amountInput: amountInput == null ? null : round4(amountInput),
    currency,
  };
}

function flagsOfRow(editor, row, concept) {
  const flags = {};
  for (const col of FLAG_ORDER) {
    if (col === 'AC') continue;
    const formula = editor.expandedFormula(col, row);
    if (formula) flags[col] = evaluateFlagFormula(formula, concept, flags);
    else {
      const cell = extractCell(editor.text(row), col, row);
      const raw = valueOf(cell);
      flags[col] = raw != null && Number(raw) ? 1 : 0;
    }
  }
  const acFormula = editor.expandedFormula('AC', row);
  if (acFormula) flags.AC = evaluateFlagFormula(acFormula, concept, flags);
  else {
    const cell = extractCell(editor.text(row), 'AC', row);
    const raw = valueOf(cell);
    flags.AC = raw != null && Number(raw) ? 1 : 0;
  }
  return flags;
}

function flagsWithForced(editor, row, concept, forced) {
  const flags = {};
  for (const col of FLAG_ORDER) {
    if (col === 'AC') continue;
    if (Object.prototype.hasOwnProperty.call(forced, col)) {
      flags[col] = forced[col];
      continue;
    }
    const formula = editor.expandedFormula(col, row);
    if (formula) flags[col] = evaluateFlagFormula(formula, concept, flags);
    else {
      const cell = extractCell(editor.text(row), col, row);
      const raw = valueOf(cell);
      flags[col] = raw != null && Number(raw) ? 1 : 0;
    }
  }
  if (Object.prototype.hasOwnProperty.call(forced, 'AC')) flags.AC = forced.AC;
  else {
    const formula = editor.expandedFormula('AC', row);
    flags.AC = formula ? evaluateFlagFormula(formula, concept, flags) : 0;
  }
  return flags;
}

function overridesFor(editor, row, concept, categoryId) {
  const desired = columnForCategory(categoryId);
  const forced = {};
  const current = () => flagsWithForced(editor, row, concept, forced);
  if (!desired) {
    for (const col of FLAG_ORDER) {
      if (current()[col] === 1) forced[col] = 0;
    }
    return forced;
  }
  if (current()[desired] !== 1) forced[desired] = 1;
  for (let guard = 0; guard < FLAG_ORDER.length + 1; guard++) {
    const flags = current();
    let changed = false;
    for (const col of FLAG_ORDER) {
      if (col !== desired && flags[col] === 1 && forced[col] !== 0) {
        forced[col] = 0;
        changed = true;
      }
    }
    if (flags[desired] !== 1) {
      forced[desired] = 1;
      changed = true;
    }
    if (!changed && flags[desired] === 1) break;
  }
  return forced;
}

function hasConcept(rowXml, row) {
  const cell = extractCell(rowXml, 'E', row);
  if (!cell || cell.inner == null) return false;
  if ((cell.attrs || '').includes('t="s"') && valueOf(cell) != null) return true;
  if ((cell.attrs || '').includes('t="inlineStr"') || cell.inner.includes('<t')) return true;
  return false;
}

function retargetCell(span, newRow, masters) {
  const col = span.col;
  const attrs = span.attrs || '';
  if (span.inner == null) return `<c r="${col}${newRow}"${attrs}/>`;
  const parsed = formulaOf({ attrs, inner: span.inner });
  if (!parsed) return `<c r="${col}${newRow}"${attrs}>${span.inner}</c>`;
  let raw = parsed.bodyRaw;
  if (parsed.attrs.includes('t="shared"')) {
    if (raw == null) {
      const si = (parsed.attrs.match(/si="(\d+)"/) || [])[1];
      const master = masters.get(si);
      if (!master) throw new Error(`No se puede clonar la fórmula ${si}`);
      raw = shiftFormula(master.formulaRaw, master.r1, newRow);
    } else {
      const from = Number((parsed.attrs.match(/ref="[A-Z]+(\d+):/) || [])[1] || span.row);
      raw = shiftFormula(raw, from, newRow);
    }
    return `<c r="${col}${newRow}"${attrs}><f>${raw}</f></c>`;
  }
  raw = shiftFormula(raw, span.row, newRow);
  return `<c r="${col}${newRow}"${attrs}><f>${raw}</f></c>`;
}

function cloneTemplate(editor, newRow) {
  const srcText = editor.rowMap.get(editor.originalMax).text;
  const open = srcText.match(/^<row r="\d+"([^>]*)>/);
  if (!open) throw new Error('Fila plantilla ilegible');
  let body = '';
  for (const span of cellSpans(srcText)) body += retargetCell(span, newRow, editor.originalMasters);
  return `<row r="${newRow}"${open[1]}>${body}</row>`;
}

function fillEntry(editor, row, entry) {
  const concept = String(entry.concept || '').trim();
  const currency = entry.currency === 'EUR' ? 'EUR' : 'DKK';
  const input = Number(entry.amountInput);
  const category = entry.category || 'puntuales';
  const forced = overridesFor(editor, row, concept, category);
  editor.setNumber(row, 'B', dateToSerial(entry.date), '2');
  editor.setInline(row, 'E', concept);
  if (currency === 'DKK') {
    editor.setNumber(row, 'G', input, '14');
    const expanded = editor.expandedFormula('H', row);
    if (expanded !== `G${row}/7.433`) editor.setExplicitFormula(row, 'H', `G${row}/7.433`, '7');
  } else {
    editor.removeCell(row, 'G');
    const existing = extractCell(editor.text(row), 'H', row);
    if (existing && formulaOf(existing)?.attrs.includes('t="shared"')) editor.detachShared('H', row);
    editor.setNumber(row, 'H', input, '7');
  }
  for (const [col, value] of Object.entries(forced)) editor.writeFlag(row, col, value);
}

function serialize(editor, clones) {
  let xml = '';
  let cursor = 0;
  for (const info of editor.rowList) {
    if (!editor.working.has(info.row)) continue;
    xml += editor.xml.slice(cursor, info.start);
    xml += editor.working.get(info.row);
    cursor = info.end;
  }
  xml += editor.xml.slice(cursor);
  if (clones.length) {
    const chunk = clones.map((row) => editor.working.get(row)).join('');
    const idx = xml.lastIndexOf('</sheetData>');
    if (idx < 0) throw new Error('Falta sheetData');
    xml = xml.slice(0, idx) + chunk + xml.slice(idx);
    xml = xml.replace(/ref="([A-Z]+)(\d+):([A-Z]+)(\d+)"/g, (all, c1, r1, c2, r2) => {
      if (c1 === c2 && Number(r2) > editor.originalMax && Number(r1) <= editor.originalMax) {
        return `ref="${c1}${r1}:${c2}${editor.originalMax}"`;
      }
      return all;
    });
    xml = xml.replace(/<dimension ref="([A-Z]+)(\d+):([A-Z]+)(\d+)"\/>/, (all, c1, r1, c2, r2) => {
      const end = Math.max(Number(r2), clones[clones.length - 1]);
      if (end === Number(r2)) return all;
      return `<dimension ref="${c1}${r1}:${c2}${end}"/>`;
    });
  }
  return xml;
}

/** Quita de un texto de fila los datos (fecha, concepto, importes y banderas manuales); las fórmulas se quedan. */
function blankRow(editor, row) {
  for (const col of ['B', 'E', 'G']) editor.removeCell(row, col);
  const h = extractCell(editor.text(row), 'H', row);
  if (h && !formulaOf(h)) editor.removeCell(row, 'H');
  for (const col of FLAG_ORDER) {
    const cell = extractCell(editor.text(row), col, row);
    if (cell && !formulaOf(cell) && Number(valueOf(cell))) editor.setNumber(row, col, 0, '8');
  }
}

/** Texto de la fila con sus fórmulas compartidas convertidas en fórmulas propias, ya en la fila `toRow`. */
function rebuildRow(text, toRow, masters) {
  const open = text.match(/^<row r="\d+"([^>]*)>/);
  if (!open) throw new Error('Fila ilegible');
  let body = '';
  for (const span of cellSpans(text)) body += retargetCell(span, toRow, masters);
  return `<row r="${toRow}"${open[1]}>${body}</row>`;
}

/** Fila vacía con las fórmulas de la fila plantilla (la última del libro). */
function emptyTemplateRow(editor, row) {
  editor.set(row, cloneTemplate(editor, row));
  blankRow(editor, row);
}

function dateOfRow(rowXml, row) {
  const serial = valueOf(extractCell(rowXml, 'B', row));
  return serial == null ? null : serialToDate(Number(serial));
}

/**
 * Coloca las entradas en orden cronológico. Cada una va justo después del último movimiento con
 * fecha igual o anterior; si ahí no hay una fila libre, bajan una fila los movimientos siguientes
 * hasta el próximo hueco (o se añade una fila al final). Las filas de `clearRows` se vacían en su sitio.
 */
function fillSheet(xml, entries, clearRows = []) {
  if (!entries.length && !clearRows.length) return { xml, lastRow: null };
  const editor = new SheetEditor(xml);
  const cleared = new Set(clearRows);
  const slots = [];
  let lastDate = '';
  for (const info of editor.rowList) {
    if (info.row < 2) continue;
    if (!cleared.has(info.row) && hasConcept(info.text, info.row)) {
      lastDate = dateOfRow(info.text, info.row) || lastDate;
      slots.push({ row: info.row, item: { kind: 'orig', row: info.row, date: lastDate } });
    } else slots.push({ row: info.row, item: null });
  }
  const sorted = [...entries].sort((a, b) => String(a.date).localeCompare(String(b.date))
    || (a.createdAt || 0) - (b.createdAt || 0) || (a.id || 0) - (b.id || 0));
  for (const entry of sorted) {
    const date = String(entry.date);
    let k = -1;
    for (let i = slots.length - 1; i >= 0; i--) {
      if (slots[i].item && slots[i].item.date <= date) {
        k = i + 1;
        break;
      }
    }
    if (k < 0) {
      k = slots.findIndex((slot) => slot.item);
      if (k < 0) k = 0;
      else if (k > 0 && !slots[k - 1].item) k -= 1;
    }
    let free = slots.findIndex((slot, i) => i >= k && !slot.item);
    if (free < 0) {
      const lastRow = slots.length ? slots[slots.length - 1].row : 1;
      slots.push({ row: Math.max(lastRow, editor.originalMax) + 1, item: null, clone: true });
      free = slots.length - 1;
    }
    for (let i = free; i > k; i--) slots[i].item = slots[i - 1].item;
    slots[k].item = { kind: 'new', entry, date };
  }

  // Qué filas cambian: las que reciben otra cosa o se vacían. Las libres que reciben una entrada se rellenan en su sitio.
  const originallyData = (row) => cleared.has(row) || (editor.rowMap.has(row) && hasConcept(editor.rowMap.get(row).text, row));
  const plan = slots.map((slot) => {
    const { row, item } = slot;
    if (slot.clone) return { row, action: item.kind === 'orig' ? 'move' : 'new', item };
    if (item?.kind === 'orig') return { row, action: item.row === row ? 'keep' : 'move', item };
    if (item?.kind === 'new') return { row, action: originallyData(row) ? 'new' : 'fill', item };
    return { row, action: originallyData(row) ? 'empty' : 'keep' };
  });
  const rebuilt = new Set(plan.filter((step) => ['move', 'new', 'empty'].includes(step.action) && editor.rowMap.has(step.row)).map((step) => step.row));
  const moved = new Set(plan.filter((step) => step.action === 'move').map((step) => step.item.row));
  // Copia de las filas que se mueven, antes de tocar nada.
  const snapshot = new Map();
  for (const row of moved) snapshot.set(row, rebuildRow(editor.text(row), row, editor.originalMasters));
  // Las filas que se reescriben dejan sus grupos de fórmulas compartidas sin romper los de las demás.
  for (const row of [...rebuilt].sort((a, b) => a - b)) {
    for (const span of cellSpans(editor.text(row))) {
      const formula = formulaOf(span);
      if (formula?.attrs.includes('t="shared"')) editor.detachShared(span.col, row);
    }
    editor.set(row, rebuildRow(editor.rowMap.get(row).text, row, editor.originalMasters));
  }
  const clones = [];
  for (const step of plan) {
    if (step.action === 'keep') continue;
    if (!editor.rowMap.has(step.row)) clones.push(step.row);
    if (step.action === 'move') editor.set(step.row, rebuildRow(snapshot.get(step.item.row), step.row, editor.originalMasters));
    else if (step.action === 'empty') emptyTemplateRow(editor, step.row);
    else if (step.action === 'new') {
      emptyTemplateRow(editor, step.row);
      fillEntry(editor, step.row, step.item.entry);
    } else if (step.action === 'fill') fillEntry(editor, step.row, step.item.entry);
  }
  const used = plan.filter((step) => step.item);
  const lastRow = used.length ? used[used.length - 1].row : null;
  return { xml: serialize(editor, clones), lastRow };
}

function extendMonthlyEnd(xml, lastRow) {
  const m = xml.match(/<c r="Y72"><v>(\d+)<\/v><\/c>/);
  if (!m) throw new Error('No está la celda de fin de 2026 en Resumen Monthly');
  const current = Number(m[1]);
  if (lastRow <= current) return xml;
  return xml.replace(m[0], `<c r="Y72"><v>${lastRow}</v></c>`);
}

export function parseWorkbook(buffer) {
  const files = unzipSync(new Uint8Array(buffer));
  const strings = parseSharedStrings(strFromU8(files['xl/sharedStrings.xml']));
  const sheet = strFromU8(files[SHEET]);
  const editor = new SheetEditor(sheet);
  const transactions = [];
  const stats = { multiFlag: 0, excluded: 0, byCategory: {} };
  for (const info of editor.rowList) {
    if (info.row < 2) continue;
    const rowXml = info.text;
    const concept = conceptOf(extractCell(rowXml, 'E', info.row), strings);
    if (concept == null || concept === '') continue;
    const dateCell = extractCell(rowXml, 'B', info.row);
    const serial = valueOf(dateCell);
    if (serial == null) continue;
    const money = amountOfRow(editor, info.row);
    if (money.amountEur == null) continue;
    const flags = flagsOfRow(editor, info.row, concept);
    const on = FLAG_ORDER.filter((col) => flags[col] === 1);
    if (on.length > 1) stats.multiFlag++;
    const category = categoryFromFlags(flags);
    if (category === 'excluido') stats.excluded++;
    stats.byCategory[category] = (stats.byCategory[category] || 0) + 1;
    transactions.push({
      date: serialToDate(serial),
      concept,
      amountEur: money.amountEur,
      amountInput: money.amountInput,
      currency: money.currency,
      category,
      origin: 'import',
      exported: true,
      createdAt: info.row,
      excelRow: info.row,
    });
  }
  stats.count = transactions.length;
  return { transactions, stats };
}

/**
 * Escribe las entradas de la app sobre una copia del libro. `clearRows` son filas del Registro
 * que se han editado o borrado en la app: se vacían antes y pueden reutilizarse.
 */
export function exportWorkbook(buffer, entries, clearRows = []) {
  const files = unzipSync(new Uint8Array(buffer));
  const filled = fillSheet(strFromU8(files[SHEET]), entries || [], clearRows || []);
  files[SHEET] = strToU8(filled.xml);
  if (filled.lastRow != null) {
    const monthly = strFromU8(files[MONTHLY]);
    const next = extendMonthlyEnd(monthly, filled.lastRow);
    if (next !== monthly) files[MONTHLY] = strToU8(next);
  }
  delete files['xl/calcChain.xml'];
  const ctName = '[Content_Types].xml';
  const relName = 'xl/_rels/workbook.xml.rels';
  let ct = strFromU8(files[ctName]);
  if (ct.includes(CALC_CT)) ct = ct.replace(CALC_CT, '');
  files[ctName] = strToU8(ct);
  let rels = strFromU8(files[relName]);
  if (rels.includes(CALC_REL)) rels = rels.replace(CALC_REL, '');
  files[relName] = strToU8(rels);
  let workbook = strFromU8(files['xl/workbook.xml']);
  if (!workbook.includes('fullCalcOnLoad="1"')) {
    if (workbook.includes('<calcPr ')) workbook = workbook.replace('<calcPr ', '<calcPr fullCalcOnLoad="1" ');
    else workbook = workbook.replace('</workbook>', '<calcPr fullCalcOnLoad="1"/></workbook>');
    files['xl/workbook.xml'] = strToU8(workbook);
  }
  return zipSync(files);
}

export function unzipXlsx(buffer) {
  return unzipSync(buffer instanceof Uint8Array ? buffer : new Uint8Array(buffer));
}
