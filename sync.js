// Archivo de datos y sincronización entre dispositivos a través de un archivo en iCloud Drive.
// Sin acceso a la página: se puede probar con node --test.
//
// Modelo:
// - Las filas importadas del Excel (origin 'import') vienen siempre del Excel base. Ese Excel
//   es el que se importó más recientemente en cualquiera de los dispositivos (info.at).
// - Las entradas creadas en la app (origin 'app') llevan un uid fijo. Al combinar gana la
//   versión con updatedAt más reciente.
// - Al borrar una entrada se guarda su uid en `deleted` con la hora. Un borrado gana a cualquier
//   versión anterior a él, así que también se propaga.
// - Una entrada exportada que ya figura en el Excel base sobra: se quita y se marca como borrada.
// - Editar o borrar una fila del Excel crea una entrada de la app con `replaces: { row, baseAt }`
//   (fila del Registro y Excel base al que se refiere). Si es un borrado lleva además `voided`.
//   Mientras ese Excel sea el base, la fila original se oculta y al exportar se vacía.
import { normalizeConcept } from './categories.js';

export const DATA_APP = 'control-gastos';
export const DATA_VERSION = 2;
export const SYNC_FILENAME = 'Gastos_datos.json';
const LOCAL_SETTINGS = ['lastBackupAt', 'syncedAt', 'quickOnLaunch'];

export function newUid() {
  if (globalThis.crypto?.randomUUID) return globalThis.crypto.randomUUID();
  const bytes = new Uint8Array(16);
  globalThis.crypto.getRandomValues(bytes);
  return [...bytes].map((b) => b.toString(16).padStart(2, '0')).join('');
}

/** Clave para reconocer el mismo movimiento en el Excel: fecha, concepto e importe en céntimos. */
export function txKey(tx) {
  return `${tx.date}|${normalizeConcept(tx.concept)}|${Math.round(Number(tx.amountEur) * 100)}`;
}

function stripId({ id, ...rest }) {
  return rest;
}

function replacesBase(tx, baseAt) {
  return Boolean(tx.replaces) && tx.replaces.baseAt === baseAt;
}

/** Movimientos que se ven: el Excel sin las filas editadas o borradas en la app, más las entradas de la app. */
export function visibleTransactions(all, info) {
  const baseAt = info?.at ?? null;
  const hidden = new Set();
  for (const tx of all) if (tx.origin === 'app' && replacesBase(tx, baseAt)) hidden.add(tx.replaces.row);
  return all.filter((tx) => (tx.origin === 'import' ? !hidden.has(tx.excelRow) : !tx.voided));
}

/** Qué escribir al exportar: las entradas de la app y las filas del Excel que hay que vaciar. */
export function exportPlan(all, info) {
  const baseAt = info?.at ?? null;
  const apps = all.filter((tx) => tx.origin === 'app');
  return {
    entries: apps.filter((tx) => !tx.voided),
    clearRows: apps.filter((tx) => replacesBase(tx, baseAt)).map((tx) => tx.replaces.row),
  };
}

/**
 * uids de las entradas exportadas que ya están en las filas importadas del Excel.
 * Con `exportedBefore`, solo cuentan las exportadas antes de esa hora (antes no podían estar en ese Excel).
 */
export function redundantApps(apps, imported, { exportedBefore = null } = {}) {
  const counts = new Map();
  for (const tx of imported) counts.set(txKey(tx), (counts.get(txKey(tx)) || 0) + 1);
  const out = new Set();
  const sorted = [...apps].sort((a, b) => a.date.localeCompare(b.date) || (a.createdAt || 0) - (b.createdAt || 0));
  for (const tx of sorted) {
    if (!tx.exported || tx.voided) continue;
    if (exportedBefore != null && !(tx.exportedAt && tx.exportedAt <= exportedBefore)) continue;
    const key = txKey(tx);
    const left = counts.get(key) || 0;
    if (!left) continue;
    counts.set(key, left - 1);
    out.add(tx.uid);
  }
  return out;
}

/**
 * Al volver a importar un Excel: se quedan las entradas de la app que no están en él
 * (pendientes o exportadas a otro archivo) y las que sí están se marcan como borradas.
 */
export function reconcileReimport(txs, imported, now = Date.now()) {
  const apps = txs.filter((tx) => tx.origin === 'app');
  const redundant = redundantApps(apps, imported);
  // Los borrados de filas se refieren al Excel anterior: con el nuevo ya no tienen sentido.
  for (const tx of apps) if (tx.voided) redundant.add(tx.uid);
  const deleted = {};
  for (const uid of redundant) deleted[uid] = now;
  return {
    keep: apps.filter((tx) => !redundant.has(tx.uid)).map(stripId),
    deleted,
  };
}

/** Ajustes: gana la versión cambiada más recientemente; los gastos fijos ya apuntados se juntan. */
export function mergeSettings(local = {}, remote = {}) {
  const newer = (remote.updatedAt || 0) > (local.updatedAt || 0) ? remote : local;
  const merged = { ...newer };
  for (const key of LOCAL_SETTINGS) {
    if (local[key] != null) merged[key] = local[key];
    else delete merged[key];
  }
  const done = { ...(remote.recurringDone || {}) };
  for (const [id, month] of Object.entries(local.recurringDone || {})) {
    if (!done[id] || month > done[id]) done[id] = month;
  }
  if (Object.keys(done).length) merged.recurringDone = done;
  return { settings: merged, fromRemote: (remote.updatedAt || 0) > (local.updatedAt || 0) };
}

function sameRecord(a, b) {
  return Boolean(a && b) && (a.updatedAt || 0) === (b.updatedAt || 0) && Boolean(a.exported) === Boolean(b.exported);
}

/**
 * Combina los datos de este dispositivo con los del archivo.
 * local y remote: { txs, xlsx, info, settings, deleted }.
 */
export function mergeData(local, remote, now = Date.now()) {
  const localAt = local.xlsx ? (local.info?.at || 0) : -1;
  const remoteAt = remote.xlsx ? (remote.info?.at || 0) : -1;
  const baseFromRemote = remoteAt > localAt;
  const base = baseFromRemote ? remote : local;

  const deleted = { ...(remote.deleted || {}) };
  for (const [uid, at] of Object.entries(local.deleted || {})) deleted[uid] = Math.max(at, deleted[uid] || 0);

  const localApps = new Map(local.txs.filter((tx) => tx.origin === 'app').map((tx) => [tx.uid, tx]));
  const remoteApps = new Map(remote.txs.filter((tx) => tx.origin === 'app').map((tx) => [tx.uid, tx]));
  const merged = new Map();
  for (const uid of new Set([...localApps.keys(), ...remoteApps.keys()])) {
    const a = localApps.get(uid);
    const b = remoteApps.get(uid);
    let pick;
    if (!a || !b) pick = a || b;
    else if ((b.updatedAt || 0) > (a.updatedAt || 0)) pick = b;
    else if ((a.updatedAt || 0) > (b.updatedAt || 0)) pick = a;
    else {
      pick = { ...a, exported: Boolean(a.exported || b.exported) };
      const at = Math.max(a.exportedAt || 0, b.exportedAt || 0);
      if (at) pick.exportedAt = at;
    }
    if ((deleted[uid] || 0) >= (pick.updatedAt || 0)) continue;
    merged.set(uid, stripId(pick));
  }

  const imported = base.txs.filter((tx) => tx.origin === 'import').map(stripId);
  const stale = [...merged.values()].filter((tx) => tx.voided && !replacesBase(tx, base.info?.at ?? null)).map((tx) => tx.uid);
  for (const uid of [...redundantApps([...merged.values()], imported, { exportedBefore: base.info?.at || 0 }), ...stale]) {
    merged.delete(uid);
    deleted[uid] = Math.max(now, deleted[uid] || 0);
  }

  const report = { added: 0, updated: 0, removed: 0, baseFromRemote, remoteBehind: false };
  for (const [uid, tx] of merged) {
    const before = localApps.get(uid);
    if (!before) report.added++;
    else if (!sameRecord(before, tx)) report.updated++;
    if (!sameRecord(remoteApps.get(uid), tx)) report.remoteBehind = true;
  }
  for (const uid of localApps.keys()) if (!merged.has(uid)) report.removed++;
  for (const uid of remoteApps.keys()) if (!merged.has(uid)) report.remoteBehind = true;
  for (const [uid, at] of Object.entries(deleted)) if ((remote.deleted || {})[uid] !== at) report.remoteBehind = true;

  const { settings, fromRemote } = mergeSettings(local.settings, remote.settings);
  if (!baseFromRemote && localAt !== remoteAt) report.remoteBehind = true;
  if (!fromRemote && (local.settings?.updatedAt || 0) > (remote.settings?.updatedAt || 0)) report.remoteBehind = true;

  return {
    txs: [...imported, ...merged.values()],
    xlsx: base.xlsx,
    info: base.info || null,
    settings,
    deleted,
    report,
  };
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

/** Archivo de datos: sirve de copia de seguridad y para sincronizar. */
export function makeDataFile({ txs, xlsx, info, settings, deleted }, now = new Date()) {
  const shared = { ...(settings || {}) };
  for (const key of LOCAL_SETTINGS) delete shared[key];
  return JSON.stringify({
    app: DATA_APP,
    version: DATA_VERSION,
    createdAt: now.toISOString(),
    info: info || null,
    settings: shared,
    deleted: deleted || {},
    xlsx: xlsx ? toBase64(xlsx) : null,
    txs: txs.map(stripId),
  });
}

export function readDataFile(text) {
  let data;
  try {
    data = JSON.parse(text);
  } catch {
    throw new Error('El archivo no es un archivo de datos válido.');
  }
  if (!data || data.app !== DATA_APP || !Array.isArray(data.txs)) {
    throw new Error('El archivo no es un archivo de datos de Control de Gastos.');
  }
  if (data.version > DATA_VERSION) throw new Error('El archivo es de una versión más nueva de la app. Actualízala primero.');
  if (!data.xlsx) throw new Error('El archivo no incluye el Excel original.');
  for (const tx of data.txs) {
    if (typeof tx.date !== 'string' || !/^\d{4}-\d{2}-\d{2}$/.test(tx.date) || typeof tx.concept !== 'string' || !Number.isFinite(tx.amountEur)) {
      throw new Error('El archivo tiene movimientos dañados.');
    }
    if (tx.origin === 'app' && !tx.uid) tx.uid = newUid();
  }
  return {
    txs: data.txs,
    xlsx: fromBase64(data.xlsx).buffer,
    info: data.info || null,
    settings: data.settings || {},
    deleted: data.deleted || {},
    createdAt: data.createdAt || null,
  };
}
