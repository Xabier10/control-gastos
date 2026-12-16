const DB_NAME = 'control-gastos';
const DB_VERSION = 1;

function requestToPromise(request) {
  return new Promise((resolve, reject) => {
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error);
  });
}

function transactionDone(tx) {
  return new Promise((resolve, reject) => {
    tx.oncomplete = () => resolve();
    tx.onerror = () => reject(tx.error || new Error('Error de IndexedDB'));
    tx.onabort = () => reject(tx.error || new Error('Operación cancelada'));
  });
}

export function openDatabase() {
  return new Promise((resolve, reject) => {
    const request = indexedDB.open(DB_NAME, DB_VERSION);
    request.onupgradeneeded = () => {
      const db = request.result;
      if (!db.objectStoreNames.contains('tx')) {
        const store = db.createObjectStore('tx', { keyPath: 'id', autoIncrement: true });
        store.createIndex('byDate', 'date');
        store.createIndex('byOrigin', 'origin');
      }
      if (!db.objectStoreNames.contains('meta')) db.createObjectStore('meta');
    };
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error);
  });
}

export async function loadState(db) {
  const tx = db.transaction(['tx', 'meta'], 'readonly');
  const txs = await requestToPromise(tx.objectStore('tx').getAll());
  const xlsx = await requestToPromise(tx.objectStore('meta').get('xlsx'));
  const info = await requestToPromise(tx.objectStore('meta').get('info'));
  const settings = await requestToPromise(tx.objectStore('meta').get('settings'));
  const deleted = await requestToPromise(tx.objectStore('meta').get('deleted'));
  await transactionDone(tx);
  return { txs, xlsx, info, settings: settings || {}, deleted: deleted || {} };
}

/**
 * Sustituye movimientos, Excel e info. Los ajustes y los borrados se conservan salvo que se pasen;
 * `addDeleted` se suma a los borrados guardados.
 */
export async function replaceAll(db, transactions, xlsx, info, settings, deleted, addDeleted) {
  const tx = db.transaction(['tx', 'meta'], 'readwrite');
  tx.objectStore('tx').clear();
  const store = tx.objectStore('tx');
  for (const row of transactions) store.add(row);
  tx.objectStore('meta').put(xlsx, 'xlsx');
  tx.objectStore('meta').put(info, 'info');
  if (settings) tx.objectStore('meta').put(settings, 'settings');
  if (deleted) tx.objectStore('meta').put(deleted, 'deleted');
  else if (addDeleted && Object.keys(addDeleted).length) {
    const meta = tx.objectStore('meta');
    const current = (await requestToPromise(meta.get('deleted'))) || {};
    meta.put({ ...current, ...addDeleted }, 'deleted');
  }
  await transactionDone(tx);
}

/** Apunta (o quita, con at = null) un borrado para que se propague al sincronizar. */
export async function setDeleted(db, uid, at) {
  const tx = db.transaction('meta', 'readwrite');
  const meta = tx.objectStore('meta');
  const current = (await requestToPromise(meta.get('deleted'))) || {};
  if (at == null) delete current[uid];
  else current[uid] = at;
  meta.put(current, 'deleted');
  await transactionDone(tx);
}

/** Da un uid fijo a las entradas de la app que aún no lo tienen (las de versiones anteriores). */
export async function assignUids(db, rows, makeUid) {
  const missing = rows.filter((row) => row.origin === 'app' && !row.uid);
  if (!missing.length) return false;
  const tx = db.transaction('tx', 'readwrite');
  const store = tx.objectStore('tx');
  for (const row of missing) {
    row.uid = makeUid();
    store.put(row);
  }
  await transactionDone(tx);
  return true;
}

export async function saveSettings(db, settings) {
  const tx = db.transaction('meta', 'readwrite');
  tx.objectStore('meta').put(settings, 'settings');
  await transactionDone(tx);
}

/** Inserta varios movimientos en una sola transacción. */
export async function addTransactions(db, rows) {
  const tx = db.transaction('tx', 'readwrite');
  const store = tx.objectStore('tx');
  for (const row of rows) store.add(row);
  await transactionDone(tx);
}

export async function saveTransaction(db, row) {
  const tx = db.transaction('tx', 'readwrite');
  const store = tx.objectStore('tx');
  if (row.id == null) {
    const id = await requestToPromise(store.add(row));
    await transactionDone(tx);
    return id;
  }
  await requestToPromise(store.put(row));
  await transactionDone(tx);
  return row.id;
}

export async function deleteTransaction(db, id) {
  const tx = db.transaction('tx', 'readwrite');
  tx.objectStore('tx').delete(id);
  await transactionDone(tx);
}

export async function markExported(db, ids) {
  const tx = db.transaction('tx', 'readwrite');
  const store = tx.objectStore('tx');
  for (const id of ids) {
    const row = await requestToPromise(store.get(id));
    if (row) {
      row.exported = true;
      row.exportedAt = Date.now();
      store.put(row);
    }
  }
  await transactionDone(tx);
}
