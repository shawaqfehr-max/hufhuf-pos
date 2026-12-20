// IndexedDB storage. Everything is kept on the device first; sync.js copies it to the cloud.
// Every write also notes the record in 'outbox', so sync.js knows what still has to go up.

const DB_NAME = 'hufhuf';
const DB_VERSION = 3;

export const STORES = {
  meta: 'key',          // settings and flags
  products: 'sku',
  users: 'id',
  shifts: 'id',
  sales: 'id',          // append-only, never edited
  voids: 'id',          // reversal records pointing at a sale
  customers: 'id',      // people allowed to buy on credit
  collections: 'id',    // credit payments collected
  stock_moves: 'id',    // stock in (purchases) and corrections; phase 2 adds counts
  purchases: 'id',      // goods and coffee supplies bought
  expenses: 'id',       // running costs: water, gas, ice...
  events: 'id',         // audit log
};
// Device-only bookkeeping, never synced or backed up.
const OUTBOX = 'outbox';  // { k: 'store/key', store, key }
// Stores copied to the cloud, and the few meta keys that are shared between devices.
export const SYNC_STORES = Object.keys(STORES).filter(s => s !== 'meta');
export const SYNC_META = ['shop'];
const keyOf = (store, value) => value[STORES[store]];
const syncs = (store, value) => store === 'meta' ? SYNC_META.includes(value.key) : SYNC_STORES.includes(store);
let onWrite = () => {};
export function setOnWrite(fn) { onWrite = fn; }

let dbPromise;

function open() {
  if (dbPromise) return dbPromise;
  dbPromise = new Promise((resolve, reject) => {
    const req = indexedDB.open(DB_NAME, DB_VERSION);
    req.onupgradeneeded = () => {
      const db = req.result;
      for (const [name, keyPath] of Object.entries(STORES)) {
        if (!db.objectStoreNames.contains(name)) {
          const s = db.createObjectStore(name, { keyPath });
          if (['sales', 'voids', 'collections', 'events', 'purchases', 'expenses'].includes(name)) {
            s.createIndex('shiftId', 'shiftId', { unique: false });
          }
        }
      }
      const products = req.transaction.objectStore('products');
      if (!products.indexNames.contains('barcode')) products.createIndex('barcode', 'barcode', { unique: false });
      if (!db.objectStoreNames.contains(OUTBOX)) db.createObjectStore(OUTBOX, { keyPath: 'k' });
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  });
  return dbPromise;
}

function done(req) {
  return new Promise((resolve, reject) => {
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  });
}

export async function get(store, key) {
  const db = await open();
  return done(db.transaction(store).objectStore(store).get(key));
}

export async function all(store) {
  const db = await open();
  return done(db.transaction(store).objectStore(store).getAll());
}

export async function byIndex(store, index, value) {
  const db = await open();
  return done(db.transaction(store).objectStore(store).index(index).getAll(value));
}

export async function put(store, value) {
  return putMany([{ store, value }]);
}

function txDone(tx) {
  return new Promise((resolve, reject) => {
    tx.oncomplete = () => resolve();
    tx.onerror = () => reject(tx.error);
    tx.onabort = () => reject(tx.error);
  });
}

// Write several records across stores in one transaction: all or nothing.
// local: true keeps the write on this device (used for the built-in price list).
export async function putMany(items, { local = false } = {}) {
  const db = await open();
  const names = [...new Set([...items.map(i => i.store), OUTBOX])];
  const tx = db.transaction(names, 'readwrite');
  let queued = 0;
  for (const { store, value } of items) {
    tx.objectStore(store).put(value);
    if (!local && syncs(store, value)) {
      const key = keyOf(store, value);
      tx.objectStore(OUTBOX).put({ k: `${store}/${key}`, store, key });
      queued++;
    }
  }
  await txDone(tx);
  if (queued) onWrite();
}

/* ---- used by sync.js ---- */
export async function outbox() {
  const db = await open();
  return done(db.transaction(OUTBOX).objectStore(OUTBOX).getAll());
}
export async function outboxDone(entries) {
  const db = await open();
  const tx = db.transaction(OUTBOX, 'readwrite');
  for (const e of entries) tx.objectStore(OUTBOX).delete(e.k);
  return txDone(tx);
}
// Queue every syncable record (first link to the cloud, or after a restore).
// Untouched starting items (from seed.js) are never sent: they would overwrite what was entered on other phones.
export async function queueEverything() {
  const items = [];
  for (const store of SYNC_STORES) for (const value of await all(store)) if (!(store === 'products' && isSeedCopy(value))) items.push({ store, value });
  for (const key of SYNC_META) { const v = await get('meta', key); if (v) items.push({ store: 'meta', value: v }); }
  const db = await open();
  const tx = db.transaction(OUTBOX, 'readwrite');
  for (const { store, value } of items) { const key = keyOf(store, value); tx.objectStore(OUTBOX).put({ k: `${store}/${key}`, store, key }); }
  await txDone(tx);
  return items.length;
}
// When a record last changed. Untouched starting items count as oldest of all.
export const SEED_TIME = '2000-01-01T00:00:00.000Z';
export const isSeedCopy = v => v?.updatedAt === SEED_TIME;
const stamp = v => v?.updatedAt || v?.voidedAt || v?.closedAt || v?.at || v?.openedAt || '';

// Records that came from the cloud. The newer copy wins: a record with a change still waiting to go up,
// or a local copy changed later than the cloud's, is kept (and sent up again so the cloud gets it too).
export async function applyRemote(rows) {
  if (!rows.length) return 0;
  const db = await open();
  const names = [...new Set([...rows.map(r => r.store), OUTBOX])];
  const tx = db.transaction(names, 'readwrite');
  const ob = tx.objectStore(OUTBOX);
  let applied = 0, requeued = 0;
  for (const { store, value } of rows) {
    const k = keyOf(store, value);
    const req = ob.get(`${store}/${k}`);
    req.onsuccess = () => {
      if (req.result) return;
      const cur = tx.objectStore(store).get(k);
      cur.onsuccess = () => {
        const mine = cur.result;
        if (mine && !isSeedCopy(mine) && stamp(mine) > stamp(value)) { ob.put({ k: `${store}/${k}`, store, key: k }); requeued++; return; }
        tx.objectStore(store).put(value); applied++;
      };
    };
  }
  await txDone(tx);
  if (requeued) onWrite();
  return applied;
}

export async function getMeta(key, fallback = null) {
  const row = await get('meta', key);
  return row ? row.value : fallback;
}

export async function setMeta(key, value) {
  return put('meta', { key, value });
}

// Restore a backup made by dumpAll: clears every store and writes the backup, all or nothing.
// Stores added after the first release; older backups simply have none of them.
const LATER_STORES = ['purchases', 'expenses'];
export function isBackup(dump) {
  return dump && typeof dump === 'object' && Object.keys(STORES).every(k => Array.isArray(dump[k]) || (LATER_STORES.includes(k) && dump[k] === undefined));
}
export async function replaceAll(dump) {
  if (!isBackup(dump)) throw new Error('not a HUFHUF backup');
  const db = await open();
  const names = Object.keys(STORES);
  const tx = db.transaction(names, 'readwrite');
  for (const name of names) {
    const s = tx.objectStore(name);
    s.clear();
    for (const row of dump[name] || []) s.put(row);
  }
  await txDone(tx);
  await queueEverything();
  onWrite();
}

export async function dumpAll() {
  const out = {};
  for (const name of Object.keys(STORES)) out[name] = await all(name);
  return out;
}
