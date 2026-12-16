// IndexedDB storage. Everything stays on the device; cloud sync comes later.
// Records carry UUIDs so the later sync can upload them without duplicates.

const DB_NAME = 'hufhuf';
const DB_VERSION = 1;

export const STORES = {
  meta: 'key',          // settings and flags
  products: 'sku',
  users: 'id',
  shifts: 'id',
  sales: 'id',          // append-only, never edited
  voids: 'id',          // reversal records pointing at a sale
  customers: 'id',      // people allowed to buy on credit
  collections: 'id',    // credit payments collected
  stock_moves: 'id',    // reserved for phase 2 (inventory)
  events: 'id',         // audit log
};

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
          if (['sales', 'voids', 'collections', 'events'].includes(name)) {
            s.createIndex('shiftId', 'shiftId', { unique: false });
          }
        }
      }
      req.transaction.objectStore('products').createIndex('barcode', 'barcode', { unique: false });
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
  const db = await open();
  return done(db.transaction(store, 'readwrite').objectStore(store).put(value));
}

// Write several records across stores in one transaction: all or nothing.
export async function putMany(items) {
  const db = await open();
  const names = [...new Set(items.map(i => i.store))];
  const tx = db.transaction(names, 'readwrite');
  for (const { store, value } of items) tx.objectStore(store).put(value);
  return new Promise((resolve, reject) => {
    tx.oncomplete = () => resolve();
    tx.onerror = () => reject(tx.error);
    tx.onabort = () => reject(tx.error);
  });
}

export async function getMeta(key, fallback = null) {
  const row = await get('meta', key);
  return row ? row.value : fallback;
}

export async function setMeta(key, value) {
  return put('meta', { key, value });
}

// Restore a backup made by dumpAll: clears every store and writes the backup, all or nothing.
export function isBackup(dump) {
  return dump && typeof dump === 'object' && Object.keys(STORES).every(k => Array.isArray(dump[k]));
}
export async function replaceAll(dump) {
  if (!isBackup(dump)) throw new Error('not a HUFHUF backup');
  const db = await open();
  const names = Object.keys(STORES);
  const tx = db.transaction(names, 'readwrite');
  for (const name of names) {
    const s = tx.objectStore(name);
    s.clear();
    for (const row of dump[name]) s.put(row);
  }
  return new Promise((resolve, reject) => {
    tx.oncomplete = () => resolve();
    tx.onerror = () => reject(tx.error);
    tx.onabort = () => reject(tx.error);
  });
}

export async function dumpAll() {
  const out = {};
  for (const name of Object.keys(STORES)) out[name] = await all(name);
  return out;
}
