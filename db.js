// IndexedDB storage. Everything is kept on the device first; sync.js copies it to the cloud.
// Every write also notes the record in 'outbox', so sync.js knows what still has to go up.

const DB_NAME = 'hufhuf';
const DB_VERSION = 3;

export const STORES = {
  meta: 'key',          // settings and flags
  products: 'sku',
  users: 'id',
  shifts: 'id',
  sales: 'id',          // changed only through editInvoice, which keeps what it was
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
    req.onsuccess = () => {
      req.result.onclose = () => { dbPromise = null; };
      req.result.onversionchange = () => { req.result.close(); dbPromise = null; };
      resolve(req.result);
    };
    req.onerror = () => { dbPromise = null; reject(req.error); };
  });
  return dbPromise;
}

// Phones (iPhone above all) close the storage connection while the app sleeps in the background.
// Every read or write then fails until it is opened again, so: reopen and do it once more.
// Repeating is safe: a transaction is all or nothing, and records are written by their id.
const LOST = ['InvalidStateError', 'UnknownError', 'AbortError', 'StorageTimeout'];
// After sleep a request can also hang without ever answering: give up on it, so the screen never waits forever.
const within = (ms, p) => { let t; return Promise.race([p, new Promise((_, no) => { t = setTimeout(() => no(Object.assign(new Error('storage did not answer'), { name: 'StorageTimeout' })), ms); })]).finally(() => clearTimeout(t)); };
export const wait = { first: 8000, again: 20000 };
async function alive(work) {
  const run = async () => work(await open());
  try { return await within(wait.first, run()); } catch (e) {
    if (e && !LOST.includes(e.name)) throw e; // a dropped transaction can also carry no error at all
    dbPromise?.then(d => d.close()).catch(() => {});
    dbPromise = null;
    return within(wait.again, run());
  }
}

function done(req) {
  return new Promise((resolve, reject) => {
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  });
}

export async function get(store, key) {
  return alive(db => done(db.transaction(store).objectStore(store).get(key)));
}

export async function all(store) {
  return alive(db => done(db.transaction(store).objectStore(store).getAll()));
}

export async function byIndex(store, index, value) {
  return alive(db => done(db.transaction(store).objectStore(store).index(index).getAll(value)));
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

/* ---- items: every field remembers when it was changed ----
   Two phones can change the same item at once (one adds a barcode, the other a price). Copies are joined field by
   field, so nobody's entry is lost. fs = { field: time of its last change }; bx = { code taken off on purpose: when }. */
const canon = v => Array.isArray(v) ? `[${v.map(canon).join()}]` : v && typeof v === 'object' ? `{${Object.keys(v).filter(k => v[k] !== undefined).sort().map(k => JSON.stringify(k) + ':' + canon(v[k])).join()}}` : JSON.stringify(v ?? null);
const same = (a, b) => canon(a) === canon(b);
const OWN = ['sku', 'updatedAt', 'fs', 'bx'];
const codes = p => [p.barcode, ...(p.more_barcodes || [])].filter(Boolean);
const after = (iso, prev) => (!prev || iso > prev ? iso : new Date(Date.parse(prev) + 1).toISOString()); // a phone whose clock is behind still counts as later
// A saved barcode is never taken off or replaced, whatever screen saves the item: a different code is added as a second one.
// The only way is codeChange, set by the item screen after the shift opener's password.
export function keepCodes(cur, value) {
  const { codeChange, ...v } = value;
  if (!cur || codeChange) return v;
  const had = codes(cur), first = cur.barcode || v.barcode || null, all = [...new Set([...had, ...codes(v)])].filter(c => c !== first);
  if (cur.barcode || had.length) { v.barcode = first; if (all.length) v.more_barcodes = all; else delete v.more_barcodes; }
  return v;
}
export function stampProduct(cur, raw) {
  if (isSeedCopy(raw) && !cur) return raw;
  const value = keepCodes(cur, raw);
  if (!cur || (isSeedCopy(value) && !codes(value).length)) return value;
  const at = after(value.updatedAt || new Date().toISOString(), cur.updatedAt), fs = { ...cur.fs }, bx = { ...cur.bx };
  for (const k of new Set([...Object.keys(cur), ...Object.keys(value)])) if (!OWN.includes(k) && !same(cur[k], value[k])) fs[k] = at;
  for (const c of codes(cur)) if (!codes(value).includes(c)) bx[c] = at;
  for (const c of codes(value)) delete bx[c];
  if (raw.codeChange && cur.barcode !== value.barcode) fs.first = at;
  const out = { ...value, updatedAt: at, fs };
  if (Object.keys(bx).length) out.bx = bx; else delete out.bx;
  return out;
}
export function mergeProducts(a, b) {
  if (isSeedCopy(a)) return b;
  if (isSeedCopy(b)) return a;
  const newer = (a.updatedAt || '') === (b.updatedAt || '') ? canon(a) > canon(b) : (a.updatedAt || '') > (b.updatedAt || '');
  const n = newer ? a : b, o = newer ? b : a, at = (p, k) => p.fs?.[k] || '', out = {};
  const latest = f => { const m = { ...o[f] }; for (const [k, v] of Object.entries(n[f] || {})) if (!(m[k] > v)) m[k] = v; return m; };
  for (const k of new Set([...Object.keys(n), ...Object.keys(o)])) {
    if (OWN.includes(k) || k === 'more_barcodes') continue;
    let from = at(o, k) > at(n, k) ? o : n;
    if (at(o, k) === at(n, k) && n[k] == null && o[k] != null && ['barcode', 'price_fils', 'cost_fils'].includes(k)) from = o; // an empty value never wins by itself
    if (from[k] !== undefined) out[k] = from[k];
  }
  // The first barcode stays first: between two, the one saved earlier wins and the other becomes the second.
  // A change made on purpose (fs.first = when) beats both, and what it replaced (bx) does not come back.
  const off = (p, other) => !p.barcode || (other.bx?.[p.barcode] || '') > at(p, 'barcode');
  const offN = off(n, o), offO = off(o, n), codeOf = offN && offO ? (at(o, 'barcode') > at(n, 'barcode') ? o : n) : offN ? o : offO ? n : at(n, 'first') !== at(o, 'first') ? (at(n, 'first') > at(o, 'first') ? n : o) : at(n, 'barcode') < at(o, 'barcode') ? n : o;
  out.barcode = offN && offO ? null : codeOf.barcode;
  // Barcodes of both copies stay, except one that was taken off on purpose later than it was put on.
  const more = [], keep = (p, other) => { for (const [i, c] of [p.barcode, ...(p.more_barcodes || [])].entries()) if (c && c !== out.barcode && !more.includes(c) && !((other.bx?.[c] || '') > at(p, i ? 'more_barcodes' : 'barcode'))) more.push(c); };
  keep(n, o); keep(o, n);
  if (more.length) out.more_barcodes = more;
  out.sku = n.sku; out.updatedAt = n.updatedAt;
  const fs = latest('fs'), bx = latest('bx');
  if (at(codeOf, 'barcode')) fs.barcode = at(codeOf, 'barcode'); else delete fs.barcode;
  for (const p of [n, o]) if (p !== codeOf && p.barcode && more.includes(p.barcode) && at(p, 'barcode') > (fs.more_barcodes || '')) fs.more_barcodes = at(p, 'barcode');
  if (Object.keys(fs).length) out.fs = fs;
  if (Object.keys(bx).length) out.bx = bx;
  return out;
}
export { same as sameRecord };

// Write several records across stores in one transaction: all or nothing.
// local: true keeps the write on this device (used for the built-in price list).
export async function putMany(items, { local = false } = {}) {
  const names = [...new Set([...items.map(i => i.store), OUTBOX])];
  let queued = 0;
  await alive(db => {
    const tx = db.transaction(names, 'readwrite');
    queued = 0;
    for (const { store, value } of items) {
      const os = tx.objectStore(store);
      if (store === 'products') os.get(value.sku).onsuccess = e => os.put(stampProduct(e.target.result, value)); else os.put(value);
      if (!local && syncs(store, value)) { tx.objectStore(OUTBOX).put(waiting(store, keyOf(store, value))); queued++; }
    }
    return txDone(tx);
  });
  if (queued) onWrite();
}

/* ---- used by sync.js ---- */
// v marks this very change: if the record changes again while it is being sent, it stays in the queue.
const waiting = (store, key) => ({ k: `${store}/${key}`, store, key, v: `${Date.now()}-${Math.random()}` });
export async function outbox() {
  return alive(db => done(db.transaction(OUTBOX).objectStore(OUTBOX).getAll()));
}
export async function outboxDone(entries) {
  return alive(db => {
    const tx = db.transaction(OUTBOX, 'readwrite'), ob = tx.objectStore(OUTBOX);
    for (const e of entries) { const r = ob.get(e.k); r.onsuccess = () => { if (r.result && r.result.v === e.v) ob.delete(e.k); }; }
    return txDone(tx);
  });
}
// Queue every syncable record (first link to the cloud, or after a restore).
// Untouched starting items (from seed.js) are never sent: they would overwrite what was entered on other phones.
export async function queueEverything() {
  const items = [];
  for (const store of SYNC_STORES) for (const value of await all(store)) if (!(store === 'products' && isSeedCopy(value))) items.push({ store, value });
  for (const key of SYNC_META) { const v = await get('meta', key); if (v) items.push({ store: 'meta', value: v }); }
  await alive(db => {
    const tx = db.transaction(OUTBOX, 'readwrite');
    for (const { store, value } of items) tx.objectStore(OUTBOX).put(waiting(store, keyOf(store, value)));
    return txDone(tx);
  });
  return items.length;
}
// When a record last changed. Untouched starting items count as oldest of all.
export const SEED_TIME = '2000-01-01T00:00:00.000Z';
export const isSeedCopy = v => v?.updatedAt === SEED_TIME;
const stamp = v => [v?.updatedAt, v?.voidedAt, v?.closedAt, v?.at, v?.openedAt].reduce((a, t) => (t && t > a ? t : a), '');
// One phone closed the shift while the owner corrected its start on another: keep both.
export function mergeShift(a, b) {
  const c = a.closedAt ? a : b, o = a.closedAt ? b : a;
  if (!(o.openingEdit > (c.openingEdit || ''))) return c;
  const d = o.openingFils - c.openingFils;
  return { ...c, openingFils: o.openingFils, openingEdit: o.openingEdit, edits: o.edits, expectedFils: c.expectedFils + d, diffFils: c.diffFils - d, totals: { ...c.totals, expectedCash: c.expectedFils + d }, updatedAt: stamp(o) > stamp(c) ? stamp(o) : stamp(c) };
}

// Records that came from the cloud. The newer copy wins: a record with a change still waiting to go up,
// or a local copy changed later than the cloud's, is kept (and sent up again so the cloud gets it too).
// Items are joined field by field instead (see mergeProducts).
export async function applyRemote(rows) {
  if (!rows.length) return 0;
  const names = [...new Set([...rows.map(r => r.store), OUTBOX])];
  let applied = 0, requeued = 0;
  await alive(db => {
    const tx = db.transaction(names, 'readwrite');
    const ob = tx.objectStore(OUTBOX);
    applied = 0; requeued = 0;
    for (const { store, value } of rows) {
      const k = keyOf(store, value);
      const req = ob.get(`${store}/${k}`);
      req.onsuccess = () => {
        if (req.result && store !== 'products') return;
        const cur = tx.objectStore(store).get(k);
        cur.onsuccess = () => {
          const mine = cur.result;
          if (mine && store === 'products') {
            const both = mergeProducts(mine, value);
            if (!same(both, mine)) { tx.objectStore(store).put(both); applied++; }
            if (!req.result && !same(both, value)) { ob.put(waiting(store, k)); requeued++; }
            return;
          }
          if (mine && JSON.stringify(mine) === JSON.stringify(value)) return; // already here
          if (mine && store === 'shifts' && !mine.closedAt !== !value.closedAt) {
            const both = mergeShift(mine, value);
            if (!same(both, mine)) { tx.objectStore(store).put(both); applied++; }
            if (!same(both, value)) { ob.put(waiting(store, k)); requeued++; }
            return;
          }
          if (mine && !isSeedCopy(mine) && stamp(mine) > stamp(value)) { ob.put(waiting(store, k)); requeued++; return; }
          tx.objectStore(store).put(value); applied++;
        };
      };
    }
    return txDone(tx);
  });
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
  const names = Object.keys(STORES);
  await alive(db => {
    const tx = db.transaction(names, 'readwrite');
    for (const name of names) {
      const s = tx.objectStore(name);
      s.clear();
      for (const row of dump[name] || []) s.put(row);
    }
    return txDone(tx);
  });
  await queueEverything();
  onWrite();
}

export async function dumpAll() {
  const out = {};
  for (const name of Object.keys(STORES)) out[name] = await all(name);
  return out;
}
