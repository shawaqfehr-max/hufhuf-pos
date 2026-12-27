// Cloud copy of the shop's data in Firebase (free Spark plan), through Google's plain web APIs.
// The phone keeps working offline; whatever changed goes up, and other devices' changes come down,
// whenever there is internet. Data lives under shops/<account id>/, which only that account can read.
import * as db from './db.js';

// From the Firebase project (Project settings > Your apps). These two are public by design;
// the database rules are what keep the data private.
export const FIREBASE = { apiKey: 'AIzaSyBcswN-BdgNXrwh9Qr68hFWMt3E-lr6Qqs', projectId: 'hufhuf-pos' };
export const configured = () => Boolean(FIREBASE.apiKey && FIREBASE.projectId);

const SESSION_KEY = 'hufhuf-cloud'; // localStorage, so a backup restore does not sign the device out
const BATCH = 100;
const PAGE = 500;

let session = load();
let running = null;
let timer = null;
let listeners = new Set();
let retryTimer = null, runHook = null, again = false;
export const state = { busy: false, lastSync: session?.lastSync || null, error: null, pending: 0 };

function load() { try { return JSON.parse(localStorage.getItem(SESSION_KEY)); } catch { return null; } }
function save() { if (session) localStorage.setItem(SESSION_KEY, JSON.stringify(session)); else localStorage.removeItem(SESSION_KEY); }
function emit() { listeners.forEach(fn => { try { fn(state); } catch { /* ignore */ } }); }
export function onChange(fn) { listeners.add(fn); return () => listeners.delete(fn); }
// uid = this device's sign-in; shop = whose data it works on (the owner's account, or the shop a staff link joined).
export const account = () => session ? { email: session.email || null, uid: session.uid, shop: session.shop || session.uid, staff: Boolean(session.staff) } : null;
const shopId = () => session.shop || session.uid;

/* ---------- sign-in (Firebase Auth REST) ---------- */
const AUTH_ERRORS = {
  INVALID_LOGIN_CREDENTIALS: 'الإيميل أو كلمة السر غلط',
  INVALID_PASSWORD: 'كلمة السر غلط',
  EMAIL_NOT_FOUND: 'ما في حساب بهذا الإيميل',
  USER_DISABLED: 'الحساب موقوف',
  TOO_MANY_ATTEMPTS_TRY_LATER: 'محاولات كثير، جرّب بعد شوي',
};
// Phones drop connections (weak signal, app sent to the background): Safari reports "Load failed".
// Try again a couple of times before giving up, and say it in plain words.
const NET_MSG = 'الاتصال بالإنترنت انقطع. رح نعيد المحاولة لحالنا';
const isNetErr = e => e instanceof TypeError || /load failed|failed to fetch|network/i.test(e?.message || '');
async function fetchRetry(url, opts) {
  for (let i = 0; ; i++) {
    try { return await fetch(url, opts); } catch (e) {
      if (!isNetErr(e) || i >= 2) { const err = new Error(NET_MSG); err.net = true; throw err; }
      await new Promise(r => setTimeout(r, i ? 4000 : 1500));
    }
  }
}
async function post(url, body, form = false) {
  const res = await fetchRetry(url, {
    method: 'POST',
    headers: { 'Content-Type': form ? 'application/x-www-form-urlencoded' : 'application/json' },
    body: form ? new URLSearchParams(body) : JSON.stringify(body),
  });
  const json = await res.json().catch(() => ({}));
  if (!res.ok) {
    const code = String(json?.error?.message || res.status).split(' ')[0];
    const err = new Error(AUTH_ERRORS[code] || code);
    err.code = code; err.status = res.status;
    throw err;
  }
  return json;
}

export async function signIn(email, password) {
  if (!configured()) throw new Error('الحفظ السحابي مش مجهز');
  const r = await post(`https://identitytoolkit.googleapis.com/v1/accounts:signInWithPassword?key=${FIREBASE.apiKey}`,
    { email, password, returnSecureToken: true });
  session = { email: r.email, uid: r.localId, idToken: r.idToken, refreshToken: r.refreshToken,
    expires: Date.now() + (+r.expiresIn - 60) * 1000, pulled: {}, lastSync: null };
  save();
  emit();
  return account();
}

// Staff devices: a join link carries an invite code. The device signs in with no email or password
// (Firebase anonymous sign-in), records itself as a member of the shop the code points at, then syncs.
export async function joinWithCode(code) {
  if (!configured()) throw new Error('الحفظ السحابي مش مجهز');
  code = String(code || '').trim().toUpperCase();
  if (!/^[A-Z0-9]{6,20}$/.test(code)) throw new Error('الكود مش صحيح');
  const r = await post(`https://identitytoolkit.googleapis.com/v1/accounts:signUp?key=${FIREBASE.apiKey}`, { returnSecureToken: true });
  session = { email: null, uid: r.localId, idToken: r.idToken, refreshToken: r.refreshToken,
    expires: Date.now() + (+r.expiresIn - 60) * 1000, pulled: {}, lastSync: null, staff: true };
  try {
    const inv = await rest('GET', `/invites/${code}`);
    const shop = inv?.fields?.shop?.stringValue;
    if (!shop) throw new Error('bad invite');
    await fs(':commit', { writes: [{ update: { name: `${root()}/shops/${shop}/members/${session.uid}`,
      fields: { code: { stringValue: code }, at: { timestampValue: new Date().toISOString() }, ua: { stringValue: navigator.userAgent.slice(0, 120) } } } }] });
    session.shop = shop;
  } catch (e) {
    session = null; save(); emit();
    throw new Error(e.status === 404 || e.status === 403 || e.message === 'bad invite' ? 'الرابط مش شغال أو انلغى. اطلب رابط جديد من المالك' : e.message);
  }
  save(); emit();
  return account();
}

// Owner: make a new staff link (the old one stops working for new devices) and list joined devices.
export async function newInvite(oldCode) {
  const code = Array.from(crypto.getRandomValues(new Uint8Array(10)), b => 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789'[b % 32]).join('');
  const writes = [{ update: { name: `${root()}/invites/${code}`, fields: { shop: { stringValue: session.uid }, at: { timestampValue: new Date().toISOString() } } } }];
  if (oldCode) writes.push({ delete: `${root()}/invites/${oldCode}` });
  await fs(':commit', { writes });
  return code;
}
export async function members() {
  const r = await rest('GET', `/shops/${session.uid}/members?pageSize=100`);
  return (r.documents || []).map(d => ({ id: d.name.split('/').pop(), code: d.fields?.code?.stringValue, at: d.fields?.at?.timestampValue, ua: d.fields?.ua?.stringValue || '' }));
}
// Each phone reports who is using it and when it last synced, so the owner can see a phone that stopped syncing.
let who = null;
export function setWho(name) { who = name; }
async function heartbeat(pending) {
  const info = { user: who, ua: navigator.userAgent.slice(0, 160), pending, staff: !!session.staff };
  await fs(':commit', { writes: [{ update: { name: `${shopPath()}/devices/${session.uid}`, fields: { j: { stringValue: JSON.stringify(info) } } }, updateTransforms: [{ fieldPath: 't', setToServerValue: 'REQUEST_TIME' }] }] });
}
export async function devices() {
  const r = await rest('GET', `/shops/${shopId()}/devices?pageSize=100`);
  return (r.documents || []).map(d => { let j = {}; try { j = JSON.parse(d.fields?.j?.stringValue || '{}'); } catch { /* skip */ } return { id: d.name.split('/').pop(), t: d.fields?.t?.timestampValue, ...j }; });
}
export async function removeMember(id) {
  await fs(':commit', { writes: [{ delete: `${root()}/shops/${session.uid}/members/${id}` }] });
}

export function signOut() {
  session = null; save();
  state.lastSync = null; state.error = null;
  emit();
}

async function token() {
  if (!session) throw new Error('signed out');
  if (Date.now() < session.expires) return session.idToken;
  const r = await post(`https://securetoken.googleapis.com/v1/token?key=${FIREBASE.apiKey}`,
    { grant_type: 'refresh_token', refresh_token: session.refreshToken }, true);
  session.idToken = r.id_token; session.refreshToken = r.refresh_token;
  session.expires = Date.now() + (+r.expires_in - 60) * 1000;
  save();
  return session.idToken;
}

/* ---------- Firestore REST ---------- */
const base = () => `https://firestore.googleapis.com/v1/projects/${FIREBASE.projectId}/databases/(default)/documents`;
const root = () => `projects/${FIREBASE.projectId}/databases/(default)/documents`;
const shopPath = () => `${root()}/shops/${shopId()}`;
const docId = key => encodeURIComponent(String(key)).replace(/\./g, '%2E');

async function fs(path, body) {
  const res = await fetchRetry(`${base()}${path}`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Authorization: `Bearer ${await token()}` },
    body: JSON.stringify(body),
  });
  const json = await res.json().catch(() => ({}));
  if (!res.ok) {
    const msg = Array.isArray(json) ? json[0]?.error?.message : json?.error?.message;
    const err = new Error(res.status === 403 ? 'السحابة رفضت: تأكد من الحساب' : (msg || `HTTP ${res.status}`));
    err.moved = ['FAILED_PRECONDITION', 'ALREADY_EXISTS', 'NOT_FOUND'].includes((Array.isArray(json) ? json[0] : json)?.error?.status);
    err.busy = err.moved || res.status === 409 || res.status >= 500; // two phones sending at once: try again soon
    throw err;
  }
  return json;
}

async function rest(method, path) {
  const res = await fetchRetry(`${base()}${path}`, { method, headers: { Authorization: `Bearer ${await token()}` } });
  const json = await res.json().catch(() => ({}));
  if (!res.ok) { const err = new Error(json?.error?.message || `HTTP ${res.status}`); err.status = res.status; throw err; }
  return json;
}

// Upload everything waiting in the outbox. Each record is one document: j = the record as JSON,
// t = the server's time when it arrived (other devices ask for "everything newer than t").
async function push() {
  const queue = await db.outbox();
  state.pending = queue.length;
  let got = 0;
  for (let i = 0; i < queue.length; i += BATCH) {
    const chunk = queue.slice(i, i + BATCH);
    for (let tries = 0; ; tries++) { try { got += await pushChunk(chunk); break; } catch (e) { if (!e.moved || tries >= 3) throw e; } }
    await db.outboxDone(chunk);
    state.pending = Math.max(0, queue.length - i - chunk.length);
    emit();
  }
  return got;
}
// Items: first read the cloud's copy and join it with ours, then write only if nobody changed it in between.
// So a phone that was offline can never put an old item (without its new barcode) over a newer one.
async function pushChunk(chunk) {
  const name = e => `${shopPath()}/${e.store}/${docId(e.key)}`, cloud = new Map(), items = chunk.filter(e => e.store === 'products');
  let got = 0;
  if (items.length) {
    const rows = await fs(':batchGet', { documents: items.map(name) }), theirs = [];
    for (const { found } of rows) if (found) {
      let value = null; try { value = JSON.parse(found.fields.j.stringValue); } catch { /* broken record: ours replaces it */ }
      if (value) { theirs.push({ store: 'products', value }); cloud.set(value.sku, { value, time: found.updateTime }); }
    }
    got = await db.applyRemote(theirs);
  }
  const writes = [];
  for (const e of chunk) {
    const value = await db.get(e.store, e.key);
    if (!value) continue;
    const there = e.store === 'products' ? cloud.get(e.key) : null;
    if (there && db.sameRecord(there.value, value)) continue; // the cloud has it already
    writes.push({
      update: { name: name(e), fields: { j: { stringValue: JSON.stringify(value) } } },
      updateTransforms: [{ fieldPath: 't', setToServerValue: 'REQUEST_TIME' }],
      ...(there ? { currentDocument: { updateTime: there.time } } : {}),
    });
  }
  if (writes.length) {
    // Touch one small "clock" document in the same commit, so other devices can tell
    // "something changed" with a single read every few seconds instead of asking every store.
    writes.push({ update: { name: `${shopPath()}/sync/clock`, fields: {} }, updateTransforms: [{ fieldPath: 't', setToServerValue: 'REQUEST_TIME' }] });
    const res = await fs(':commit', { writes });
    const mine = res.writeResults?.[writes.length - 1]?.updateTime;
    if (mine) { session.clock = mine; save(); }
  }
  return got;
}

// Download what changed on other devices since the last pull of each store.
async function pull() {
  let got = 0;
  // Once per device: read everything again, to bring back records an earlier version may have skipped.
  if (session.pullVersion !== 2) { session.pulled = {}; session.pullVersion = 2; save(); }
  for (const store of [...db.SYNC_STORES, 'meta']) {
    let last = session.pulled?.[store] || null, cursor = null;
    // Look ten seconds back each time: a record another phone was still sending during our last look
    // carries an earlier time, and would otherwise be skipped for good.
    const since = last ? new Date(Date.parse(last) - 10_000).toISOString() : '1970-01-01T00:00:00Z';
    for (;;) {
      const rows = await fs(`/shops/${shopId()}:runQuery`, {
        structuredQuery: {
          from: [{ collectionId: store }],
          where: { fieldFilter: { field: { fieldPath: 't' }, op: 'GREATER_THAN', value: { timestampValue: since } } },
          // Records sent together share one time, so pages continue from the exact record, not from its time.
          orderBy: [{ field: { fieldPath: 't' }, direction: 'ASCENDING' }, ...(cursor ? [{ field: { fieldPath: '__name__' }, direction: 'ASCENDING' }] : [])],
          ...(cursor ? { startAt: { values: cursor, before: false } } : {}),
          limit: PAGE,
        },
      });
      const docs = rows.map(r => r.document).filter(Boolean);
      if (!docs.length) break;
      const values = [];
      for (const d of docs) {
        try { values.push({ store, value: JSON.parse(d.fields.j.stringValue) }); } catch { /* skip a broken record */ }
      }
      got += await db.applyRemote(values);
      const end = docs[docs.length - 1];
      last = end.fields.t.timestampValue;
      cursor = [{ timestampValue: last }, { referenceValue: end.name }];
      session.pulled = { ...(session.pulled || {}), [store]: last };
      save();
      if (docs.length < PAGE) break;
    }
  }
  return got;
}

// One cheap read: has any device changed anything since we last looked?
async function changed() {
  try {
    const doc = await rest('GET', `/shops/${shopId()}/sync/clock`);
    if (doc.updateTime === session.clock) return false;
    session.clock = doc.updateTime; save();
    return true;
  } catch (e) { return e.status !== 404; }
}

// One round: send, then receive. Returns how many records came down.
export function syncNow() {
  if (!session || !configured()) return Promise.resolve(0);
  if (running) { again = true; return running; } // something new arrived mid-sync: go once more after
  running = (async () => {
    state.busy = true; state.error = null; emit();
    try {
      const joined = await push();
      await heartbeat((await db.outbox()).length).catch(() => {});
      const got = joined + await pull();
      session.lastSync = state.lastSync = new Date().toISOString();
      save();
      return got;
    } catch (e) {
      state.error = !navigator.onLine ? 'ما في إنترنت، رح نكمّل لما يرجع' : e.message;
      if (e.net || !navigator.onLine || e.busy) { clearTimeout(retryTimer); retryTimer = setTimeout(() => runHook?.(), 20_000); }
      return 0;
    } finally {
      state.busy = false; running = null;
      if (again) { again = false; setTimeout(() => runHook?.(), 0); }
      state.pending = (await db.outbox()).length;
      emit();
    }
  })();
  return running;
}

// Call once at start. onPulled runs when other devices' changes arrived, so the screen can refresh.
export function start(onPulled) {
  const run = async () => { const n = await syncNow(); if (n) onPulled?.(n); };
  runHook = run;
  // Every sale, purchase, expense or edit goes up about half a second after it is saved.
  db.setOnWrite(() => { clearTimeout(timer); timer = setTimeout(run, 400); });
  addEventListener('online', run);
  document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'visible') run(); });
  // While the app is open, look every 5 seconds whether another device changed something (1 read),
  // and download only then. A full check every 5 minutes catches anything else.
  // Free plan: 50,000 reads a day; this is about 720 reads an hour per open device.
  setInterval(async () => {
    if (document.visibilityState !== 'visible' || !navigator.onLine || !session || running) return;
    if (await changed()) run();
  }, 5_000);
  setInterval(run, 300_000);
  run();
}
