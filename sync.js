// Cloud copy of the shop's data in Firebase (free Spark plan), through Google's plain web APIs.
// The phone keeps working offline; whatever changed goes up, and other devices' changes come down,
// whenever there is internet. Data lives under shops/<account id>/, which only that account can read.
import * as db from './db.js';

// From the Firebase project (Project settings > Your apps). These two are public by design;
// the database rules are what keep the data private.
export const FIREBASE = { apiKey: 'AIzaSyBcswN-BdgNXrwh9Qr68hFWMt3E-lr6Qqs', projectId: 'hufhuf-pos' };
export const configured = () => Boolean(FIREBASE.apiKey && FIREBASE.projectId);

const SESSION_KEY = 'hufhuf-cloud'; // localStorage, so a backup restore does not sign the device out
const BATCH = 200;
const PAGE = 500;

let session = load();
let running = null;
let timer = null;
let listeners = new Set();
export const state = { busy: false, lastSync: session?.lastSync || null, error: null, pending: 0 };

function load() { try { return JSON.parse(localStorage.getItem(SESSION_KEY)); } catch { return null; } }
function save() { if (session) localStorage.setItem(SESSION_KEY, JSON.stringify(session)); else localStorage.removeItem(SESSION_KEY); }
function emit() { listeners.forEach(fn => { try { fn(state); } catch { /* ignore */ } }); }
export function onChange(fn) { listeners.add(fn); return () => listeners.delete(fn); }
export const account = () => session ? { email: session.email, uid: session.uid } : null;

/* ---------- sign-in (Firebase Auth REST) ---------- */
const AUTH_ERRORS = {
  INVALID_LOGIN_CREDENTIALS: 'الإيميل أو كلمة السر غلط',
  INVALID_PASSWORD: 'كلمة السر غلط',
  EMAIL_NOT_FOUND: 'ما في حساب بهذا الإيميل',
  USER_DISABLED: 'الحساب موقوف',
  TOO_MANY_ATTEMPTS_TRY_LATER: 'محاولات كثير، جرّب بعد شوي',
};
async function post(url, body, form = false) {
  const res = await fetch(url, {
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
const shopPath = () => `projects/${FIREBASE.projectId}/databases/(default)/documents/shops/${session.uid}`;
const docId = key => encodeURIComponent(String(key)).replace(/\./g, '%2E');

async function fs(path, body) {
  const res = await fetch(`${base()}${path}`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Authorization: `Bearer ${await token()}` },
    body: JSON.stringify(body),
  });
  const json = await res.json().catch(() => ({}));
  if (!res.ok) {
    const msg = Array.isArray(json) ? json[0]?.error?.message : json?.error?.message;
    throw new Error(res.status === 403 ? 'السحابة رفضت: تأكد من الحساب' : (msg || `HTTP ${res.status}`));
  }
  return json;
}

// Upload everything waiting in the outbox. Each record is one document: j = the record as JSON,
// t = the server's time when it arrived (other devices ask for "everything newer than t").
async function push() {
  const queue = await db.outbox();
  state.pending = queue.length;
  for (let i = 0; i < queue.length; i += BATCH) {
    const chunk = queue.slice(i, i + BATCH);
    const writes = [];
    for (const e of chunk) {
      const value = await db.get(e.store, e.key);
      if (!value) continue;
      writes.push({
        update: { name: `${shopPath()}/${e.store}/${docId(e.key)}`, fields: { j: { stringValue: JSON.stringify(value) } } },
        updateTransforms: [{ fieldPath: 't', setToServerValue: 'REQUEST_TIME' }],
      });
    }
    if (writes.length) await fs(':commit', { writes });
    await db.outboxDone(chunk);
    state.pending = Math.max(0, queue.length - i - chunk.length);
    emit();
  }
}

// Download what changed on other devices since the last pull of each store.
async function pull() {
  let got = 0;
  for (const store of [...db.SYNC_STORES, 'meta']) {
    let since = session.pulled?.[store] || '1970-01-01T00:00:00Z';
    for (;;) {
      const rows = await fs(`/shops/${session.uid}:runQuery`, {
        structuredQuery: {
          from: [{ collectionId: store }],
          where: { fieldFilter: { field: { fieldPath: 't' }, op: 'GREATER_THAN', value: { timestampValue: since } } },
          orderBy: [{ field: { fieldPath: 't' }, direction: 'ASCENDING' }],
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
      since = docs[docs.length - 1].fields.t.timestampValue;
      session.pulled = { ...(session.pulled || {}), [store]: since };
      save();
      if (docs.length < PAGE) break;
    }
  }
  return got;
}

// One round: send, then receive. Returns how many records came down.
export function syncNow() {
  if (!session || !configured()) return Promise.resolve(0);
  if (running) return running;
  running = (async () => {
    state.busy = true; state.error = null; emit();
    try {
      await push();
      const got = await pull();
      session.lastSync = state.lastSync = new Date().toISOString();
      save();
      return got;
    } catch (e) {
      state.error = navigator.onLine ? e.message : 'ما في إنترنت، رح نكمّل لما يرجع';
      return 0;
    } finally {
      state.busy = false; running = null;
      state.pending = (await db.outbox()).length;
      emit();
    }
  })();
  return running;
}

// Call once at start. onPulled runs when other devices' changes arrived, so the screen can refresh.
export function start(onPulled) {
  const run = async () => { const n = await syncNow(); if (n) onPulled?.(n); };
  db.setOnWrite(() => { clearTimeout(timer); timer = setTimeout(run, 2000); });
  addEventListener('online', run);
  document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'visible') run(); });
  setInterval(run, 60_000);
  run();
}
