// HUFHUF cashier, phase 1: menu, cashier, payments, shifts.
// Money is always integer fils (1 JOD = 1000 fils). Sales are never edited or deleted;
// a cancel is a separate void record.
import * as db from './db.js';
import { SEED_PRODUCTS } from './seed.js';
import * as sync from './sync.js';
import { find as findItems, norm } from './search.js';
import { readCount, readPurchase, writeSheet } from './xlsx.js';

let SHOP = { name: 'هُفهف', cliq: '', footer: 'شكراً لزيارتكم' }; // owner can change these in Settings
const brandName = () => esc(SHOP.name);
// Door with an arrow leaving it; drawn for RTL so the arrow points out toward the left.
const ICON_LOGOUT = `<svg class="ico" viewBox="0 0 24 24" aria-hidden="true" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
  <path d="M14 4h4a2 2 0 0 1 2 2v12a2 2 0 0 1-2 2h-4"/><path d="M10 16l-4-4 4-4"/><path d="M6 12h10"/></svg>`;
const ICON_SETTINGS = `<svg class="ico" viewBox="0 0 24 24" aria-hidden="true" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
  <circle cx="12" cy="12" r="3"/><path d="M19.4 15a1.7 1.7 0 0 0 .3 1.8l.1.1a2 2 0 1 1-2.8 2.8l-.1-.1a1.7 1.7 0 0 0-1.8-.3 1.7 1.7 0 0 0-1 1.5V21a2 2 0 1 1-4 0v-.1a1.7 1.7 0 0 0-1.1-1.5 1.7 1.7 0 0 0-1.8.3l-.1.1a2 2 0 1 1-2.8-2.8l.1-.1a1.7 1.7 0 0 0 .3-1.8 1.7 1.7 0 0 0-1.5-1H3a2 2 0 1 1 0-4h.1a1.7 1.7 0 0 0 1.5-1.1 1.7 1.7 0 0 0-.3-1.8l-.1-.1a2 2 0 1 1 2.8-2.8l.1.1a1.7 1.7 0 0 0 1.8.3H9a1.7 1.7 0 0 0 1-1.5V3a2 2 0 1 1 4 0v.1a1.7 1.7 0 0 0 1 1.5 1.7 1.7 0 0 0 1.8-.3l.1-.1a2 2 0 1 1 2.8 2.8l-.1.1a1.7 1.7 0 0 0-.3 1.8V9a1.7 1.7 0 0 0 1.5 1H21a2 2 0 1 1 0 4h-.1a1.7 1.7 0 0 0-1.5 1z"/></svg>`;
const CATEGORIES = [
  { id: 'tobacco', name: 'دخان' },
  { id: 'tobacco_loose', name: 'فرط' },
  { id: 'hot', name: 'ساخن' },
  { id: 'cold', name: 'بارد' },
  { id: 'snacks', name: 'سناكات' },
  { id: 'other', name: 'أخرى' },
  { id: 'all', name: 'الكل' },
];
// Sections the shop added itself: SHOP.cats = [{ id, name, removed? }]. A removed one keeps its name for old sales.
const ownCats = () => (SHOP.cats || []).filter(c => !c.removed);
const allCats = () => [...CATEGORIES.slice(0, -2), ...ownCats(), ...CATEGORIES.slice(-2)];
const pickCats = () => allCats().filter(c => c.id !== 'all');
const catName = id => [...CATEGORIES, ...(SHOP.cats || [])].find(c => c.id === id)?.name ?? id;
const catOptions = sel => pickCats().map(c => `<option value="${c.id}" ${sel === c.id ? 'selected' : ''}>${esc(c.name)}</option>`).join('');
const DEPT_OF = c => (c === 'tobacco' || c === 'tobacco_loose') ? 'tobacco' : 'goods';
const SUGAR = ['سكر عادي', 'سكر وسط', 'سكر خفيف', 'بدون سكر'];
const METHOD_NAME = { cash: 'كاش', cliq: 'كليك', credit: 'دين', split: 'مختلط', gift: 'هدية' };
const STATUS_NAME = {
  confirmed: 'مؤكد', review_variant_price: 'السعر بحاجة مراجعة', variable_price: 'سعر متغير',
  inactive_planned: 'موقوف (مخطط)', inactive: 'موقوف', supply: 'مواد للقهوة (مش للبيع)',
};

const S = {
  user: null, shift: null, products: [], users: [], customers: [],
  unsaved: [], cart: [], cat: 'tobacco', q: '', cartOpen: false, screen: 'boot',
};

/* ---------- helpers ---------- */
const $ = sel => document.querySelector(sel);
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const uuid = () => (crypto.randomUUID ? crypto.randomUUID()
  : 'xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx'.replace(/[xy]/g, c => {
    const r = crypto.getRandomValues(new Uint8Array(1))[0] & 15;
    return (c === 'x' ? r : (r & 3) | 8).toString(16);
  }));
const nowISO = () => new Date().toISOString();
const APP_V = 46; // same number as VERSION in sw.js
// Unfinished entry (a purchase, a stock count) is kept on this phone until it is saved.
const keep = (k, v) => { try { if (v == null) localStorage.removeItem(k); else localStorage.setItem(k, JSON.stringify(v)); } catch { /* private mode */ } };
// A field comes back only while what was saved under it has not changed since, so an old draft never covers a newer price.
function autoKeep(form, key, redraw) {
  const els = () => [...form.elements].filter(e => e.name && !e.readOnly && !e.disabled), val = e => (e.type === 'checkbox' ? e.checked : e.value);
  const base = Object.fromEntries(els().map(e => [e.name, val(e)])), d = kept(key); let back = false;
  const put = (e, v) => { if (e.type === 'checkbox') e.checked = v; else e.value = v; };
  if (d) for (const e of els()) if (e.name in d.v && d.base[e.name] === base[e.name] && d.v[e.name] !== base[e.name]) { put(e, d.v[e.name]); back = true; }
  if (back) {
    form.insertAdjacentHTML('afterbegin', '<p class="alert" data-kept>رجّعنا اللي كتبته وما انحفظ. راجعه واكبس حفظ، أو <button type="button" class="btn-ghost">رجّع المحفوظ</button></p>');
    form.querySelector('[data-kept] button').onclick = async () => { if (!(await askPin('رجّع المحفوظ', 'اللي كتبته وما انحفظ رح ينمسح.', 'امسحه'))) return; for (const e of els()) if (e.name in base) put(e, base[e.name]); keep(key, null); form.querySelector('[data-kept]').remove(); redraw?.(); };
    redraw?.();
  }
  const save = () => { const v = {}, b = {}; for (const e of els()) if (e.name in base && val(e) !== base[e.name]) { v[e.name] = val(e); b[e.name] = base[e.name]; } keep(key, Object.keys(v).length ? { v, base: b } : null); };
  form.addEventListener('input', save); form.addEventListener('change', save);
  return () => { form.removeEventListener('input', save); form.removeEventListener('change', save); keep(key, null); };
}
const kept = k => { try { return JSON.parse(localStorage.getItem(k)); } catch { return null; } };
const errText = e => `نسخة ${APP_V}: ${String(e?.name || '')} ${String(e?.message || e || '').slice(0, 60)}`;

/* ---------- barcodes ----------
   Stored barcodes are never rewritten. Comparing ignores spaces, Arabic digits and leading zeros,
   because one phone reads a code as 12 digits and another reads the same code as 13 with a 0 in front.
   An item can have more than one (a carton and a pack): the first is `barcode`, the others are in `more_barcodes`. */
const cleanCode = v => String(v ?? '').replace(/[٠-٩]/g, d => '٠١٢٣٤٥٦٧٨٩'.indexOf(d)).replace(/[\s\u0000-\u001f\u200b-\u200f\u202a-\u202e\ufeff]/g, '');
const codeKey = v => { const c = cleanCode(v); return /^\d{8,}$/.test(c) ? c.replace(/^0+(?=\d)/, '') : c; };
const codesOf = p => [p.barcode, ...(p.more_barcodes || [])].filter(Boolean);
const hasCode = (p, code) => { const k = codeKey(code); return !!k && codesOf(p).some(c => codeKey(c) === k); };
function byCode(code, list = S.products) { const hits = list.filter(p => !p.merged_into && hasCode(p, code)); return hits.find(p => visible(p)) || hits[0] || null; }
// The first barcode of an item is never replaced: another one is added next to it.
const withCode = (p, code) => (hasCode(p, code) ? p : p.barcode ? { ...p, more_barcodes: [...(p.more_barcodes || []), code] } : { ...p, barcode: code });

export function fmt(fils) {
  const sign = fils < 0 ? '-' : '';
  const a = Math.abs(Math.round(fils));
  return `${sign}${Math.floor(a / 1000)}.${String(a % 1000).padStart(3, '0')}`;
}
export function parseJOD(input) {
  let s = String(input ?? '').trim()
    .replace(/[٠-٩]/g, d => '٠١٢٣٤٥٦٧٨٩'.indexOf(d))
    .replace(/[\u200e\u200f\u202a-\u202e\u2066-\u2069\s]/g, '').replace(/^(jod|jd|دينار|د\.?أ\.?)|(jod|jd|دينار|د\.?أ\.?)$/gi, '');
  if (/^\d{1,3}([,٬،]\d{3})+[.٫]\d+$/.test(s)) s = s.replace(/[,٬،]/g, ''); // 1,250.500
  s = s.replace(/[٫,،]/g, '.').replace(/(\.\d{3})0+$/, '$1'); // 12.7500 = 12.750
  if (!s || s === '.' || !/^\d*(\.\d{0,3})?$/.test(s)) return null;
  const [a, b = ''] = s.split('.');
  return parseInt(a || '0', 10) * 1000 + parseInt((b + '000').slice(0, 3), 10);
}
const timeFmt = new Intl.DateTimeFormat('ar-JO-u-nu-latn', { timeZone: 'Asia/Amman', hour: '2-digit', minute: '2-digit' });
const dateTimeFmt = new Intl.DateTimeFormat('ar-JO-u-nu-latn', { timeZone: 'Asia/Amman', dateStyle: 'medium', timeStyle: 'short' });
const tm = iso => timeFmt.format(new Date(iso));
const dtm = iso => dateTimeFmt.format(new Date(iso));

async function sha256(text) {
  const buf = await crypto.subtle.digest('SHA-256', new TextEncoder().encode(text));
  return [...new Uint8Array(buf)].map(b => b.toString(16).padStart(2, '0')).join('');
}
const hashPin = (salt, pin) => sha256(`${salt}:${pin}`);

let toastTimer;
function toast(msg, bad = false) {
  const t = $('#toast');
  t.textContent = msg;
  t.className = 'show' + (bad ? ' bad' : '');
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => { t.className = ''; }, bad ? 5000 : 2600);
}

function logEvent(type, data = {}) {
  return {
    store: 'events',
    value: { id: uuid(), at: nowISO(), type, shiftId: S.shift?.id ?? null, userId: S.user?.id ?? null, userName: who(), data },
  };
}

// Nothing may fail silently: if something did not go through, say so on the screen.
document.addEventListener('submit', e => e.preventDefault(), true); // a form must never reload the app and lose what was typed
addEventListener('error', e => { if (e.error) toast(`صار خلل بالتطبيق. سكّره وافتحه، وإذا رجع صوّر هالرسالة (${errText(e.error)})`, true); });
addEventListener('unhandledrejection', e => {
  if (e.reason?.name === 'NotAllowedError') return; // camera or sound refused by the person
  toast(`ما زبطت العملية وما انحفظ شي. جرّب كمان مرة، وإذا ضلت صوّر هالرسالة (${errText(e.reason)})`, true);
});

if (window.visualViewport) {
  const fit = () => document.documentElement.style.setProperty('--kb', `${Math.max(0, Math.round(innerHeight - visualViewport.height - visualViewport.offsetTop))}px`);
  visualViewport.addEventListener('resize', fit); visualViewport.addEventListener('scroll', fit);
}
new MutationObserver(list => { for (const x of list) if (x.target.matches('p.warn') && !x.target.hidden) setTimeout(() => { x.target.parentElement?.querySelector('.btn-primary.btn-big')?.scrollIntoView({ block: 'nearest' }); x.target.scrollIntoView({ block: 'nearest' }); }, 0); })
  .observe(document.documentElement, { subtree: true, attributes: true, attributeFilter: ['hidden'] });

/* ---------- modals (stacked) ---------- */
function openModal(html, onMount) {
  const back = document.createElement('div');
  back.className = 'modal-back';
  back.innerHTML = `<div class="modal" role="dialog" aria-modal="true">${html}</div>`;
  $('#modal-root').appendChild(back);
  const m = back.querySelector('.modal');
  m.addEventListener('click', e => { if (e.target.closest('[data-close]')) closeModal(back); });
  onMount?.(m, back);
  const first = m.querySelector('[autofocus]');
  if (first) setTimeout(() => first.focus(), 30);
  return back;
}
function closeModal(back) {
  const root = $('#modal-root');
  (back || root.lastElementChild)?.remove();
  back?._onClose?.();
}
const modalOpen = () => $('#modal-root').children.length > 0;
const closeBtn = '<button class="x btn-ghost" data-close aria-label="إغلاق">✕</button>';

function promptModal({ title, label, kind = 'text', value = '', required = true, okText = 'تم' }) {
  return new Promise(resolve => {
    let result = null;
    const back = openModal(`
      <h2>${esc(title)} ${closeBtn}</h2>
      <form>
        <label>${esc(label)}</label>
        <input name="v" ${kind === 'money' ? 'inputmode="decimal" class="num"' : ''} value="${esc(value)}" autofocus autocomplete="off">
        <p class="warn" hidden></p>
        <div class="row" style="margin-top:14px"><button class="btn-primary btn-big" type="submit">${esc(okText)}</button></div>
      </form>`, m => {
      m.querySelector('form').addEventListener('submit', e => {
        e.preventDefault();
        const raw = m.querySelector('input').value.trim();
        const warn = m.querySelector('.warn');
        if (kind === 'money') {
          const f = parseJOD(raw);
          if (f === null) { warn.hidden = false; warn.textContent = 'اكتب المبلغ بالدينار، مثلاً 0.250'; return; }
          result = f;
        } else {
          if (required && !raw) { warn.hidden = false; warn.textContent = 'هذا الحقل مطلوب'; return; }
          result = raw;
        }
        closeModal(back);
      });
    });
    back._onClose = () => resolve(result);
  });
}

function confirmModal(title, body, okText = 'تأكيد', danger = false) {
  return new Promise(resolve => {
    let ok = false;
    const back = openModal(`
      <h2>${esc(title)} ${closeBtn}</h2>
      <p>${body}</p>
      <div class="row"><button data-close>رجوع</button><button class="${danger ? 'btn-bad' : 'btn-primary'}" data-ok>${esc(okText)}</button></div>`,
    m => m.querySelector('[data-ok]').addEventListener('click', () => { ok = true; closeModal(back); }));
    back._onClose = () => resolve(ok);
  });
}

function chooseModal(title, options) {
  return new Promise(resolve => {
    let picked = null;
    const back = openModal(`<h2>${esc(title)} ${closeBtn}</h2>
      <div class="seg">${options.map(([v, t]) => `<button class="btn-big" data-v="${esc(v)}">${esc(t)}</button>`).join('')}</div>`,
    m => m.addEventListener('click', e => { const b = e.target.closest('[data-v]'); if (b) { picked = b.dataset.v; closeModal(back); } }));
    back._onClose = () => resolve(picked);
  });
}

/* ---------- PIN ---------- */
// PIN field that opens the phone's own number pad (inputmode=numeric).
function keypadHTML(okText) {
  return `<form class="pin-form">
      <label>الرقم السري</label>
      <input class="pin-input num" type="password" inputmode="numeric" pattern="[0-9]*" maxlength="8"
        autocomplete="off" enterkeyhint="go" aria-label="الرقم السري">
      <button class="btn-primary btn-big" style="margin-top:10px">${esc(okText)}</button>
    </form>`;
}
function bindKeypad(root, onSubmit, autofocus = true) {
  const form = root.querySelector('.pin-form');
  const input = form.querySelector('.pin-input');
  input.addEventListener('input', () => { input.value = input.value.replace(/\D/g, ''); });
  form.addEventListener('submit', e => {
    e.preventDefault();
    onSubmit(input.value, () => { input.value = ''; input.focus(); });
  });
  if (autofocus) setTimeout(() => input.focus(), 50);
  return input;
}
// Five wrong tries on one name: wait, longer each time, so a number cannot be guessed by trying them all. Returns what to say, or null when right.
async function tryPin(u, pin) {
  const TRY = `hufhuf-try-${u.id}`, tr = kept(TRY) || { n: 0, until: 0 };
  if (tr.until > Date.now()) return `محاولات كثيرة. استنى ${Math.ceil((tr.until - Date.now()) / 1000)} ثانية`;
  if (await checkPin(u, pin)) { keep(TRY, null); return null; }
  const n = tr.n + 1; keep(TRY, { n, until: n >= 5 ? Date.now() + Math.min(900, 30 * 2 ** (n - 5)) * 1000 : 0 });
  return n >= 5 ? 'الرقم غلط خمس مرات أو أكثر. استنى شوي وجرّب' : 'الرقم غلط';
}
// A saved barcode is changed only by the person who opened the shift, with their own password.
// Every cancel or delete asks for the password of the account that is signed in, and stays in the change log.
function askPin(title, body, okText = 'تأكيد') {
  const u = S.users.find(x => x.id === S.user?.id && x.active);
  if (!u) return Promise.resolve(false);
  return new Promise(resolve => {
    let yes = false;
    const back = openModal(`<h2>🔒 ${esc(title)} ${closeBtn}</h2><p>${body}</p>
      <form id="own"><label>كلمة سر ${esc(u.name)}${who() !== u.name ? ` (${esc(who())})` : ''}</label><input name="opin" type="password" inputmode="numeric" class="num" autocomplete="off" autofocus>
      <p class="warn" hidden></p><button class="btn-bad btn-big" style="margin-top:12px;width:100%">${esc(okText)}</button></form>`, m => {
      m.querySelector('#own').addEventListener('submit', async e => {
        e.preventDefault(); const i = e.target.opin, wrong = await tryPin(u, i.value);
        if (wrong) { const w = e.target.querySelector('.warn'); w.hidden = false; w.textContent = wrong; i.value = ''; i.focus(); return; }
        yes = true; closeModal(back);
      });
    });
    back._onClose = () => resolve(yes);
  });
}
function askOpener(p) {
  const u = S.shift && S.users.find(x => x.id === S.shift.userId && x.active);
  if (!u) { toast('تغيير الباركود بده شفت مفتوح وكلمة سر اللي فتحه', true); return Promise.resolve(false); }
  return new Promise(resolve => {
    let yes = false;
    const back = openModal(`<h2>🔒 تغيير باركود ${closeBtn}</h2>
      <p>الباركود المحفوظ لـ <b>${esc(p.name)}</b> ما بيتغيّر إلا من فاتح الشفت: <b>${esc(S.shift.userName)}</b>.</p>
      <form id="own"><label>كلمة سر فاتح الشفت</label><input name="opin" type="password" inputmode="numeric" class="num" autocomplete="off" autofocus>
      <p class="warn" hidden></p><button class="btn-primary btn-big" style="margin-top:12px">تأكيد</button></form>`, m => {
      m.querySelector('#own').addEventListener('submit', async e => {
        e.preventDefault(); const i = e.target.opin, wrong = await tryPin(u, i.value);
        if (wrong) { const w = e.target.querySelector('.warn'); w.hidden = false; w.textContent = wrong; i.value = ''; i.focus(); return; }
        yes = true; closeModal(back);
      });
    });
    back._onClose = () => resolve(yes);
  });
}
async function checkPin(user, pin) {
  return user && user.active && (await hashPin(user.salt, pin)) === user.pinHash;
}

// Every account may do the daily work (Radwan, 2026-12-26). The record keeps who did it.
const approver = () => ({ id: S.user.id, name: who() });

/* ---------- boot ---------- */
async function reload() {
  const saved = await db.all('products'), have = new Set(saved.map(p => p.sku));
  // New items of a purchase that is still open stay in the list when another phone's changes arrive.
  S.products = [...saved, ...S.unsaved.filter(p => !have.has(p.sku))].sort((a, b) => a.sku.localeCompare(b.sku));
  if (S.products.some(p => p.status === 'review_variant_price' && p.price_fils != null)) {
    const ok = new Set((await db.all('events')).filter(e => e.type === 'product_edit' && e.data && (!e.data.from || (e.data.after?.price_fils ?? null) !== (e.data.before?.price_fils ?? null))).map(e => e.data.sku));
    for (const p of S.products) if (p.status === 'review_variant_price' && p.price_fils != null && ok.has(p.sku)) p.status = 'confirmed';
  }
  S.users = await db.all('users');
  S.customers = (await db.all('customers')).sort((a, b) => a.name.localeCompare(b.name, 'ar'));
  S.shift = (await db.all('shifts')).find(s => !s.closedAt) || null;
  SHOP = { ...SHOP, ...(await db.getMeta('shop', {})) };
  await countLoose(); await realCupCost();
}

// A phone that keeps the app open in memory never sees a new version by itself, so ask for it.
async function checkUpdate() {
  try {
    const v = +((await (await fetch('sw.js', { cache: 'no-store' })).text()).match(/hufhuf-v(\d+)/)?.[1] || 0);
    if (v <= APP_V) return;
    navigator.serviceWorker?.getRegistration?.().then(r => r?.update()).catch(() => {});
    let tried = null; try { tried = sessionStorage.getItem('upd'); sessionStorage.setItem('upd', v); } catch { tried = String(v); }
    if (S.screen === 'login' && !modalOpen() && !$('.pin-input')?.value && tried !== String(v)) { location.reload(); return; }
    if ($('#upd')) return;
    const b = document.createElement('button'); b.id = 'upd'; b.textContent = `🔄 في نسخة جديدة (${v}). اكبس هون للتحديث`;
    b.onclick = async () => { if (S.cart.length && !(await confirmModal('تحديث', 'في طلب مفتوح ورح يتفرّغ. نحدّث هلأ؟', 'حدّث'))) return; location.reload(); };
    document.body.appendChild(b);
  } catch { /* offline: next time */ }
}

async function init() {
  setTimeout(checkUpdate, 3000); setInterval(checkUpdate, 10 * 60000);
  document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'visible') checkUpdate(); });
  try { S.persisted = await navigator.storage?.persist?.(); } catch { /* not critical */ }
  if ('serviceWorker' in navigator) navigator.serviceWorker.register('sw.js').catch(() => {});
  if (!(await db.getMeta('seeded'))) {
    await db.putMany(SEED_PRODUCTS.map(p => ({ store: 'products', value: { ...p, updatedAt: db.SEED_TIME } })), { local: true });
    await db.setMeta('seeded', nowISO()); await db.setMeta('seedMarked', nowISO());
  }
  // Older phones: mark starting items nobody has touched, so they can never overwrite what others entered.
  if (!(await db.getMeta('seedMarked'))) {
    const seeded = await db.getMeta('seeded'), seedSkus = new Set(SEED_PRODUCTS.map(p => p.sku));
    const touched = new Set((await db.all('events')).filter(e => ['product_edit', 'product_add', 'barcode_link'].includes(e.type)).map(e => e.data?.sku));
    const fix = (await db.all('products')).filter(p => seedSkus.has(p.sku) && !touched.has(p.sku) && !p.barcode && p.cost_fils == null && seeded && p.updatedAt && Math.abs(new Date(p.updatedAt) - new Date(seeded)) < 120000);
    if (fix.length) await db.putMany(fix.map(p => ({ store: 'products', value: { ...p, updatedAt: db.SEED_TIME } })), { local: true });
    await db.setMeta('seedMarked', nowISO());
  }
  await reload();
  const join = location.hash.match(/join=([A-Za-z0-9]+)/)?.[1];
  if (join) history.replaceState(null, '', location.pathname + location.search);
  if (join && !sync.account()) await joinShop(join);
  else if (!S.users.length) renderSetup(); else renderLogin();
  sync.onChange(drawCloud);
  sync.start(onCloudChanges);
}

// Staff link: https://…/#join=CODE (or the code typed on the setup screen). After this the device
// keeps the shop's data, so the link opens straight to the list of names.
async function joinShop(raw) {
  const code = (String(raw).match(/join=([A-Za-z0-9]+)/)?.[1] || String(raw)).trim();
  $('#app').innerHTML = `<div class="center"><div class="card"><div class="brand">${brandName()}<small>عم نربط الجهاز بالمحل…</small></div></div></div>`;
  try {
    await sync.joinWithCode(code);
    await sync.syncNow();
    if (sync.state.error) throw new Error(sync.state.error);
    await reload();
    toast('انربط الجهاز بالمحل ✓');
  } catch (e) {
    toast(e.message || 'ما زبط الربط', true);
  }
  if (S.users.length) renderLogin(); else renderSetup();
}

// Another device's changes arrived: refresh what is on screen without losing the cart.
async function onCloudChanges() {
  await reload();
  if (S.user) S.user = S.users.find(u => u.id === S.user.id) || S.user;
  if (S.screen === 'setup' && S.users.length) renderLogin();
  else if (S.screen === 'login') renderLogin();
  else if (S.screen === 'pos') { renderTopbar(); renderGrid(); checkAlerts().catch(() => {}); refreshBoard(); }
}
function drawCloud() {
  const el = $('#cloud-ind'); if (!el) return;
  const st = sync.state;
  if (!sync.account()) { el.hidden = true; return; }
  el.hidden = false;
  el.textContent = st.busy ? '☁️ …' : st.error ? '☁️ !' : st.pending ? `☁️ ${st.pending}` : '☁️ ✓';
  el.title = st.error ? st.error : st.lastSync ? `آخر حفظ بالسحابة ${tm(st.lastSync)}` : 'الحفظ السحابي';
  el.classList.toggle('bad', Boolean(st.error));
}

/* ---------- where the app is opened: data only stays in a real browser ---------- */
const UA = navigator.userAgent;
const IN_APP = /FBAN|FBAV|FB_IAB|Instagram|WhatsApp|Snapchat|TikTok|Line\/|; wv\)/i.test(UA);
const IS_IOS = /iPhone|iPad|iPod/.test(UA);
const IS_ANDROID = /Android/.test(UA);
const STANDALONE = matchMedia('(display-mode: standalone)').matches || navigator.standalone === true;
function storageWarningHTML() {
  if (IN_APP) {
    const chrome = IS_ANDROID
      ? `<a class="btn-primary btn-big" style="display:block;text-align:center;text-decoration:none" href="intent://${location.host}${location.pathname}#Intent;scheme=https;package=com.android.chrome;end">افتح بـ Chrome</a>`
      : '';
    return `<div class="alert"><b>⚠️ انت فاتح الرابط من جوا تطبيق (واتساب أو انستغرام…)</b>
      <p>هون المعلومات بتنمسح كل مرة. افتح الرابط بـ ${IS_IOS ? 'Safari' : 'Chrome'}: كبسة على ⋮ أو ⋯ فوق، وبعدين "فتح في المتصفح".</p>${chrome}</div>`;
  }
  if (IS_IOS && !STANDALONE) {
    return `<div class="alert"><b>📌 على الآيفون:</b>
      <p>كبسة زر المشاركة ⬆️ تحت، وبعدين "إضافة إلى الشاشة الرئيسية"، وافتح التطبيق دايماً من الأيقونة. المعلومات اللي بتنحط من Safari غير اللي بتنحط من الأيقونة.</p></div>`;
  }
  if (S.persisted === false && !STANDALONE) {
    return `<div class="alert"><b>📌 عشان المعلومات تضل محفوظة:</b>
      <p>ثبّت التطبيق: من قائمة Chrome ⋮ اختار "إضافة إلى الشاشة الرئيسية" أو "تثبيت التطبيق"، وافتحه دايماً من الأيقونة. ولا تفتحه بوضع التصفح الخفي.</p></div>`;
  }
  return '';
}

/* ---------- setup (first run) ---------- */
function renderSetup() {
  S.screen = 'setup';
  $('#app').innerHTML = `<div class="center"><form class="card" id="setup">
    <div class="brand">${brandName()}<small>تجهيز أول مرة</small></div>
    ${storageWarningHTML()}
    <p class="muted">بنعمل حساب المالك. المالك بس بيشوف الكلفة والأرباح والحسابات.</p>
    <label>اسم المالك</label><input name="name" required autocomplete="off">
    <label>الرقم السري (4 أرقام أو أكثر)</label><input name="pin" type="password" inputmode="numeric" pattern="[0-9]{4,8}" required>
    <label>أعد الرقم السري</label><input name="pin2" type="password" inputmode="numeric" pattern="[0-9]{4,8}" required>
    <p class="warn" hidden></p>
    <button class="btn-primary btn-big" style="margin-top:14px">ابدأ</button>
    <button type="button" class="btn-ghost btn-big" id="restore">عندي نسخة احتياطية: استرجعها</button>
    ${sync.configured() ? `<button type="button" class="btn-ghost btn-big" id="join-code">👥 أنا موظف: عندي رابط أو كود من المالك</button>
      <button type="button" class="btn-ghost btn-big" id="cloud-restore">☁️ عندي حساب سحابي: رجّع معلوماتي</button>` : ''}
  </form></div>`;
  $('#join-code')?.addEventListener('click', async () => {
    const v = await promptModal({ title: 'رابط أو كود الموظفين', label: 'الصق الرابط اللي بعته المالك، أو اكتب الكود', okText: 'ربط' });
    if (v) joinShop(v);
  });
  $('#restore').onclick = () => restoreFlow(false);
  $('#cloud-restore')?.addEventListener('click', () => cloudSignInModal(true));
  $('#setup').addEventListener('submit', async e => {
    e.preventDefault();
    const f = new FormData(e.target);
    const warn = e.target.querySelector('.warn');
    if (f.get('pin') !== f.get('pin2')) { warn.hidden = false; warn.textContent = 'الرقمين مش متطابقين'; return; }
    const salt = uuid();
    const owner = { id: uuid(), name: String(f.get('name')).trim(), role: 'owner', salt, pinHash: await hashPin(salt, f.get('pin')), active: true, createdAt: nowISO() };
    await db.putMany([{ store: 'users', value: owner }, logEvent('owner_created', { name: owner.name })]);
    await reload();
    renderLogin();
  });
}

/* ---------- login ---------- */
// The person picks their name, then types their PIN. Nothing is pre-selected.
function renderLogin() {
  S.screen = 'login'; S.user = null; S.person = null; S.helping = null; toldIds = null;
  const users = S.users.filter(u => u.active);
  let sel = null;
  const shiftNote = S.shift ? `<p class="muted">في شفت مفتوح من ${tm(S.shift.openedAt)}</p>` : '';
  $('#app').innerHTML = `<div class="center"><div class="card" id="login">
    <div class="brand">${brandName()}<small>اختار اسمك</small></div>${shiftNote}
    <div class="user-pick">${users.map(u => `<button data-user="${u.id}" aria-pressed="false">${esc(u.name)}</button>`).join('')}</div>
    ${keypadHTML('دخول')}<p class="muted" style="text-align:center;font-size:.75rem">نسخة ${APP_V}</p>
  </div></div>`;
  const card = $('#login');
  let pinInput;
  card.querySelector('.user-pick').addEventListener('click', e => {
    const b = e.target.closest('[data-user]'); if (!b) return;
    sel = b.dataset.user;
    card.querySelectorAll('[data-user]').forEach(x => x.setAttribute('aria-pressed', x.dataset.user === sel));
    pinInput.value = '';
    pinInput.focus(); // tapping a name opens the phone's number pad straight away
  });
  pinInput = bindKeypad(card, async (pin, reset) => {
    const u = S.users.find(x => x.id === sel);
    if (!u) { toast('اختار اسمك أول', true); return; }
    const wrong = await tryPin(u, pin); if (wrong) { reset(); toast(wrong, true); return; }
    // The shared account: who is it now? Asked before anything opens, so every shift, sale and move carries a person's name.
    let person = null;
    if (u.askName) {
      const open = S.shift?.userId === u.id ? S.shift.userName : null;
      const pick = open ? await chooseModal(`في شفت مفتوح باسم ${open}`, [['me', `أنا ${open}`], ['other', 'أنا شخص ثاني']]) : 'other';
      person = pick === 'me' ? open : pick ? await promptModal({ title: '✍️ شو اسمك؟', label: 'اكتب اسمك. الشفت وكل حركاتك بتنسجل باسمك.', okText: 'كمّل' }) : null;
      person = person?.replace(/\s+/g, ' ') || null;
      if (!person) { reset(); toast('لازم تكتب اسمك عشان تدخل', true); return; }
    }
    S.user = u; S.person = person;
    sync.setWho(who());
    await db.putMany([logEvent('login')]);
    S.unseen = 0; S.tasks = 0;
    renderPOS(); checkAlerts(true).catch(() => {}); refreshBoard();
    if (u.askName && !S.shift) openShiftModal();
  }, false);
}

/* ---------- open shift: a button after login, not forced ---------- */
// take: the open shift belongs to someone else, and this person takes the drawer over. Its count closes the old shift too.
async function openShiftModal(take = false) {
  if (S.shift && !take) { openShift(); return; }
  const old = take ? S.shift : null;
  const shifts = (await db.all('shifts')).filter(s => s.closedAt).sort((a, b) => b.closedAt.localeCompare(a.closedAt));
  const last = shifts[0];
  return new Promise(resolve => {
    let opened = false;
    const back = openModal(`<h2>${old ? 'استلام الشفت' : 'فتح شفت'} ${closeBtn}</h2>
      ${sync.account() ? '' : `<p class="alert">⚠️ هالجهاز مش مربوط بالسحابة، فالبيع رح يضل عليه بس وما بيوصل للمالك. الربط مرة وحدة للجهاز: افتح رابط الموظفين اللي بعته المالك (أو الإعدادات ← ☁️ الحفظ السحابي)، وبعدها كل شي بيترفع لحاله مع كل بيعة.</p>`}
      <form id="open">
        ${S.user.askName ? '<label>شو اسمك؟</label><input name="person" autocomplete="off">' : ''}
        <label>${old ? `عدّ الدرج: كم فيه هلأ؟ (بيسكّر شفت ${esc(old.userName)} وبيفتح شفتك بنفس الرقم)` : 'كم في الدرج هلأ؟ (فكة البداية)'}</label>
        <input name="float" inputmode="decimal" class="num" placeholder="0.000" ${S.user.askName && !S.person ? '' : 'autofocus'} autocomplete="off">
        ${last && !old ? `<p class="muted">آخر إغلاق: ${esc(last.closedByName || last.userName)}، عدّ ${fmt(last.countedFils)} د.أ</p>` : ''}
        <p class="warn" hidden></p>
        <button class="btn-primary btn-big" style="margin-top:14px">${old ? 'استلم الشفت' : 'افتح الشفت'}</button>
      </form>`, m => {
      const name = m.querySelector('[name=person]'); if (name) { name.value = S.person || ''; if (!S.person) setTimeout(() => name.focus(), 30); }
      m.querySelector('#open').addEventListener('submit', async e => {
        e.preventDefault();
        const say = t => { const w = e.target.querySelector('.warn'); w.hidden = false; w.textContent = t; };
        const btn = e.target.querySelector('.btn-primary'); if (btn.disabled) return;
        const v = e.target.float.value.trim(), person = e.target.person?.value.trim().replace(/\s+/g, ' ');
        if (S.user.askName && !person) return say('اكتب اسمك، عشان الشفت ينحسب باسمك');
        if (old && v === '') return say('عدّ الدرج واكتب الرقم');
        const f = v === '' ? 0 : parseJOD(v);
        if (f === null) return say('اكتب المبلغ بالدينار، مثلاً 20 أو 15.500');
        btn.disabled = true;
        const ops = [], cur = old && (await db.get('shifts', old.id) || old), t = old && await shiftTotals(cur);
        if (cur?.closedAt) { btn.disabled = false; return say('هالشفت انسكر من جهاز ثاني. سكّر الشاشة وافتح شفت جديد'); }
        if (S.user.askName) S.person = person;
        if (old) {
          const closed = { ...cur, closedAt: nowISO(), closedById: S.user.id, closedByName: who(), countedFils: f, expectedFils: t.expectedCash, diffFils: f - t.expectedCash, note: `استلم الشفت ${who()}`, totals: t };
          ops.push({ store: 'shifts', value: closed }, closeEvent(closed));
        }
        const shift = { id: uuid(), userId: S.user.id, userName: who(), openedAt: nowISO(), openingFils: f, closedAt: null };
        S.shift = shift;
        ops.push({ store: 'shifts', value: shift }, logEvent('shift_open', { openingFils: f }));
        await db.putMany(ops);
        sync.setWho(who()); opened = true;
        closeModal(back);
        renderTopbar();
        toast(old ? 'استلمت الشفت' : 'انفتح الشفت');
      });
    });
    back._onClose = () => resolve(opened);
  });
}
const closeEvent = s => logEvent('shift_close', { shift: s.id, person: s.userName, netFils: s.totals.total, expectedFils: s.expectedFils, countedFils: s.countedFils, diffFils: s.diffFils });
// Selling, collecting debts and invoices need an open shift; offer to open one.
// In someone else's shift: either help inside it, or take the drawer over.
async function needShift() {
  if (!S.shift) return (await openShiftModal()) === true;
  if (boss() || ownShift(S.shift) || S.helping === S.shift.id) return true;
  const how = await chooseModal(`الشفت المفتوح باسم ${S.shift.userName}`, [['take', 'بستلم الشفت منه'], ['help', 'بساعده بنفس الشفت']]);
  if (how === 'take') return (await openShiftModal(true)) === true;
  if (how !== 'help') return false;
  if (S.user.askName && !S.person) { const n = await promptModal({ title: 'شو اسمك؟', label: 'فواتيرك بتنسجل باسمك' }); if (!n) return false; S.person = n; }
  S.helping = S.shift.id; renderTopbar(); return true;
}

/* ---------- POS ---------- */
const visible = p => !['inactive_planned', 'inactive', 'supply'].includes(p.status);
const cartTotal = () => S.cart.reduce((t, l) => t + l.qty * l.unitFils, 0);

function renderPOS() {
  S.screen = 'pos';
  $('#app').innerHTML = `<div class="pos">
    <header class="topbar" id="topbar"></header><nav class="strip" id="strip"></nav>
    <div class="main">
      <section class="catalog">
        <div class="searchbar">
          <input id="q" type="search" placeholder="ابحث أو امسح باركود" value="${esc(S.q)}" autocomplete="off">
          <button data-act="camera" aria-label="مسح بالكاميرا">📷</button>
        </div>
        <nav class="tabs">${tabsHTML()}</nav>
        <div class="grid" id="grid"></div>
      </section>
      <aside class="cart ${S.cartOpen ? 'open' : ''}" id="cart"></aside>
    </div>
  </div>`;
  $('#q').addEventListener('input', e => { S.q = e.target.value; renderGrid(); });
  renderTopbar(); renderStrip();
  renderGrid();
  renderCart();
}

function renderTopbar() {
  const bar = $('#topbar'); if (!bar) return;
  bar.innerHTML = `
    <span class="brand" style="color:#fff;font-size:1.3rem">${brandName()}</span>
    <span class="net ${navigator.onLine ? '' : 'off'}" title="${navigator.onLine ? 'متصل' : 'بدون إنترنت، البيع شغال'}"></span>
    <span class="who">${esc(who())}<br>${S.shift ? `شفت ${S.shift.userName === who() ? '' : esc(S.shift.userName) + ' '}من ${tm(S.shift.openedAt)}` : 'ما في شفت مفتوح'}</span>
    <span class="cloud" id="cloud-ind" hidden></span>
    <span class="spacer"></span>
    ${S.shift ? `<button data-act="sales">الفواتير</button><button data-act="shift">الشفت</button>`
      : '<button data-act="openShift" class="btn-primary">فتح شفت</button><button data-act="sales">الفواتير</button>'}
    ${boss() ? `<button data-act="coffee" title="أداء القهوة">☕<span class="lbl">القهوة</span></button>` : ''}
    <button data-act="money" title="مشتريات ومصاريف">💸<span class="lbl">مصاريف</span></button>
    <button data-act="admin" aria-label="الإعدادات">${ICON_SETTINGS}<span class="lbl">الإعدادات</span></button>
    <button data-act="lock" class="logout" aria-label="تسجيل خروج" title="تسجيل خروج">${ICON_LOGOUT}<span class="lbl">خروج</span></button>`;
  drawCloud();
}

function tabsHTML() {
  if (!allCats().some(c => c.id === S.cat)) S.cat = 'all'; // its section was removed
  return allCats().map(c => `<button data-act="cat" data-cat="${c.id}" aria-pressed="${S.cat === c.id}">${esc(c.name)}</button>`).join('');
}
// Shown to the owner only, never on a staff account.
const costTag = p => { if (!boss() || isService(p) || isMix(p)) return ''; const c = isHotDrink(p) ? drinkCost(p).total : p.cost_fils; return `<span class="cost num">${c != null ? `كلفة ${fmt(c)}` : 'بدون كلفة'}</span>`; };
function renderGrid() {
  const nav = $('.tabs'), tabs = tabsHTML();
  if (nav && nav.dataset.key !== JSON.stringify(allCats())) { nav.dataset.key = JSON.stringify(allCats()); nav.innerHTML = tabs; }
  const q = S.q.trim().toLowerCase();
  let list = S.products.filter(visible);
  if (q) list = findItems(list, q, p => p.name, p => p.sku.toLowerCase() === q || hasCode(p, q));
  else if (S.cat !== 'all') list = list.filter(p => p.category === S.cat);
  const opener = !q && S.cat === 'tobacco_loose' ? '<button class="prod tobacco" data-act="openPack" style="border-style:dashed"><span class="name">🚬 افتح باكيت</span><span class="price">+20 سيجارة</span></button>' : '';
  $('#grid').innerHTML = opener || list.length ? opener + list.map(p => `
    <button class="prod ${p.department === 'tobacco' ? 'tobacco' : ''} ${p.status === 'review_variant_price' ? 'review' : ''}" data-act="add" data-sku="${p.sku}">
      <span class="name">${esc(p.name)}</span>
      <span class="price num">${p.price_presets ? 'سعر متغير' : p.price_fils == null ? 'بدون سعر' : fmt(p.price_fils)}${p.by_weight ? '/كيلو' : ''}</span>${costTag(p)}${isLoose(p) ? `<span class="muted" style="font-size:.75rem">${p.pair_fils ? `الثنتين ${fmt(p.pair_fils)} · ` : ''}باقي ${qtyFmt(S.loose.get(p.sku) || 0)}</span>` : ''}
    </button>`).join('') : '<div class="empty">ما في أصناف</div>';
}

function renderCart() {
  const total = cartTotal();
  const count = S.cart.reduce((t, l) => t + l.qty, 0);
  $('#cart').className = `cart ${S.cartOpen ? 'open' : ''}`;
  $('#cart').innerHTML = `
    <div class="cart-head"><b>الطلب</b><span class="spacer"></span>
      ${S.cart.length ? '<button class="btn-ghost" data-act="clear">تفريغ</button>' : ''}</div>
    <div class="cart-lines">${S.cart.length ? S.cart.map(l => `
      <div class="line">
        <div><div class="lname">${esc(l.name)}${l.gift ? ' <span class="badge">هدية</span>' : ''}</div>
          <div class="lmeta num">${fmt(l.unitFils)} × ${l.qty} = ${fmt(l.unitFils * l.qty)}${l.overriddenBy ? ' <span class="badge">سعر معدل</span>' : ''}</div></div>
        <div class="qty">
          <button data-act="dec" data-key="${l.key}" aria-label="ناقص">−</button>
          <b class="num">${l.qty}</b>
          <button data-act="inc" data-key="${l.key}" aria-label="زائد">+</button>
        </div>
        <div class="chips">
          ${l.category === 'hot' ? SUGAR.map(s => `<button class="chip" data-act="note" data-key="${l.key}" data-note="${s}" aria-pressed="${l.note === s}">${s}</button>`).join('') : ''}
          ${!l.gift ? `<button class="chip" data-act="price" data-key="${l.key}">تعديل السعر</button>` : ''}
        </div>
      </div>`).join('') : '<p class="muted" style="text-align:center;padding:20px">اختار صنف أو امسح باركود</p>'}</div>
    <div class="cart-foot">
      <button class="cart-toggle btn-ghost" data-act="toggleCart" style="width:100%;margin-bottom:6px">${S.cartOpen ? 'إخفاء التفاصيل ▾' : `عرض الطلب (${count}) ▴`}</button>
      <div class="total"><span>المجموع</span><span class="num">${fmt(total)}</span></div>
      <button class="btn-primary btn-big" data-act="pay" ${S.cart.length ? '' : 'disabled'}>الدفع</button>
    </div>`;
}

function addToCart(p, unitFils = p.price_fils, gift = false) {
  const same = S.cart.find(l => l.sku === p.sku && l.unitFils === unitFils && !l.note && !l.overriddenBy && l.gift === gift);
  if (same) { same.qty++; S.cart = [same, ...S.cart.filter(l => l !== same)]; } // the last item rung is always on top
  else S.cart.unshift({ key: uuid(), sku: p.sku, name: p.name, category: p.category, department: p.department, listFils: p.price_fils ?? unitFils, unitFils, qty: 1, note: null, gift, overriddenBy: null });
  renderCart();
}

async function addByWeight(p) {
  const v = await promptModal({ title: `${p.name} (بالوزن)`, label: `السعر ${fmt(p.price_fils)} للكيلو. كم الوزن؟ (مثلاً 250غ أو 0.25)`, value: '' });
  if (v == null) return;
  const t = String(v).trim(); const kg = GRAMS_RE.test(t) ? parseQty(t) : (parseQty(t) > 20 ? parseQty(t) / 1000 : parseQty(t)); // a bare 250 means grams
  if (!kg) { toast('اكتب الوزن، مثلاً 250غ', true); return; }
  const unit = Math.round(kg * p.price_fils), label = kg < 1 ? `${Math.round(kg * 1000)} غ` : `${qtyFmt(+kg.toFixed(3))} كيلو`;
  S.cart.unshift({ key: uuid(), sku: p.sku, name: `${p.name} (${label})`, category: p.category, department: p.department, listFils: unit, unitFils: unit, qty: 1, note: null, gift: false, overriddenBy: null, weightKg: +kg.toFixed(3) });
  renderCart();
}

async function firstPrice(p) {
  const f = await promptModal({ title: `سعر ${p.name}`, label: `ما إله سعر بيع لسا. السعر ${p.by_weight ? 'للكيلو' : 'للحبة'} (بينحفظ للصنف):`, kind: 'money', value: '' });
  if (f == null) return; if (!(f > 0)) { toast('اكتب سعر أكبر من صفر', true); return; }
  const now = await db.get('products', p.sku);
  if (now.price_fils == null) await db.putMany([{ store: 'products', value: { ...now, price_fils: f, updatedAt: nowISO() } }, logEvent('product_edit', { sku: p.sku, before: { name: now.name, price_fils: null }, after: { name: now.name, price_fils: f } })]);
  await reload(); renderGrid(); addProduct(S.products.find(x => x.sku === p.sku));
}
function addProduct(p) {
  if (isService(p)) { openTransfer(); return; } // a transfer moves cash and CliQ, it is not sold from the list
  if (p.price_fils == null && !p.price_presets) { firstPrice(p); return; }
  if (isLoose(p)) { addLoose(p); return; }
  if (p.category === 'tobacco_loose' && p.price_fils != null) { addOldLoose(p); return; }
  if (p.by_weight) { addByWeight(p); return; }
  if (p.price_presets) {
    const back = openModal(`<h2>${esc(p.name)} ${closeBtn}</h2>
      <div class="seg">${p.price_presets.map(f => `<button class="btn-big" data-f="${f}">${f === 0 ? 'هدية' : fmt(f)}</button>`).join('')}</div>`,
    m => m.addEventListener('click', e => {
      const b = e.target.closest('[data-f]'); if (!b) return;
      const f = Number(b.dataset.f);
      addToCart(p, f, f === 0);
      closeModal(back);
    }));
    return;
  }
  addToCart(p);
}

/* ---------- loose cigarettes ----------
   A pack is opened from the stock: one pack less, 20 cigarettes more on that kind's own loose item.
   One cigarette has a price and two together have another; the cart puts pairs together by itself. */
const PACK_STICKS = 20;
const brandOf = n => (/(^|\W)ld(\W|$)/i.test(n) ? 'ld' : /win/i.test(n) ? 'win' : /marl/i.test(n) ? 'marl' : /gold/i.test(n) ? 'gold' : n.trim().split(/\s+/)[0].toLowerCase());
const LOOSE_SET = { ld: { one: 150, two: 250 }, win: { one: 200, two: null } }; // Radwan, 2026-12-27
// "Winston فرط" and the like were made by hand and take nothing off the stock. They now sell from the pack that is really open.
async function addOldLoose(p) {
  const n = /سيجارتين/.test(p.name) ? 2 : 1, mine = () => S.products.filter(x => isLoose(x) && visible(x) && brandOf(x.name) === brandOf(p.name) && (S.loose.get(x.sku) || 0) - looseInCart(x.sku) >= n);
  const open = mine();
  const how = open.length === 1 ? open[0].sku : await chooseModal(open.length ? `${p.name}: من أي باكيت؟` : `${p.name}: ما في باكيت مفتوح`, [...open.map(x => [x.sku, `${x.name} (باقي ${qtyFmt(S.loose.get(x.sku) - looseInCart(x.sku))})`]), ['open', '🚬 افتح باكيت'], ['sell', 'بيع بدون خصم من المخزون']]);
  if (!how) return;
  if (how === 'sell') { addToCart(p); return; }
  if (how === 'open') { openPackModal(p.name.replace(/فرط|طقة|طويل|عرض|سيجارتين/g, '').trim()); return; }
  addLoose(S.products.find(x => x.sku === how), n);
}
const isLoose = p => Boolean(p?.open_from);
// A paper cup costs what its own purchase really cost: total paid / cups in it. Older cups go first, so the price moves on when they run out.
async function realCupCost() {
  const c = cupItem(); if (!c) { S.cupFils = null; return; }
  const mv = (await db.all('stock_moves')).filter(m => m.sku === c.sku), dead = new Set(mv.filter(m => m.kind === 'purchase_void').map(m => m.refId));
  let left = stockOf(mv), unit = null;
  for (const m of mv.filter(m => m.kind === 'purchase' && m.qty > 0 && m.costFils > 0 && !dead.has(m.refId)).sort((a, b) => b.at.localeCompare(a.at))) { unit = m.costFils / m.qty; left -= m.qty; if (left <= 0) break; }
  S.cupFils = unit == null ? null : +unit.toFixed(1);
}
// Cups and sugar written as an expense ("600 كاسة ...", "10 كيلو") are goods: they go into the stock with their real cost, once, and the
// money stays exactly as it was written. Fixed ids, so two phones doing it give one record.
const goodsIn = e => {
  if (e.voidedAt || e.legacy || !(e.amountFils > 0)) return null;
  const t = `${e.kindName || ''} ${e.note || ''}`.replace(/[٠-٩]/g, d => '٠١٢٣٤٥٦٧٨٩'.indexOf(d)), sum = re => [...t.matchAll(re)].reduce((a, m) => a + Number(m[1]), 0);
  if (e.kind === 'cups') { const n = sum(/(\d+)\s*(?:كاس|cup)/gi); return n >= 10 ? { what: 'cup', qty: n } : null; }
  if (e.kind === 'other' && SUGAR_RE.test(e.kindName || '')) { const n = sum(/(\d+(?:\.\d+)?)\s*(?:كيلو|كغ|kg)/gi); return n ? { what: 'sugar', qty: n } : null; }
  return null;
};
let linking = false;
async function linkExpenses() {
  if (linking || !boss()) return false;
  if (sync.account() && (sync.state.error || !(Date.now() - Date.parse(sync.state.lastSync) < 6e5))) return false; // only with everybody's sales on this phone
  linking = true;
  try {
    const [exps, moves, sales, voids] = await Promise.all([db.all('expenses'), db.all('stock_moves'), db.all('sales'), db.all('voids')]);
    const done = new Set(moves.map(m => m.refId)), todo = exps.map(e => [e, goodsIn(e)]).filter(([e, g]) => g && !done.has(e.id)).sort((a, b) => a[0].at.localeCompare(b[0].at)); if (!todo.length) return false;
    const dead = new Set(voids.map(v => v.saleId)), ops = [];
    for (const what of ['cup', 'sugar']) {
      const mine = todo.filter(x => x[1].what === what); if (!mine.length) continue;
      const item = what === 'cup' ? await ensureCup() : await ensureSugar(), first = mine[0][0].at, bought = moves.some(m => m.sku === item.sku && m.kind === 'purchase' && m.at < first);
      for (const [e, g] of mine) ops.push({ store: 'stock_moves', value: { id: `link-${e.id}`, at: e.at, sku: item.sku, qty: g.qty, kind: 'purchase', refId: e.id, costFils: e.amountFils, fromExpense: true } });
      let used = 0; if (!bought) for (const s of sales) if (s.at > first && !dead.has(s.id) && !s.legacy) for (const l of s.lines) if (l.category === 'hot' && !l.uses?.some(u => u.sku === item.sku)) used += l.qty;
      if (what === 'sugar') used = +(used / sugarPer()).toFixed(3);
      if (used) ops.push({ store: 'stock_moves', value: { id: `link-${mine[0][0].id}-use`, at: new Date(Date.parse(first) + 1).toISOString(), sku: item.sku, qty: -used, reason: 'use', refId: mine[0][0].id } });
      const [e, g] = mine[mine.length - 1];
      if (!(item.last_bought_at > e.at && item.cost_fils != null)) ops.push({ store: 'products', value: { ...item, cost_fils: Math.round(e.amountFils / g.qty), last_bought_at: e.at, updatedAt: nowISO() } });
    }
    ops.push(logEvent('linked', { items: todo.map(([e, g]) => `${g.what === 'cup' ? 'كاسات كرتون' : 'سكر'}: ${qtyFmt(g.qty)} بـ ${fmt(e.amountFils)}`) }));
    await db.putMany(ops); await reload(); return true;
  } finally { linking = false; }
}
async function countLoose() { // cigarettes left per kind, for the selling screen
  S.loose = new Map();
  if (!S.products.some(isLoose)) return;
  const lv = await stockLevels(); for (const p of S.products) if (isLoose(p)) S.loose.set(p.sku, +(lv.get(p.sku)?.qty ?? 0).toFixed(3));
}
const looseInCart = sku => S.cart.reduce((a, l) => a + (l.sku === sku ? l.qty * (l.units || 1) : 0), 0);
function pairUp(p) { // 3 cigarettes = one pair and one single; a price changed by hand is left alone
  const mine = l => l.sku === p.sku && !l.gift && !l.overriddenBy;
  const n = S.cart.filter(mine).reduce((a, l) => a + l.qty * (l.units || 1), 0), at = S.cart.findIndex(mine);
  const line = (qty, units, fils) => ({ key: uuid(), sku: p.sku, name: units === 2 ? `${p.name} (سيجارتين)` : p.name, category: p.category, department: p.department, listFils: fils, unitFils: fils, qty, units, note: null, gift: false, overriddenBy: null });
  const two = p.pair_fils ? Math.floor(n / 2) : 0, one = n - two * 2, rest = S.cart.filter(l => !mine(l));
  rest.splice(at < 0 ? rest.length : at, 0, ...(two ? [line(two, 2, p.pair_fils)] : []), ...(one ? [line(one, 1, p.price_fils)] : []));
  S.cart = rest;
}
async function addLoose(p, n = 1, top = true) {
  if (looseInCart(p.sku) + n > (S.loose.get(p.sku) || 0)) {
    const how = await chooseModal(`${p.name}: الباقي ${qtyFmt(S.loose.get(p.sku) || 0)}`, [['open', '🚬 افتح باكيت جديد وكمّل'], ['sell', 'بيع بدون فتح باكيت']]);
    if (!how || (how === 'open' && !(await openPack(S.products.find(x => x.sku === p.open_from))))) return;
  }
  S.cart[top ? 'unshift' : 'push']({ key: uuid(), sku: p.sku, qty: n, units: 1, gift: false, overriddenBy: null });
  pairUp(p); renderCart();
}
let opening = false; // two quick taps must not open two packs
async function openPack(pack) {
  if (!pack || opening || !(await needShift())) return false;
  opening = true;
  try {
    const left = (await stockLevels()).get(pack.sku), set = LOOSE_SET[brandOf(pack.name)], had = await db.get('products', `${pack.sku}-F`);
    const old = S.products.find(x => x.category === 'tobacco_loose' && !x.open_from && x.price_fils != null && !/سيجارتين/.test(x.name) && brandOf(x.name) === brandOf(pack.name));
    const price = await new Promise(resolve => {
      let out = null;
      const now = had ? { one: had.price_fils, two: had.pair_fils || null } : set || { one: old?.price_fils ?? null, two: null };
      const back = openModal(`<h2>فتح باكيت للفرط ${closeBtn}</h2><p><b>${esc(pack.name)}</b>: بينقص باكيت واحد، وبتزيد ${PACK_STICKS} سيجارة فرط.${!left?.known ? '<br>عدد الباكيتات مش مسجّل بالنظام، فاعملوله جرد.' : left.qty < 1 ? '<br><b>بالنظام ما ضل باكيتات من هالنوع.</b>' : `<br>المخزون: ${qtyFmt(left.qty)} باكيت.`}</p>
        <form id="opf">${set ? `<p>السيجارة بـ <b class="num">${fmt(now.one)}</b>${now.two ? ` · الثنتين بـ <b class="num">${fmt(now.two)}</b>` : ''}</p>` : `<div class="row"><div><label>بكم السيجارة؟ (دينار)</label><input name="one" inputmode="decimal" class="num" value="${now.one != null ? fmt(now.one) : ''}" autocomplete="off" autofocus></div>
          <div><label>الثنتين مع بعض (اختياري)</label><input name="two" inputmode="decimal" class="num" value="${now.two ? fmt(now.two) : ''}" autocomplete="off"></div></div>`}
        <p class="warn" hidden></p><button class="btn-primary btn-big" style="margin-top:12px;width:100%" data-ok>افتح الباكيت</button></form>`, m => {
        m.querySelector('#opf').addEventListener('submit', e => {
          e.preventDefault(); const f = e.target, say = t => { const w = f.querySelector('.warn'); w.hidden = false; w.textContent = t; };
          if (set) { out = now; closeModal(back); return; }
          const one = parseJOD(f.one.value), two = f.two.value.trim() ? parseJOD(f.two.value) : null;
          if (!one) return say('اكتب سعر السيجارة، مثلاً 0.250');
          if (f.two.value.trim() && !(two > one)) return say('سعر الثنتين لازم يكون أكثر من سعر الوحدة');
          out = { one, two }; closeModal(back);
        });
      });
      back._onClose = () => resolve(out);
    });
    if (!price) return false;
    const at = nowISO(), id = uuid(), sku = `${pack.sku}-F`, was = await db.get('products', sku); // the same code on every phone, so one kind never gets two loose items
    const cost = pack.cost_fils != null ? Math.round(pack.cost_fils / PACK_STICKS) : was?.cost_fils ?? null, ops = [];
    if (!was) ops.push({ store: 'products', value: { sku, name: `${pack.name} فرط`, category: 'tobacco_loose', department: 'tobacco', price_fils: price.one, pair_fils: price.two, cost_fils: cost, open_from: pack.sku, barcode: null, status: 'confirmed', units_per_pack: null, parent_sku: null, updatedAt: at } });
    else if (cost !== (was.cost_fils ?? null) || price.one !== was.price_fils || price.two !== (was.pair_fils ?? null)) ops.push({ store: 'products', value: { ...was, cost_fils: cost, price_fils: price.one, pair_fils: price.two, updatedAt: at } });
    const mv = (part, k, qty) => ({ store: 'stock_moves', value: { id: `${id}-${part}`, at, sku: k, qty, kind: 'opened', refId: id, shiftId: S.shift.id, userId: S.user.id, userName: who() } });
    await db.putMany([...ops, mv('p', pack.sku, -1), mv('s', sku, PACK_STICKS), logEvent('pack_open', { open: id, sku: pack.sku, name: pack.name, one: price.one, two: price.two })]);
    await reload(); toast(`انفتح باكيت ${pack.name}: +${PACK_STICKS} سيجارة`); return true;
  } finally { opening = false; if (S.screen === 'pos') renderGrid(); }
}
// Packs opened in this shift that were not taken back, newest first.
async function openedPacks(shiftId) {
  const ev = (await db.all('events')).filter(e => e.shiftId === shiftId), back = new Set(ev.filter(e => e.type === 'pack_unopen').map(e => e.data.open));
  return ev.filter(e => e.type === 'pack_open' && !back.has(e.data.open)).sort((a, b) => b.at.localeCompare(a.at));
}
async function openPackModal(find = '') {
  if (!(await needShift())) return;
  const lv = await stockLevels(), done = (await openedPacks(S.shift.id)).filter(e => seesShift(S.shift) || byMe(e));
  const packs = S.products.filter(p => p.category === 'tobacco' && visible(p));
  openModal(`<h2>🚬 أي باكيت بدك تفتح؟ ${closeBtn}</h2><input id="oq" type="search" value="${esc(find)}" placeholder="ابحث عن النوع" autocomplete="off">
    <div class="list" id="ol" style="max-height:48dvh;overflow:auto;margin-top:8px"></div>
    ${done.length ? `<h3>انفتح بهالشفت (${done.length})</h3><div class="list">${done.slice(0, 20).map(e => `<div class="item row"><span>${esc(e.data.name)} <span class="muted">${tm(e.at)} · ${esc(e.userName)}</span></span><button class="btn-ghost" data-un="${e.data.open}" data-sku="${e.data.sku}" style="flex:none">إلغاء</button></div>`).join('')}</div>` : ''}`, (m, back) => {
    const draw = () => {
      const q = m.querySelector('#oq').value.trim(), list = q ? findItems(packs, q, p => p.name, p => hasCode(p, q)) : packs;
      m.querySelector('#ol').innerHTML = list.map(p => { const r = lv.get(p.sku), n = S.loose.get(`${p.sku}-F`); return `<button type="button" class="item row" style="text-align:start" data-pack="${p.sku}"><b>${esc(p.name)}</b><span class="muted" style="flex:none;font-size:.85rem">${r?.known ? `${qtyFmt(+r.qty.toFixed(3))} باكيت` : 'عدده مش مسجّل'}${n ? ` · فرط ${qtyFmt(n)}` : ''}</span></button>`; }).join('') || '<p class="muted">ما لقينا هالنوع</p>';
    };
    m.querySelector('#oq').addEventListener('input', draw); draw();
    const pick = async p => { if (await openPack(p)) { closeModal(back); actions.cat({ dataset: { cat: 'tobacco_loose' } }); } };
    back._onScan = code => { const p = byCode(code); if (p && packs.includes(p)) pick(p); else toast('هالباركود مش لباكيت دخان مسجّل', true); };
    m.addEventListener('click', async e => {
      const b = e.target.closest('[data-pack]'); if (b) { pick(S.products.find(p => p.sku === b.dataset.pack)); return; }
      const u = e.target.closest('[data-un]'); if (!u || u.disabled) return;
      const sku = `${u.dataset.sku}-F`, id = u.dataset.un, pack = S.products.find(p => p.sku === u.dataset.sku);
      if ((S.loose.get(sku) || 0) - looseInCart(sku) < PACK_STICKS) { toast('انباع من هالباكيت، فما بينلغى', true); return; }
      if (!(await askPin('إلغاء فتح الباكيت', `بيرجع باكيت <b>${esc(pack?.name)}</b> للمخزون وبتنقص ${PACK_STICKS} سيجارة فرط.`, 'إلغاء الفتح'))) return;
      u.disabled = true;
      const at = nowISO(), mv = (part, k, qty) => ({ store: 'stock_moves', value: { id: `${id}-u${part}`, at, sku: k, qty, kind: 'unopened', refId: id, shiftId: S.shift?.id ?? null, userId: S.user.id, userName: who() } });
      await db.putMany([mv('p', u.dataset.sku, 1), mv('s', sku, -PACK_STICKS), logEvent('pack_unopen', { open: id, sku: u.dataset.sku, name: pack?.name })]);
      await reload(); closeModal(back); renderGrid(); toast('رجع الباكيت للمخزون');
    });
  });
}

const actions = {
  openPack: () => openPackModal(),
  cat: el => { S.cat = el.dataset.cat; S.q = ''; $('#q').value = ''; document.querySelectorAll('.tabs button').forEach(b => b.setAttribute('aria-pressed', b.dataset.cat === S.cat)); renderGrid(); },
  add: el => addProduct(S.products.find(p => p.sku === el.dataset.sku)),
  inc: el => { const l = S.cart.find(x => x.key === el.dataset.key), p = l.units && !l.overriddenBy && S.products.find(x => x.sku === l.sku); if (p) { addLoose(p, l.units, false); return; } l.qty++; renderCart(); },
  dec: el => { const l = S.cart.find(x => x.key === el.dataset.key); l.qty--; if (l.qty <= 0) S.cart = S.cart.filter(x => x !== l); renderCart(); },
  note: el => { const l = S.cart.find(x => x.key === el.dataset.key); l.note = l.note === el.dataset.note ? null : el.dataset.note; renderCart(); },
  price: async el => {
    const l = S.cart.find(x => x.key === el.dataset.key);
    const owner = approver();
    const f = await promptModal({ title: `سعر ${l.name}`, label: `السعر الأصلي ${fmt(l.listFils)} د.أ. السعر الجديد للحبة:`, kind: 'money', value: fmt(l.unitFils) });
    if (f === null) return;
    l.unitFils = f; l.overriddenBy = { id: owner.id, name: owner.name };
    renderCart();
  },
  clear: async () => { if (await confirmModal('تفريغ الطلب', 'بدك تمسح كل الأصناف من الطلب؟', 'تفريغ', true)) { S.cart = []; renderCart(); } },
  toggleCart: () => { S.cartOpen = !S.cartOpen; renderCart(); },
  pay: async () => { if (await needShift()) openPayment(); },
  sales: () => (S.shift ? openSales() : openFind()),
  shift: () => openShift(),
  openShift: () => openShiftModal(),
  money: () => openMoney(),
  transfer: () => openTransfer(),
  coffee: () => { if (boss()) openAdmin('perf', 'coffee'); },
  admin: () => openAdmin(),
  tasks: () => openAdmin('tasks'), count: () => openAdmin('stock'), shifts: () => openAdmin('shifts'), alerts: () => { if (boss()) openAdmin('alerts'); },
  lock: () => { S.cart = []; renderLogin(); },
  camera: () => openScanner(code => handleScan(code)),
};

document.addEventListener('click', e => {
  if (e.target.closest('#modal-root')) return;
  const el = e.target.closest('[data-act]');
  if (el && actions[el.dataset.act]) actions[el.dataset.act](el, e);
});
window.addEventListener('online', () => S.screen === 'pos' && $('.net')?.classList.remove('off'));
window.addEventListener('offline', () => S.screen === 'pos' && $('.net')?.classList.add('off'));

/* ---------- barcode: keyboard-wedge scanners type fast and end with Enter ---------- */
let scanBuf = '', scanLast = 0;
document.addEventListener('keydown', e => {
  const t = performance.now();
  if (e.target?.dataset && 'scanTarget' in e.target.dataset) { // barcode fields take scans directly, but a scan is never glued to the code already there
    const el = e.target;
    if (e.key === 'Enter') {
      if (scanBuf.length >= 4 && t - scanLast < 80 && el.value.endsWith(scanBuf) && el.value.length > scanBuf.length) {
        e.preventDefault(); e.stopPropagation(); const code = scanBuf;
        el.value = el.value.slice(0, -code.length); el.dispatchEvent(new Event('input', { bubbles: true }));
        handleScan(code);
      }
      scanBuf = '';
    } else if (e.key.length === 1) { if (t - scanLast > 80) scanBuf = ''; scanBuf += e.key; scanLast = t; }
    return;
  }
  if (e.key === 'Enter') {
    if (scanBuf.length >= 4 && t - scanLast < 80) {
      e.preventDefault();
      const code = scanBuf;
      const el = e.target;
      if (el && !el.readOnly && typeof el.value === 'string' && el.value.endsWith(code)) {
        el.value = el.value.slice(0, -code.length);
        el.dispatchEvent(new Event('input', { bubbles: true }));
      }
      handleScan(code);
    }
    scanBuf = '';
    return;
  }
  if (e.key.length === 1) {
    if (t - scanLast > 80) scanBuf = '';
    scanBuf += e.key; scanLast = t;
  }
}, true);

// Items that look like a typed name, as buttons: so an item that exists is used and not added twice.
function likeHTML(name) {
  const n = norm(name); if (n.length < 2) return '';
  const exact = S.products.filter(p => norm(p.name) === n), l = (exact.length ? exact : findItems(S.products, name)).slice(0, 5);
  return l.length ? `<p class="muted" style="margin:6px 0 4px;font-size:.85rem">موجود عندك؟ اكبس عليه بدل ما تزيده مرة ثانية:</p><div class="chips">${l.map(p => useBtn(p)).join('')}</div>` : '';
}
const useBtn = (p, text = p.name) => `<button type="button" class="chip" data-use="${p.sku}">${esc(text)}</button>`;
const sameName = (name, not) => S.products.find(p => p.sku !== not && norm(p.name) === norm(name));

function handleScan(raw) {
  const code = cleanCode(raw);
  if (S.screen !== 'pos' || !code) return;
  if (modalOpen()) { $('#modal-root').lastElementChild._onScan?.(code); return; } // the open screen decides what a scan means
  const p = byCode(code);
  if (p) {
    if (!visible(p)) { toast(`${p.name}: ${STATUS_NAME[p.status] ?? 'موقوف'}`, true); return; }
    addProduct(p); toast(`+ ${p.name}`); return;
  }
  const back = openModal(`<h2>باركود جديد ${closeBtn}</h2>
    <p>الباركود <b class="num">${esc(code)}</b> مش مربوط بأي صنف.</p>
    <button class="btn-primary btn-big" data-link>اربطه بصنف</button>`, m => {
    m.querySelector('[data-link]').onclick = async () => {
      closeModal(back);
      const p2 = await pickProduct('اختار الصنف لهذا الباركود');
      if (!p2) return;
      const now = (await db.get('products', p2.sku)) || p2, updated = { ...withCode(now, code), updatedAt: nowISO() };
      await db.putMany([{ store: 'products', value: updated }, logEvent('barcode_link', { sku: p2.sku, barcode: code, extra: Boolean(now.barcode) })]);
      await reload();
      if (visible(updated)) addProduct(updated);
      toast(now.barcode ? `زدنا باركود ثاني لـ ${updated.name}` : `انربط ${updated.name}`);
    };
  });
}

// opts.like: a name to suggest from. opts.canAdd: also offer "new item"; then the answer is { add: 'typed name' }.
function pickProduct(title, opts = {}) {
  return new Promise(resolve => {
    let picked = null;
    const back = openModal(`<h2>${esc(title)} ${closeBtn}</h2>
      <div class="row"><input id="pp-q" type="search" placeholder="الاسم بالعربي أو الإنجليزي، أو الباركود" autofocus autocomplete="off"><button type="button" id="pp-cam" style="flex:none" aria-label="امسح باركود">📷</button></div>
      <div class="list" id="pp-list" style="max-height:55dvh;overflow:auto;margin-top:8px"></div>`, (m, b0) => {
      const input = m.querySelector('#pp-q');
      const near = () => { // the items that share the most words with the name on the invoice
        const n = new Map(); for (const w of norm(opts.like).split(' ')) if (w.length > 1) for (const p of findItems(S.products, w)) n.set(p, (n.get(p) || 0) + 1);
        return [...n.entries()].sort((a, b) => b[1] - a[1]).slice(0, 8).map(x => x[0]);
      };
      const row = p => `<button type="button" class="item" style="text-align:start" data-sku="${p.sku}">${esc(p.name)} <span class="muted num">${p.price_fils != null ? fmt(p.price_fils) : ''}${boss() && p.cost_fils != null ? ` · كلفة ${fmt(p.cost_fils)}` : ''}</span>${p.barcode ? ' <span class="badge">عليه باركود</span>' : ''}${visible(p) ? '' : ` <span class="badge">${p.status === 'supply' ? 'مواد' : 'موقوف'}</span>`}</button>`;
      const draw = () => {
        const q = input.value.trim(), digits = cleanCode(q);
        const list = q ? findItems(S.products, q, p => p.name, p => hasCode(p, q) || (/^\d{4,}$/.test(digits) && codesOf(p).some(c => c.includes(digits)))) : S.products;
        const hint = !q && opts.like ? near() : [];
        m.querySelector('#pp-list').innerHTML = (hint.length ? `<p class="muted">الأقرب لـ "${esc(opts.like)}":</p>${hint.map(row).join('')}<p class="muted">كل الأصناف:</p>` : `<p class="muted">${list.length} صنف</p>`)
          + (list.map(row).join('') || `<p class="warn">ما لقينا "${esc(q)}". جرّب كلمة وحدة من الاسم.</p>`)
          + (q && opts.canAdd ? `<button type="button" class="btn-primary" data-add style="width:100%">+ زيد "${esc(q)}" صنف جديد</button>` : '');
      };
      const scan = code => { const p = byCode(code); if (p) { picked = p; closeModal(b0); } else { input.value = code; draw(); } };
      b0._onScan = scan;
      m.querySelector('#pp-cam').onclick = () => openScanner(scan);
      input.addEventListener('input', draw);
      m.querySelector('#pp-list').addEventListener('click', e => {
        if (e.target.closest('[data-add]')) { picked = { add: input.value.trim() }; closeModal(b0); return; }
        const b = e.target.closest('[data-sku]'); if (!b) return;
        picked = S.products.find(p => p.sku === b.dataset.sku); closeModal(b0);
      });
      draw();
    });
    back._onClose = () => resolve(picked);
  });
}

/* ---------- camera scanner ----------
   Uses the phone's built-in reader when it has one (Android Chrome); otherwise the bundled
   ZXing reader (vendor/zxing.min.js), so iPhone and other browsers work too. */
let zxingLoad;
function loadZXing() {
  if (window.ZXing) return Promise.resolve(window.ZXing);
  zxingLoad ||= new Promise((ok, fail) => {
    const s = document.createElement('script');
    s.src = 'vendor/zxing.min.js';
    s.onload = () => ok(window.ZXing);
    s.onerror = () => { zxingLoad = null; fail(new Error('zxing')); };
    document.head.appendChild(s);
  });
  return zxingLoad;
}
async function makeDetector() {
  const formats = ['ean_13', 'ean_8', 'upc_a', 'upc_e', 'code_128', 'code_39', 'qr_code'];
  if ('BarcodeDetector' in window) {
    try {
      const supported = await BarcodeDetector.getSupportedFormats();
      if (formats.some(f => supported.includes(f))) {
        const d = new BarcodeDetector({ formats: formats.filter(f => supported.includes(f)) });
        return async video => (await d.detect(video).catch(() => []))[0]?.rawValue || null;
      }
    } catch { /* fall back to ZXing */ }
  }
  const Z = await loadZXing();
  const hints = new Map();
  hints.set(Z.DecodeHintType.POSSIBLE_FORMATS, [Z.BarcodeFormat.EAN_13, Z.BarcodeFormat.EAN_8, Z.BarcodeFormat.UPC_A,
    Z.BarcodeFormat.UPC_E, Z.BarcodeFormat.CODE_128, Z.BarcodeFormat.CODE_39, Z.BarcodeFormat.QR_CODE]);
  hints.set(Z.DecodeHintType.TRY_HARDER, true);
  const reader = new Z.MultiFormatReader();
  reader.setHints(hints);
  const canvas = document.createElement('canvas');
  const ctx = canvas.getContext('2d', { willReadFrequently: true });
  return async video => {
    const w = video.videoWidth, h = video.videoHeight;
    if (!w || !h) return null;
    // Read the middle band of the picture, where the guide line is: faster and more reliable.
    const bandH = Math.round(h * 0.5), y0 = Math.round((h - bandH) / 2);
    canvas.width = w; canvas.height = bandH;
    ctx.drawImage(video, 0, y0, w, bandH, 0, 0, w, bandH);
    try {
      const lum = new Z.HTMLCanvasElementLuminanceSource(canvas);
      return reader.decode(new Z.BinaryBitmap(new Z.HybridBinarizer(lum))).getText();
    } catch { return null; } finally { reader.reset(); }
  };
}
let scannerOpen = false; // a second tap must not open a second camera on top of the first
async function openScanner(onCode) {
  if (scannerOpen) return; scannerOpen = true;
  let stream, timer, stopped = false, found = null;
  const hide = () => { if (document.visibilityState === 'hidden') closeModal(back); }; // the phone freezes the camera when the app is left
  const back = openModal(`<h2>امسح الباركود ${closeBtn}</h2>
    <div class="scan-wrap"><video class="scan" playsinline muted autoplay></video><div class="scan-line"></div></div>
    <p class="muted" id="sc-msg">خلّي الباركود على الخط الأحمر وثبّت الموبايل</p>
    <form id="sc-f"><label>ما بيقرا؟ اكتب الرقم اللي تحت الباركود</label><div class="row"><input name="code" inputmode="numeric" data-scan-target class="num" autocomplete="off"><button class="btn-primary" style="flex:none">تم</button></div></form>`, m => {
    m.querySelector('#sc-f').addEventListener('submit', e => { const c = cleanCode(e.target.code.value); if (c) finish(c); });
  });
  function finish(code) { if (found) return; found = cleanCode(code); closeModal(back); }
  back._onScan = finish;
  document.addEventListener('visibilitychange', hide);
  back._onClose = () => {
    stopped = true; scannerOpen = false; clearTimeout(timer); document.removeEventListener('visibilitychange', hide);
    stream?.getTracks().forEach(t => t.stop());
    if (found) onCode(found);
  };
  const fail = t => { if (stopped) return; back.querySelector('.scan-wrap').hidden = true; const p = back.querySelector('#sc-msg'); p.className = 'warn'; p.textContent = t; };
  if (!navigator.mediaDevices?.getUserMedia) { fail('المتصفح هذا ما بيسمح بالكاميرا. افتح الرابط بـ Chrome أو Safari، أو اكتب الرقم:'); return; }
  try {
    stream = await navigator.mediaDevices.getUserMedia({ audio: false, video: { facingMode: { ideal: 'environment' }, width: { ideal: 1280 }, height: { ideal: 720 } } });
    if (stopped) { stream.getTracks().forEach(t => t.stop()); return; }
    const video = back.querySelector('video');
    video.srcObject = stream; await video.play();
    const detect = await makeDetector();
    const tick = async () => {
      if (stopped) return;
      const code = video.readyState >= 2 ? await detect(video) : null;
      if (stopped) return;
      if (code) { navigator.vibrate?.(80); finish(code); return; }
      timer = setTimeout(tick, 150);
    };
    tick();
  } catch (e) {
    fail(e?.name === 'NotAllowedError' ? 'الكاميرا مرفوضة. اسمح للموقع يستعمل الكاميرا من إعدادات المتصفح، أو اكتب الرقم:' : 'ما قدرنا نفتح الكاميرا. اكتب الرقم:');
  }
}

/* ---------- payment ---------- */
async function customerBalance(id) {
  const [sales, voids, cols] = await Promise.all([db.all('sales'), db.all('voids'), db.all('collections')]);
  const voided = new Set(voids.map(v => v.saleId));
  let bal = 0;
  for (const s of sales) if (s.customerId === id && !voided.has(s.id)) for (const p of s.payments) if (p.method === 'credit') bal += p.fils;
  for (const c of cols) if (c.customerId === id) bal -= c.fils;
  return bal;
}

function openPayment() {
  const total = cartTotal();
  let method = 'cash';
  const back = openModal(`
    <h2>الدفع ${closeBtn}</h2>
    <div class="big-num num">${fmt(total)} <small>د.أ</small></div>
    <div class="seg" id="methods">${['cash', 'cliq', 'split', 'credit', 'gift'].map(m => `<button data-m="${m}" aria-pressed="${m === method}">${METHOD_NAME[m]}</button>`).join('')}</div>
    <div id="pay-body"></div>
    <p class="warn" id="pay-warn" hidden></p>
    <button class="btn-primary btn-big" id="pay-ok" style="margin-top:12px">تم</button>`, m => {
    const body = m.querySelector('#pay-body');
    const warn = m.querySelector('#pay-warn');
    const ok = m.querySelector('#pay-ok');
    const setWarn = t => { warn.hidden = !t; warn.textContent = t || ''; };

    const draw = () => {
      setWarn('');
      m.querySelectorAll('[data-m]').forEach(b => b.setAttribute('aria-pressed', b.dataset.m === method));
      if (method === 'cash') {
        const quick = [1000, 5000, 10000, 20000, 50000].filter(f => f >= total).slice(0, 3);
        body.innerHTML = `<label>المبلغ اللي أخذته من الزبون</label>
          <input id="recv" inputmode="decimal" class="num" placeholder="${fmt(total)}" autocomplete="off">
          <div class="quick"><button data-q="${total}">مضبوط</button>${quick.map(f => `<button data-q="${f}" class="num">${fmt(f)}</button>`).join('')}</div>
          <div class="change" id="chg"></div>`;
        const recv = body.querySelector('#recv');
        const upd = () => {
          const f = recv.value.trim() === '' ? total : parseJOD(recv.value);
          const chg = body.querySelector('#chg');
          if (f === null) { chg.innerHTML = '<span class="warn">مبلغ غير صحيح</span>'; ok.disabled = true; return; }
          if (f < total) { chg.innerHTML = `<span class="warn">ناقص ${fmt(total - f)}</span>`; ok.disabled = true; return; }
          chg.innerHTML = `الباقي للزبون: <b class="num">${fmt(f - total)}</b>`; ok.disabled = false;
        };
        recv.addEventListener('input', upd);
        body.querySelector('.quick').addEventListener('click', e => { const b = e.target.closest('[data-q]'); if (b) { recv.value = fmt(Number(b.dataset.q)); upd(); } });
        upd(); setTimeout(() => recv.focus(), 30);
      } else if (method === 'cliq') {
        body.innerHTML = `${SHOP.cliq ? `<p>حوّل على كليك: <b class="num">${esc(SHOP.cliq)}</b></p>` : ''}<p>تأكد إن التحويل وصل على كليك قبل ما تكبس تم.</p>`; ok.disabled = false;
      } else if (method === 'split') {
        body.innerHTML = `<label>الجزء الكاش</label><input id="cashpart" inputmode="decimal" class="num" autocomplete="off"><div class="change" id="rest"></div>`;
        const inp = body.querySelector('#cashpart');
        const upd = () => {
          const f = parseJOD(inp.value);
          const rest = body.querySelector('#rest');
          if (f === null || f <= 0 || f >= total) { rest.innerHTML = '<span class="muted">الكاش لازم يكون أقل من المجموع</span>'; ok.disabled = true; return; }
          rest.innerHTML = `على كليك: <b class="num">${fmt(total - f)}</b>`; ok.disabled = false;
        };
        inp.addEventListener('input', upd); upd(); setTimeout(() => inp.focus(), 30);
      } else if (method === 'credit') {
        const list = S.customers.filter(c => c.active);
        body.innerHTML = list.length ? `<label>على حساب مين؟</label><select id="cust"><option value="">اختار</option>${list.map(c => `<option value="${c.id}">${esc(c.name)}</option>`).join('')}</select><p class="muted" id="cinfo"></p>`
          : '<p class="warn">ما في أشخاص معتمدين للدين. ضيفهم من ⚙️ ← الدين.</p>';
        ok.disabled = true;
        const sel = body.querySelector('#cust');
        sel?.addEventListener('change', async () => {
          const c = S.customers.find(x => x.id === sel.value);
          const info = body.querySelector('#cinfo');
          if (!c) { ok.disabled = true; info.textContent = ''; return; }
          const bal = await customerBalance(c.id);
          const after = bal + total;
          info.innerHTML = `عليه هلأ <b class="num">${fmt(bal)}</b>، بعد هاي <b class="num">${fmt(after)}</b>${c.limitFils != null ? `، السقف <b class="num">${fmt(c.limitFils)}</b>` : ''}`;
          const over = c.limitFils != null && after > c.limitFils;
          if (over) setWarn('هيك بيتجاوز سقف الدين'); else setWarn('');
          ok.disabled = over;
        });
      } else if (method === 'gift') {
        body.innerHTML = `<p>الطلب كله هدية: بينزل من المخزون بدون مبيعات، وبينسجل باسمك.</p><label>لمين أو ليش؟ (اختياري)</label><input id="gnote" autocomplete="off">`;
        ok.disabled = false;
      }
    };
    m.querySelector('#methods').addEventListener('click', e => { const b = e.target.closest('[data-m]'); if (b) { method = b.dataset.m; draw(); } });
    m.addEventListener('keydown', e => { if (e.key === 'Enter' && e.target.tagName === 'INPUT') { e.preventDefault(); ok.click(); } });
    draw();

    ok.addEventListener('click', async () => {
      if (ok.disabled) return;
      let payments = [], tendered = null, change = 0, customerId = null, approvedBy = null, note = null;
      if (method === 'cash') {
        const v = body.querySelector('#recv').value.trim();
        tendered = v === '' ? total : parseJOD(v);
        change = tendered - total;
        payments = [{ method: 'cash', fils: total }];
      } else if (method === 'cliq') payments = [{ method: 'cliq', fils: total }];
      else if (method === 'split') {
        const c = parseJOD(body.querySelector('#cashpart').value);
        payments = [{ method: 'cash', fils: c }, { method: 'cliq', fils: total - c }];
      } else if (method === 'credit') {
        customerId = body.querySelector('#cust').value;
        const owner = approver();
        approvedBy = { id: owner.id, name: owner.name };
        payments = [{ method: 'credit', fils: total }];
      } else if (method === 'gift') note = body.querySelector('#gnote').value.trim() || null;

      ok.disabled = true;
      try {
        const sale = await saveSale({ kind: method === 'gift' ? 'gift' : 'sale', method, payments, tendered, change, customerId, approvedBy, note });
        closeModal(back);
        showDone(sale);
      } catch (err) {
        ok.disabled = false; setWarn('ما انحفظت الفاتورة، جرّب مرة ثانية'); console.error(err);
      }
    });
  });
}

// How much stock one piece of a line takes: its kilos when sold by weight, 2 for a pair of cigarettes.
const perLine = l => l.weightKg || l.units || 1;
async function saveSale({ kind, method, payments, tendered, change, customerId, approvedBy, note }) {
  const lines = S.cart.map(l => ({ sku: l.sku, name: l.name, category: l.category, department: l.department, qty: l.qty, unitFils: kind === 'gift' ? 0 : l.unitFils, listFils: l.listFils, note: l.note, gift: kind === 'gift' || l.gift, overriddenBy: l.overriddenBy, weightKg: l.weightKg, units: l.units, ...lineCost(l) }));
  const dept = { tobacco: 0, goods: 0 };
  for (const l of lines) dept[l.department] += l.qty * l.unitFils;
  const total = dept.tobacco + dept.goods;
  const sum = payments.reduce((t, p) => t + p.fils, 0);
  if (kind === 'sale' && sum !== total) throw new Error('payments do not match total');
  const customer = customerId ? S.customers.find(c => c.id === customerId) : null;
  const sale = {
    id: uuid(), no: await nextSaleNo(), shiftId: S.shift.id, userId: S.user.id, userName: who(), at: nowISO(),
    kind, method, lines, totalFils: total, deptFils: dept, payments, tenderedFils: tendered, changeFils: change,
    customerId, customerName: customer?.name ?? null, approvedBy, note,
  };
  const writes = [{ store: 'sales', value: sale }];
  for (const l of lines) {
    writes.push({ store: 'stock_moves', value: { id: uuid(), at: sale.at, sku: l.sku, qty: -l.qty * perLine(l), reason: l.gift ? 'gift' : 'sale', refId: sale.id } });
    for (const u of l.uses || []) writes.push({ store: 'stock_moves', value: { id: uuid(), at: sale.at, sku: u.sku, qty: -u.qty, reason: 'use', refId: sale.id } });
  }
  if (kind === 'gift') writes.push(logEvent('gift', { saleId: sale.id, value: lines.reduce((t, l) => t + l.qty * l.listFils, 0), note }));
  if (lines.some(l => l.overriddenBy)) writes.push(logEvent('price_override', { saleId: sale.id, lines: lines.filter(l => l.overriddenBy).map(l => ({ sku: l.sku, listFils: l.listFils, unitFils: l.unitFils, by: l.overriddenBy.name })) }));
  if (customerId) writes.push(logEvent('credit_sale', { saleId: sale.id, customerId, totalFils: total, approvedBy: approvedBy?.name }));
  await db.putMany(writes);
  S.cart = []; S.cartOpen = false;
  for (const l of lines) if (S.loose.has(l.sku)) S.loose.set(l.sku, S.loose.get(l.sku) - l.qty * perLine(l));
  renderCart(); if (lines.some(l => S.loose.has(l.sku))) renderGrid();
  return sale;
}

async function nextSaleNo() {
  const n = (await db.getMeta('saleNo', 0)) + 1;
  await db.setMeta('saleNo', n);
  return n;
}

function receiptText(sale) {
  const rows = sale.lines.map(l => `${l.qty}× ${l.name}${l.note ? ` (${l.note})` : ''}  ${fmt(l.qty * l.unitFils)}`);
  return [`${SHOP.name} ☕`, `فاتورة رقم ${sale.no}`, dtm(sale.at), '', ...rows, '', `المجموع: ${fmt(sale.totalFils)} د.أ`,
    `الدفع: ${METHOD_NAME[sale.method]}`, sale.changeFils ? `الباقي: ${fmt(sale.changeFils)} د.أ` : '', '', SHOP.footer].filter((x, i, a) => x !== '' || a[i - 1] !== '').join('\n');
}
function waLink(phone, text) {
  let p = String(phone || '').replace(/\D/g, '');
  if (p.startsWith('00')) p = p.slice(2);
  if (p.startsWith('07')) p = '962' + p.slice(1);
  return `https://wa.me/${p}?text=${encodeURIComponent(text)}`;
}
function sendReceipt(sale) {
  const back = openModal(`<h2>إرسال الوصل ${closeBtn}</h2>
    <label>رقم واتساب الزبون</label><input id="ph" type="tel" inputmode="tel" class="num" placeholder="07XXXXXXXX" autofocus>
    <button class="btn-primary btn-big" id="send" style="margin-top:12px">افتح واتساب</button>`, m => {
    m.querySelector('#send').onclick = () => {
      window.open(waLink(m.querySelector('#ph').value, receiptText(sale)), '_blank', 'noopener');
      closeModal(back);
    };
  });
}

// What was left of each item right after each sale: "sale id|item" → number, or null when the item was never counted.
function leftAfter(moves) {
  const by = new Map(), out = new Map(); for (const m of moves) { if (by.has(m.sku)) by.get(m.sku).push(m); else by.set(m.sku, [m]); }
  for (const [sku, ms] of by) {
    let left = 0, known = false; const count = m => m.reason === 'count' && m.counted != null;
    for (const m of ms.sort((a, b) => a.at.localeCompare(b.at) || count(a) - count(b) || a.id.localeCompare(b.id))) {
      if (count(m)) { left = m.counted; known = true; } else left += m.qty;
      if ((m.kind === 'purchase' && m.qty) || (m.kind === 'opened' && m.qty > 0)) known = true;
      if (m.refId && ['sale', 'gift', 'use'].includes(m.reason)) out.set(`${m.refId}|${sku}`, known ? +left.toFixed(3) : null);
    }
  }
  return out;
}
function leftTxt(sale, l, map) {
  if (sale.legacy || isService(l)) return '';
  const at = sku => map.get(`${sale.id}|${sku}`), n = v => `<b class="num ${v < 0 ? 'down' : ''}" dir="ltr">${qtyFmt(v)}</b>`, own = at(l.sku), parts = [];
  if (own != null) parts.push(n(own));
  for (const u of l.uses || []) { const v = at(u.sku), p = S.products.find(x => x.sku === u.sku); if (v != null) parts.push(`${esc(p?.name ?? u.sku)} ${n(near(p, v))}`); }
  return ` <span class="muted">(${parts.length ? `باقي ${parts.join('، ')}` : 'ما انعدّ'})</span>`;
}
function showDone(sale) {
  const back = openModal(`
    <h2>${sale.kind === 'gift' ? 'انسجلت الهدية' : 'تم البيع'} ✓ ${closeBtn}</h2>
    ${sale.kind === 'sale' ? `<div class="big-num num">${fmt(sale.totalFils)}</div>` : ''}
    ${sale.changeFils ? `<div class="change">الباقي للزبون: <b class="num">${fmt(sale.changeFils)}</b></div>` : ''}
    <div id="left" style="text-align:center">${sale.lines.map(l => `<div>${qtyFmt(l.qty)}× ${esc(l.name)}</div>`).join('')}</div>
    <div class="row" style="margin-top:12px">
      ${sale.kind === 'sale' ? '<button id="wa">وصل واتساب</button>' : ''}
      <button class="btn-primary" data-close>بيع جديد</button>
    </div>`, m => { const wa = m.querySelector('#wa'); if (wa) wa.onclick = () => sendReceipt(sale);
    db.all('stock_moves').then(mv => { const map = leftAfter(mv); m.querySelector('#left').innerHTML = sale.lines.map(l => `<div>${qtyFmt(l.qty)}× ${esc(l.name)}${leftTxt(sale, l, map)}</div>`).join(''); }).catch(() => {}); });
  return back;
}

/* ---------- changing a saved invoice (sale or purchase) and a shift's counts ----------
   The record and its own stock moves are changed in place, at their own time, never deleted. What it was stays in
   the change log and in `edits`. Saving asks for the password of the signed-in account. */
// The numbers of a closed shift were fixed when it closed: work them out again with the records that are about to change.
async function closedOps(shiftId, swap) {
  const s = shiftId && await db.get('shifts', shiftId); if (!s?.closedAt || s.countedFils == null) return [];
  const t = await shiftTotals(s, swap);
  return [{ store: 'shifts', value: { ...s, totals: t, expectedFils: t.expectedCash, diffFils: s.countedFils - t.expectedCash, updatedAt: nowISO() } }];
}
// An item's stock before a count changed by d: that count's difference (shortage or extra) changes with it.
function shiftNextCount(moves, sku, at, d, now) {
  const c = d && moves.filter(m => m.sku === sku && m.reason === 'count' && m.at > at).sort((a, b) => a.at.localeCompare(b.at))[0];
  if (c) { c.qty = +(c.qty - d).toFixed(3); c.updatedAt = now; }
  return c;
}
const editedTag = r => r.edits?.length ? ` <span class="badge">✏️ عدّلها ${esc(r.edits[r.edits.length - 1].by)}</span>` : '';

// While a shift is open its people may correct it. Once it is closed (or for a record of no shift) only the owner can.
async function mayEdit(r) {
  if (boss()) return true;
  const s = r?.shiftId && await db.get('shifts', r.shiftId); return Boolean(s && !s.closedAt);
}
const CLOSED_TXT = '🔒 الشفت مسكّر، والتعديل عليه للمالك بس';
async function voidSale(id, done) {
  const sale = await db.get('sales', id);
  if (!(await mayEdit(sale))) { toast(CLOSED_TXT, true); return; }
  const reason = await promptModal({ title: `إلغاء الفاتورة #${sale.no}`, label: 'ليش بدك تلغيها؟', okText: 'إلغاء الفاتورة' });
  if (!reason || !(await askPin(`إلغاء الفاتورة #${sale.no}`, `المجموع <b class="num">${fmt(sale.totalFils)}</b>. السبب: ${esc(reason)}`, 'إلغاء الفاتورة'))) return;
  const now = await db.get('sales', id); // it may have been changed from another phone meanwhile
  if (!(await mayEdit(now))) { toast(CLOSED_TXT, true); return; }
  if ((await db.byIndex('voids', 'shiftId', now.shiftId)).some(x => x.saleId === id)) { toast('هالفاتورة ملغية من قبل', true); done(); return; }
  const v = { id: uuid(), saleId: id, shiftId: now.shiftId, at: nowISO(), userId: S.user.id, userName: who(), reason };
  const writes = [{ store: 'voids', value: v }, logEvent('void', { saleId: id, no: now.no, totalFils: now.totalFils, reason }), ...await closedOps(now.shiftId, { voids: [v] })];
  for (const l of now.lines) {
    writes.push({ store: 'stock_moves', value: { id: uuid(), at: v.at, sku: l.sku, qty: l.qty * perLine(l), reason: 'void', refId: v.id } });
    for (const u of l.uses || []) writes.push({ store: 'stock_moves', value: { id: uuid(), at: v.at, sku: u.sku, qty: u.qty, reason: 'void', refId: v.id } });
  }
  await db.putMany(writes); await countLoose(); if (S.screen === 'pos') renderGrid();
  const cashBack = now.payments.filter(p => p.method === 'cash').reduce((t, p) => t + p.fils, 0);
  toast(cashBack ? `انلغت. رجّع للزبون ${fmt(cashBack)} كاش` : 'انلغت الفاتورة');
  done();
}

// type: 'sale' or 'buy'. after(): runs when it was saved or cancelled.
async function editInvoice(type, id, after) {
  const sale = type === 'sale', store = sale ? 'sales' : 'purchases', r = await db.get(store, id); if (!r) return;
  if (!(await mayEdit(r))) { toast(CLOSED_TXT, true); return; }
  if (r.legacy) { toast('هاي من أرقام الأيام الأولى، ما إلها أصناف بالمخزون', true); return; }
  if (r.voidedAt || (sale && (await db.byIndex('voids', 'shiftId', r.shiftId)).some(v => v.saleId === id))) { toast('هاي ملغية، ما بتتعدّل', true); return; }
  const gift = r.kind === 'gift', mark = JSON.stringify(r), item = sku => S.products.find(p => p.sku === sku);
  const split = sale && r.method === 'split', cliq0 = split ? r.payments.filter(p => p.method === 'cliq').reduce((a, p) => a + p.fils, 0) : 0;
  const rowOf = l => ({ old: l, sku: l.sku, name: l.name, q: qtyFmt(l.weightKg ?? l.qty), v: fmt(sale ? l.unitFils : l.totalFils) });
  let rows = r.lines.map(rowOf), cashTyped = null;
  const back = openModal(`<h2>✏️ تعديل ${sale ? `الفاتورة #${r.no}` : `مشتريات ${esc(r.supplier || '')}`} ${closeBtn}</h2>
    <p class="muted">${dtm(r.at)} · ${esc(r.userName)}</p><div class="list" id="erows"></div>
    <button type="button" id="eadd" style="width:100%;margin-top:8px">+ زيد صنف</button>
    <div class="kv" id="etot" style="margin-top:10px"></div>
    ${split ? '<label>الجزء الكاش</label><input id="ecash" inputmode="decimal" class="num" autocomplete="off">' : ''}
    <p class="warn" hidden></p><button class="btn-primary btn-big" id="esave" style="margin-top:10px">حفظ التعديلات</button>
    ${sale ? '<button type="button" class="btn-bad" id="evoid" style="width:100%;margin-top:8px">إلغاء الفاتورة كلها</button>' : ''}`, m => {
    const warn = m.querySelector('p.warn'), say = t => { warn.hidden = false; warn.textContent = t; warn.scrollIntoView({ block: 'nearest' }); };
    const kg = x => (x.old ? x.old.weightKg != null : sale && x.byKg), lineFils = x => { const v = parseJOD(x.v); return v == null ? null : sale ? Math.round(v * (kg(x) ? 1 : parseQty(x.q) || 0)) : v; };
    const sum = () => rows.reduce((a, x) => a + (lineFils(x) || 0), 0);
    const totals = () => {
      const t = sum(), d = t - r.totalFils;
      m.querySelector('#etot').innerHTML = `<span>كان المجموع</span><span class="num">${fmt(r.totalFils)}</span><span><b>صار</b></span><span class="num"><b>${fmt(t)}</b></span>${d ? `<span>الفرق</span><span class="num">${d > 0 ? '+' : ''}${fmt(d)}</span>` : ''}`;
      if (split && cashTyped == null) m.querySelector('#ecash').value = fmt(Math.max(0, t - cliq0));
    };
    const draw = () => {
      m.querySelector('#erows').innerHTML = rows.map((x, i) => `<div class="item"><div class="row"><b>${esc(x.name)}</b>
        <span style="flex:none"><button type="button" class="btn-ghost" data-sw="${i}">بدّل</button><button type="button" class="btn-ghost" data-del="${i}">🗑️ حذف</button></span></div>
        <div class="row"><div><label>${kg(x) ? 'الوزن (كيلو)' : 'العدد'}</label><input class="num" inputmode="decimal" autocomplete="off" data-q="${i}" value="${esc(x.q)}"></div>
        <div><label>${!sale ? 'التكلفة كلها (دينار)' : kg(x) ? 'السعر للوزن كله' : 'سعر الحبة (دينار)'}</label><input class="num" inputmode="decimal" autocomplete="off" data-v="${i}" value="${esc(x.v)}" ${sale && (gift || x.old?.gift) ? 'disabled' : ''}></div></div></div>`).join('') || '<p class="muted">ما ضل ولا صنف.</p>';
      totals();
    };
    m.querySelector('#erows').addEventListener('input', e => {
      const x = rows[e.target.dataset.q ?? e.target.dataset.v]; if (!x) return;
      if (e.target.dataset.v != null) x.v = e.target.value;
      else {
        x.q = e.target.value; const k = kg(x) && parseQty(x.q), base = x.old ? x.old.unitFils / x.old.weightKg : item(x.sku)?.price_fils;
        if (k && base != null) { x.v = fmt(Math.round(base * k)); m.querySelector(`[data-v="${rows.indexOf(x)}"]`).value = x.v; }
      }
      totals();
    });
    m.querySelector('#ecash')?.addEventListener('input', e => { cashTyped = e.target.value; });
    const pick = async title => {
      const p = await pickProduct(title); if (!p) return null;
      if (sale && !visible(p)) { toast('هالصنف مش للبيع', true); return null; }
      const byKg = sale && !!p.by_weight;
      return { old: null, sku: p.sku, name: p.name, q: byKg ? '' : '1', byKg, v: sale ? (gift ? fmt(0) : byKg || p.price_fils == null ? '' : fmt(p.price_fils)) : '' };
    };
    m.querySelector('#eadd').onclick = async () => { const x = await pick('شو بدك تزيد؟'); if (x) { rows.push(x); draw(); } };
    m.querySelector('#erows').addEventListener('click', async e => {
      const d = e.target.closest('[data-del]'), sw = e.target.closest('[data-sw]');
      if (d) { rows.splice(+d.dataset.del, 1); draw(); return; }
      if (!sw) return;
      const x = rows[+sw.dataset.sw], n = await pick(`بدل ${x.name}`); if (!n) return;
      if (!n.byKg && !kg(x)) n.q = x.q; if (!sale) n.v = x.v; // the same count; a purchase keeps what was paid
      rows[rows.indexOf(x)] = n; draw();
    });
    m.querySelector('#evoid')?.addEventListener('click', () => voidSale(id, () => { closeModal(back); after?.(); }));
    const btn = m.querySelector('#esave');
    btn.onclick = async () => {
      if (btn.disabled) return; warn.hidden = true;
      if (!rows.length) return say(sale ? 'إذا بدك تحذف كل الأصناف، اكبس "إلغاء الفاتورة كلها"' : 'إذا بدك تحذف كل الأصناف، ارجع واكبس "إلغاء هاي الحركة"');
      const lines = [];
      for (const x of rows) {
        const p = item(x.sku), o = x.old, same = o && x.q === qtyFmt(o.weightKg ?? o.qty);
        if (same && x.v === fmt(sale ? o.unitFils : o.totalFils)) { lines.push(o); continue; }
        if (!kg(x) && !isKiloItem(p) && /^\s*[\d٠-٩]{1,3}[,،٬٫.][\d٠-٩]{3}\s*$/.test(x.q)) return say(`${x.name}: اكتب العدد بدون فاصلة، مثلاً 1000`);
        const q = same ? o.weightKg ?? o.qty : parseQty(x.q), v = parseJOD(x.v);
        if (!q) return say(`${x.name}: اكتب ${kg(x) ? 'الوزن' : 'العدد'}. إذا بدك تشيله اكبس حذف`);
        if (!same && (sale ? !kg(x) : isBean(p) || !isKiloItem(p)) && !Number.isInteger(q)) return say(`${x.name}: العدد لازم يكون رقم كامل`);
        if (v == null) return say(`${x.name}: اكتب ${sale ? 'السعر' : 'التكلفة'}`);
        if (!sale) { lines.push({ ...(o || {}), sku: x.sku, name: x.name, qty: q, totalFils: v, unitFils: Math.round(v / q) }); continue; }
        if (!v && !gift && !o?.gift) return say(`${x.name}: اكتب سعر أكبر من صفر`);
        const w = kg(x), label = w && (q < 1 ? `${Math.round(q * 1000)} غ` : `${qtyFmt(q)} كيلو`), by = list => (!gift && v !== list ? approver() : null);
        if (o) { // the same item: its cost stays as it was on that day
          const f = q / (o.weightKg ?? o.qty), list = w ? Math.round(o.listFils * f) : o.listFils;
          lines.push({ ...o, unitFils: v, listFils: list, overriddenBy: o.gift ? o.overriddenBy : v === o.unitFils ? o.overriddenBy : by(list), ...(w ? { weightKg: q, name: `${p?.name ?? o.name} (${label})`, costFils: o.costFils == null ? o.costFils : Math.round(o.costFils * f) } : { qty: q }), ...(o.uses ? { uses: o.uses.map(u => ({ ...u, qty: +(u.qty * f).toFixed(4) })) } : {}) });
        } else {
          const list = w ? Math.round((p.price_fils ?? 0) * q) : p.price_fils ?? v;
          const l = { sku: p.sku, name: w ? `${p.name} (${label})` : p.name, category: p.category, department: p.department, qty: w ? 1 : q, unitFils: gift ? 0 : v, listFils: list, note: null, gift, overriddenBy: by(list), ...(w ? { weightKg: q } : {}), ...(isLoose(p) ? { units: 1 } : {}) };
          lines.push({ ...l, ...lineCost(l) });
        }
      }
      if (JSON.stringify(lines) === JSON.stringify(r.lines) && cashTyped == null) { toast('ما غيّرت إشي', true); return; }
      const total = lines.reduce((a, l) => a + (sale ? l.qty * l.unitFils : l.totalFils), 0), now = nowISO();
      let next = { ...r, lines, totalFils: total, updatedAt: now, edits: [...(r.edits || []), { at: now, by: who(), userId: S.user.id, totalFils: r.totalFils, lines: r.lines.map(l => ({ name: l.name, qty: l.weightKg ?? l.qty, fils: sale ? l.unitFils : l.totalFils })) }] };
      if (sale) {
        const dept = { tobacco: 0, goods: 0 }; for (const l of lines) dept[l.department] += l.qty * l.unitFils;
        let payments = gift ? r.payments : [{ method: r.method, fils: total }];
        if (split) {
          const c = parseJOD(m.querySelector('#ecash').value); if (c == null || c > total) return say('الجزء الكاش لازم يكون أقل من المجموع');
          payments = [{ method: 'cash', fils: c }, { method: 'cliq', fils: total - c }];
        }
        if (r.method === 'credit' && total > r.totalFils) {
          const c = S.customers.find(x => x.id === r.customerId);
          if (c?.limitFils != null && await customerBalance(c.id) - r.totalFils + total > c.limitFils) return say('هيك بيتجاوز سقف الدين');
        }
        next = { ...next, deptFils: dept, payments, ...(total !== r.totalFils ? { tenderedFils: null, changeFils: 0 } : {}) };
      }
      // What changed, in words: for the password question and for the change log.
      const word = l => `${l.name} × ${qtyFmt(l.weightKg ?? l.qty)} = ${fmt(sale ? l.qty * l.unitFils : l.totalFils)}`, kept_ = new Set(rows.map(x => x.old).filter(Boolean)), diff = [];
      for (const l of r.lines) if (!kept_.has(l)) diff.push(`🗑️ ${word(l)}`);
      rows.forEach((x, i) => { if (!x.old) diff.push(`➕ ${word(lines[i])}`); else if (lines[i] !== x.old) diff.push(`✏️ ${word(x.old)} ← ${word(lines[i])}`); });
      btn.disabled = true;
      try {
        if (!(await askPin('حفظ التعديلات', `${diff.map(esc).join('<br>')}<br>المجموع: <b class="num">${fmt(r.totalFils)}</b> ← <b class="num">${fmt(total)}</b>`, 'احفظ'))) return;
        if (!(await mayEdit(r))) { say(CLOSED_TXT); return; }
        if (JSON.stringify(await db.get(store, id)) !== mark || (sale && (await db.byIndex('voids', 'shiftId', r.shiftId)).some(v => v.saleId === id))) { say('هاي الفاتورة تغيّرت من جهاز ثاني. سكّرها وافتحها من جديد'); return; }
        const note = await saveEdit(sale, r, next, diff);
        closeModal(back); after?.(); toast(`انحفظ التعديل. المجموع ${fmt(total)}${note}`);
      } catch (e) { say(`ما انحفظ التعديل، جرّب كمان مرة (${errText(e)})`); } finally { btn.disabled = false; }
    };
    draw();
  });
}
async function saveEdit(sale, r, next, diff) {
  const now = next.updatedAt, all = (await db.all('stock_moves')).map(m => ({ ...m })), before = new Map(all.map(m => [m.id, JSON.stringify(m)]));
  const late = m => m.kind === 'purchase_late', own = all.filter(m => m.refId === r.id && (sale ? ['sale', 'gift', 'use'].includes(m.reason) : m.kind === 'purchase'));
  const want = new Map(), add = (sku, why, qty, fils = 0) => { const k = `${sku}|${why}`, w = want.get(k) || { sku, why, qty: 0, fils: 0 }; w.qty += qty; w.fils += fils; want.set(k, w); };
  for (const l of next.lines) {
    if (!sale) { add(l.sku, 'purchase', l.qty, l.totalFils); continue; }
    add(l.sku, l.gift ? 'gift' : 'sale', -l.qty * perLine(l)); for (const u of l.uses || []) add(u.sku, 'use', -u.qty);
  }
  const net = new Map(); for (const m of own) net.set(m.sku, (net.get(m.sku) || 0) - m.qty);
  const had = new Set(own.filter(m => m.qty).map(m => m.sku));
  for (const m of own) { // the first move of an item carries its new number, the others of the same item become zero
    const k = `${m.sku}|${sale ? m.reason : 'purchase'}`, w = want.get(k); want.delete(k);
    m.qty = w ? +w.qty.toFixed(4) : 0; if (!sale) m.costFils = w ? w.fils : 0;
  }
  for (const w of want.values()) { const m = { id: `${r.id}-e-${w.sku}-${w.why}`, at: r.at, sku: w.sku, qty: +w.qty.toFixed(4), refId: r.id, ...(sale ? { reason: w.why } : { kind: 'purchase', costFils: w.fils }) }; all.push(m); own.push(m); }
  for (const m of own) net.set(m.sku, (net.get(m.sku) || 0) + m.qty);
  let counted = false;
  for (const [sku, d0] of net) {
    const d = +d0.toFixed(4); if (!d) continue;
    const l = all.find(m => late(m) && m.refId === r.id && m.sku === sku), c = all.filter(m => m.sku === sku && m.reason === 'count' && m.at > r.at).sort((a, b) => a.at.localeCompare(b.at))[0];
    if (c) counted = true;
    if (l) l.qty = +(l.qty - d).toFixed(4);
    else if (!sale && c && !had.has(sku)) all.push({ id: `${r.id}-late-${sku}`, at: c.at, sku, qty: -d, kind: 'purchase_late', refId: r.id }); // new on this invoice, but already inside a later count
    else shiftNextCount(all, sku, r.at, d, now);
  }
  const ops = [{ store: sale ? 'sales' : 'purchases', value: next }];
  for (const m of all) if (before.get(m.id) !== JSON.stringify(m)) ops.push({ store: 'stock_moves', value: { ...m, updatedAt: now } });
  if (!sale) { // the item's cost follows, only where it came from this very purchase
    const per = (ls, sku) => { const x = ls.filter(l => l.sku === sku), q = x.reduce((a, l) => a + l.qty, 0), f = x.reduce((a, l) => a + l.totalFils, 0); return q && f ? Math.round(f / q) : null; };
    const buys = (await db.all('purchases')).filter(b => b.id !== r.id && !b.voidedAt).sort((a, b) => b.at.localeCompare(a.at));
    for (const sku of new Set([...r.lines, ...next.lines].map(l => l.sku))) {
      const p = await db.get('products', sku), was = per(r.lines, sku), is = per(next.lines, sku); if (!p || was === is) continue;
      const mine = p.last_bought_at === r.at && was != null && p.cost_fils === was, fresh = was == null && !(p.last_bought_at > r.at && p.cost_fils != null) && !(p.cost_fils != null && p.fs?.cost_fils > r.at);
      if (is != null ? !(mine || fresh) : !mine) continue;
      const prev = is == null && buys.find(b => per(b.lines, sku) != null); if (is == null && !prev) continue;
      ops.push({ store: 'products', value: { ...p, cost_fils: is ?? per(prev.lines, sku), last_bought_at: is != null ? r.at : prev.at, updatedAt: now } });
    }
  }
  ops.push(...await closedOps(r.shiftId, { [sale ? 'sales' : 'purchases']: [next] }));
  ops.push(logEvent(sale ? 'sale_edit' : 'purchase_edit', { id: r.id, no: r.no ?? null, supplier: r.supplier ?? null, diff, before: r.totalFils, after: next.totalFils }));
  await db.putMany(ops); await reload(); if (S.screen === 'pos') renderGrid();
  return counted ? '. في أصناف انجردت بعدها، فعددها ضل على الجرد' : '';
}

// The owner corrects what was counted in a shift: the drawer at the start, the drawer at the end, and the goods.
async function editShiftCounts(id, after) {
  if (!boss()) { toast('تعديل جرد الشفت للمالك بس', true); return; }
  const s = await db.get('shifts', id), end = s.closedAt || nowISO();
  const rows = countRows(await db.all('stock_moves'), m => (m.shiftId ? m.shiftId === id : m.at >= s.openedAt && m.at <= end)).sort((a, b) => a.m.at.localeCompare(b.m.at));
  const back = openModal(`<h2>✏️ تعديل جرد شفت ${esc(s.userName)} ${closeBtn}</h2><p class="muted">${spanTxt(s)}</p><form id="sc">
    <div class="row"><div><label>بداية الشفت: كان بالدرج</label><input name="open" inputmode="decimal" class="num" autocomplete="off" value="${fmt(s.openingFils)}"></div>
    ${s.closedAt ? `<div><label>نهاية الشفت: انعدّ بالدرج</label><input name="close" inputmode="decimal" class="num" autocomplete="off" value="${fmt(s.countedFils)}"></div>` : ''}</div>
    ${s.closedAt ? '' : '<p class="muted">الشفت لسا مفتوح، فعدّ النهاية بيتعدّل بعد ما يتسكّر.</p>'}
    <h3 style="margin-top:12px">📦 جرد البضاعة (${rows.length})</h3>
    ${rows.length > 8 ? '<input type="search" id="scq" placeholder="ابحث عن صنف" autocomplete="off">' : ''}
    <div class="list">${rows.map((c, i) => `<div class="item row" data-n="${esc(norm(c.name))}"><span>${esc(c.name)}<br><small class="muted">${dtm(c.m.at)} · ${esc(c.m.userName || '')}</small></span><input name="c${i}" inputmode="decimal" class="num" style="max-width:110px" autocomplete="off" value="${qtyFmt(c.m.counted)}" aria-label="${esc(c.name)}"></div>`).join('') || '<p class="muted">ما انجردت بضاعة بهالشفت.</p>'}</div>
    <p class="warn" hidden></p><button class="btn-primary btn-big" style="margin-top:10px">حفظ التعديلات</button></form>`, m => {
    const f = m.querySelector('#sc'), say = t => { const w = f.querySelector('.warn'); w.hidden = false; w.textContent = t; };
    m.querySelector('#scq')?.addEventListener('input', e => { const q = norm(e.target.value); m.querySelectorAll('[data-n]').forEach(x => { x.hidden = !x.dataset.n.includes(q); x.style.display = x.hidden ? 'none' : ''; }); });
    f.addEventListener('submit', async e => {
      e.preventDefault(); const btn = f.querySelector('.btn-primary'); if (btn.disabled || !boss()) return;
      const open = parseJOD(f.elements.open.value), close = s.closedAt ? parseJOD(f.elements.close.value) : null;
      if (open == null || (s.closedAt && close == null)) return say('اكتب المبلغ بالدينار، مثلاً 15.500');
      const diff = [], set = [];
      if (open !== s.openingFils) diff.push(`بداية الدرج: ${fmt(s.openingFils)} ← ${fmt(open)}`);
      if (s.closedAt && close !== s.countedFils) diff.push(`نهاية الدرج: ${fmt(s.countedFils)} ← ${fmt(close)}`);
      for (const [i, c] of rows.entries()) {
        const t = f.elements[`c${i}`].value; if (t === qtyFmt(c.m.counted)) continue;
        const n = parseCount(t);
        if (n == null || (isBean(c.p) && !Number.isInteger(n))) return say(`${c.name}: اكتب العدد رقم${isBean(c.p) ? ' كامل' : ''}، مثلاً 12`);
        if (!isKiloItem(c.p) && /^\s*[\d٠-٩]{1,3}[,،٬٫.][\d٠-٩]{3}\s*$/.test(t)) return say(`${c.name}: اكتب العدد بدون فاصلة، مثلاً 1000`);
        if (n !== c.m.counted) { set.push([c.m, n]); diff.push(`${c.name}: ${qtyFmt(c.m.counted)} ← ${qtyFmt(n)}`); }
      }
      if (!diff.length) { toast('ما غيّرت إشي', true); return; }
      btn.disabled = true;
      try {
        if (!(await askPin('تعديل جرد الشفت', diff.map(esc).join('<br>'), 'احفظ'))) return;
        const now = nowISO(), cur = await db.get('shifts', id), moves = (await db.all('stock_moves')).map(x => ({ ...x })), ops = [], touched = new Set();
        if (!!cur.closedAt !== !!s.closedAt || cur.openingFils !== s.openingFils || cur.countedFils !== s.countedFils) { say('الشفت تغيّر من جهاز ثاني. سكّر الشاشة وافتحها من جديد'); return; }
        for (const [old, n] of set) {
          const x = moves.find(v => v.id === old.id), d = +(n - x.counted).toFixed(3);
          x.qty = +(x.qty + d).toFixed(3); x.edited = [...(x.edited || []), { at: now, by: who(), counted: x.counted }]; x.counted = n; touched.add(x);
          const nx = shiftNextCount(moves, x.sku, x.at, d, now); if (nx) touched.add(nx);
        }
        for (const x of touched) ops.push({ store: 'stock_moves', value: { ...x, updatedAt: now } });
        const v = { ...cur, openingFils: open, updatedAt: now, edits: [...(cur.edits || []), { at: now, by: who(), diff }] };
        if (open !== cur.openingFils) v.openingEdit = now;
        if (v.closedAt) { const t = await shiftTotals(v); Object.assign(v, { countedFils: close, totals: t, expectedFils: t.expectedCash, diffFils: close - t.expectedCash }); }
        ops.push({ store: 'shifts', value: v }, logEvent('shift_edit', { id, name: s.userName, diff }));
        await db.putMany(ops); await reload(); if (S.screen === 'pos') { renderTopbar(); renderGrid(); }
        closeModal(back); after?.(); toast('انحفظ تعديل الجرد');
      } catch (er) { say(`ما انحفظ التعديل، جرّب كمان مرة (${errText(er)})`); } finally { btn.disabled = false; }
    });
  });
}

/* ---------- sales list + void ---------- */
/* ---------- finding an invoice ----------
   Sales and purchases of every day, by item, dates, whose shift, or amount. The owner sees all of them, staff only their own.
   The owner's search goes through every word: notes, customers, reasons, names, and also expenses, transfers, debts and shifts. */
async function openFind() {
  let sales = [], buys = [], others = [], saleIds = new Set(), voids = new Map(), left = new Map(), shifts = new Map(), max = 60;
  const load = async () => {
    const [s, v, b, sh, mv, ex, co] = await Promise.all(['sales', 'voids', 'purchases', 'shifts', 'stock_moves', 'expenses', 'collections'].map(k => db.all(k)));
    const mine = boss() ? null : await ownShiftIds(), may = r => !mine || mine.has(r.shiftId) || (byMe(r) && (!S.user.askName || !r.shiftId || r.shiftId === S.shift?.id));
    shifts = new Map(sh.map(x => [x.id, x])); voids = new Map(v.map(x => [x.saleId, x])); left = leftAfter(mv); sales = s.filter(may); buys = b.filter(may); saleIds = new Set(s.map(x => x.id));
    others = !boss() ? [] : [...ex.map(r => ({ ...r, _k: 'exp', _t: `🧾 ${r.kindName}`, _a: [r.amountFils] })), ...co.map(r => (isTransfer(r) ? { ...r, _k: 'tr', _t: `💱 ${r.customerName}`, _a: [Math.abs(r.was?.fils ?? r.fils), Math.abs(r.was?.cliqFils ?? r.cliqFils)] } : { ...r, _k: 'col', _t: `💵 تحصيل دين: ${r.customerName}`, _a: [r.fils] })),
      ...sh.map(r => ({ id: r.id, at: r.openedAt, shiftId: r.id, userName: r.userName, edits: r.edits, note: [r.note, r.settled?.note].filter(Boolean).join(' · ') || null, _k: 'shift', _t: `🗓️ شفت ${r.userName}`, _a: r.countedFils != null ? [r.countedFils] : [] }))];
  };
  const isSale = r => saleIds.has(r.id);
  // Every word kept with a record, for the owner's search.
  const words = r => [r._t, r.note, r.customerName, r.person, r.supplier, r.invoiceNo, r.userName, r.kindName, r.voidedByName, r.approvedBy?.name, voids.get(r.id)?.reason, voids.get(r.id)?.userName, METHOD_NAME[r.method], ...(r.lines || []).flatMap(l => [l.name, l.note]), ...(r.edits || []).flatMap(e => [e.by, ...(e.diff || [])])].filter(Boolean).join(' ');
  const whose = r => shifts.get(r.shiftId)?.userName || r.userName || '';
  await load();
  const names = [...new Set([...sales, ...buys].map(whose).filter(Boolean))].sort();
  const back = openModal(`<h2>🔍 بحث بالفواتير ${closeBtn}</h2><form id="ff">
      <div class="seg" id="ft"><button type="button" data-t="sale" aria-pressed="true">🧾 بيع</button><button type="button" data-t="buy" aria-pressed="false">🛒 مشتريات</button>${boss() ? '<button type="button" data-t="all" aria-pressed="false">🔎 كل شي</button>' : ''}</div>
      <label>${boss() ? 'أي كلمة: صنف، باركود، ملاحظة، زبون، سبب إلغاء، #رقم الفاتورة' : 'الصنف أو الباركود (أو رقم الفاتورة، مثلاً #13)'}</label><input type="search" name="q" autocomplete="off">
      <div class="seg" id="fd" style="margin:10px 0 0"><button type="button" data-d="0">اليوم</button><button type="button" data-d="1">امبارح</button><button type="button" data-d="6">آخر 7 أيام</button><button type="button" data-d="">كل الأيام</button></div>
      <div class="row"><div><label>من تاريخ</label><input type="date" name="from"></div><div><label>لتاريخ</label><input type="date" name="to"></div></div>
      ${names.length > 1 ? `<label>صاحب الشفت</label><select name="who"><option value="">الكل</option>${names.map(n => `<option>${esc(n)}</option>`).join('')}</select>` : ''}
      <div class="row"><div><label>المبلغ (دينار)</label><input name="a" inputmode="decimal" class="num" autocomplete="off"></div><div><label>لحد (اختياري)</label><input name="b" inputmode="decimal" class="num" autocomplete="off"></div></div>
    </form><p class="warn" id="fw" hidden></p><div id="fs"></div><div class="list" id="fl"></div><button type="button" id="fm" style="width:100%" hidden>وريني كمان</button>`, (m, b0) => {
    const f = m.querySelector('#ff'), el = k => f.elements[k]; let type = 'sale';
    const draw = () => {
      const q = el('q').value.trim(), no = q.match(/^#\s*([\d٠-٩]+)$/), from = el('from').value, to = el('to').value, who_ = el('who')?.value || '', w = m.querySelector('#fw');
      const amt = k => { const v = el(k).value.trim(); return v ? parseJOD(v) : undefined; }, a = amt('a'), b = amt('b');
      const wrong = a === null || b === null ? 'المبلغ مش رقم صحيح، مثلاً 2.500' : from && to && from > to ? 'تاريخ البداية بعد تاريخ النهاية' : a != null && b != null && a > b ? 'المبلغ الأول أكبر من الثاني' : '';
      w.hidden = !wrong; w.textContent = wrong; if (wrong) { m.querySelector('#fs').innerHTML = m.querySelector('#fl').innerHTML = ''; m.querySelector('#fm').hidden = true; return; }
      const skus = q && !no ? new Set(findItems(S.products, q, p => p.name, p => hasCode(p, q)).map(p => p.sku)) : null, hit = l => skus && (skus.has(l.sku) || findItems([l], q, x => x.name || '').length > 0);
      const nq = norm(q).split(' ').map(x => (x.length > 4 ? x.replace(/^(ال|لل)/, '') : x)), any = r => { if (!boss() || !q || no) return false; const t = norm(words(r)); return nq.every(x => t.includes(x)); }; // every word, with or without "ال"
      const num = no && Number(no[1].replace(/[٠-٩]/g, d => '٠١٢٣٤٥٦٧٨٩'.indexOf(d)));
      const fits = t => (a == null ? b == null || t <= b : b == null ? t === a : t >= a && t <= b);
      const rows = (type === 'sale' ? sales : type === 'buy' ? buys : [...sales, ...buys, ...others]).filter(r => { const d = dayOf(r.at);
        return (!from || d >= from) && (!to || d <= to) && (!who_ || whose(r) === who_) && (!no || Number(isSale(r) ? r.no : r.invoiceNo) === num) && (!skus || (r.lines || []).some(hit) || any(r))
          && ((a == null && b == null) || (r._a || [r.totalFils]).some(fits)); }).sort((x, y) => y.at.localeCompare(x.at));
      const dead = r => (isSale(r) ? voids.has(r.id) : Boolean(r.voidedAt)), live = rows.filter(r => !dead(r)), sum = type === 'all' ? null : live.reduce((t, r) => t + r.totalFils, 0);
      const lines = skus && type !== 'all' ? live.flatMap(r => r.lines.filter(hit)) : [], qty = lines.reduce((t, l) => t + l.qty * (type === 'sale' ? perLine(l) : 1), 0), worth = lines.reduce((t, l) => t + (type === 'sale' ? l.qty * l.unitFils : l.totalFils), 0);
      m.querySelector('#fs').innerHTML = `<div class="kv" style="margin-top:10px"><span><b>${live.length} ${type === 'all' ? 'نتيجة' : 'فاتورة'}</b>${rows.length > live.length ? ` <span class="muted">(+${rows.length - live.length} ملغية)</span>` : ''}</span><span class="num"><b>${sum != null ? fmt(sum) : ''}</b></span>${lines.length ? `<span>${type === 'sale' ? 'انباع' : 'انشرى'} من "${esc(q)}": ${qtyFmt(+qty.toFixed(3))}</span><span class="num">${fmt(worth)}</span>` : ''}</div>`;
      const line = (r, l) => { const t = `${qtyFmt(l.qty)}× ${esc(l.name)}${l.note ? ` (${esc(l.note)})` : ''}${!isSale(r) ? ` <span class="num">${fmt(l.totalFils)}</span>` : dead(r) ? '' : leftTxt(r, l, left)}`; return hit(l) ? `<b>${t}</b>` : t; };
      const noteHTML = r => (r.note ? `<div style="font-size:.85rem">📝 ${esc(r.note)}</div>` : '');
      m.querySelector('#fl').innerHTML = rows.slice(0, max).map(r => { const s = shifts.get(r.shiftId), v = voids.get(r.id), can = !r.legacy && (boss() || (s && !s.closedAt)), sl = isSale(r);
        if (r._k) return `<div class="item ${dead(r) ? 'void' : ''}"><div class="row"><b>${esc(r._t)}</b><span class="muted">${r.legacy ? dayOf(r.at) : dtm(r.at)}</span><b class="num" style="text-align:end">${r._k === 'tr' || !r._a.length ? '' : fmt(r._a[0])}</b></div>${r._k === 'tr' && !dead(r) ? `<div style="font-size:.85rem">${transferTxt(r)}</div>` : ''}${noteHTML(r)}
          <div class="muted" style="font-size:.8rem">${r.paidFrom ? `${PAID_NAME[r.paidFrom]} · ` : ''}${esc(r.userName || '')}${editedTag(r)}</div>${dead(r) ? `<div class="warn">ملغي (${esc(r.voidedByName || '')})</div>` : ''}
          <div class="row" style="margin-top:6px">${['exp', 'tr'].includes(r._k) ? `<button type="button" data-mo="${r._k}" data-id="${r.id}">افتحها</button>` : ''}${s ? `<button type="button" data-sh="${s.id}">🗓️ افتح الشفت</button>` : ''}</div></div>`;
        return `<div class="item ${dead(r) ? 'void' : ''}"><div class="row"><b>${sl ? (r.no ? `#${r.no}` : 'قبل السستم') : `🛒 ${esc(r.supplier || 'مشتريات')}`}</b><span class="muted">${r.legacy ? dayOf(r.at) : dtm(r.at)}</span><b class="num" style="text-align:end">${fmt(r.totalFils)}</b></div>
          <div style="font-size:.85rem">${r.lines.map(l => line(r, l)).join('، ')}</div>${noteHTML(r)}
          <div class="muted" style="font-size:.8rem">${sl ? METHOD_NAME[r.method] || '' : PAID_NAME[r.paidFrom] || ''}${r.customerName ? ` · ${esc(r.customerName)}` : ''} · ${esc(r.userName || '')}${s && s.userName !== r.userName ? ` · شفت ${esc(s.userName)}` : ''}${editedTag(r)}</div>
          ${dead(r) ? `<div class="warn">ملغية${v ? `: ${esc(v.reason)} (${esc(v.userName)})` : ` (${esc(r.voidedByName || '')})`}</div>` : ''}
          <div class="row" style="margin-top:6px">${can && !dead(r) ? `<button type="button" data-ed="${r.id}" data-sale="${sl ? 1 : ''}">✏️ تعديل أو إلغاء</button>` : ''}${sl && r.kind === 'sale' && !r.legacy && !dead(r) ? `<button type="button" data-wa="${r.id}">وصل واتساب</button>` : ''}${s && seesShift(s) ? `<button type="button" data-sh="${s.id}">🗓️ افتح الشفت</button>` : ''}</div></div>`; }).join('') || '<p class="muted">ما في فواتير بهالبحث. جرّب كلمة أقصر أو وسّع التاريخ.</p>';
      m.querySelector('#fm').hidden = rows.length <= max;
    };
    const fresh = () => { max = 60; draw(); }, again = async () => { await load(); draw(); };
    f.addEventListener('submit', e => e.preventDefault()); f.addEventListener('input', fresh); f.addEventListener('change', fresh);
    b0._onScan = code => { el('q').value = code; fresh(); };
    m.querySelector('#ft').addEventListener('click', e => { const b = e.target.closest('[data-t]'); if (!b) return; type = b.dataset.t; m.querySelectorAll('#ft [data-t]').forEach(x => x.setAttribute('aria-pressed', x === b)); fresh(); });
    m.querySelector('#fd').addEventListener('click', e => { const b = e.target.closest('[data-d]'); if (!b) return; const n = b.dataset.d, day = k => dayOf(new Date(Date.now() - k * 864e5).toISOString());
      el('from').value = n === '' ? '' : day(Number(n)); el('to').value = n === '' ? '' : day(n === '1' ? 1 : 0); fresh(); });
    m.querySelector('#fm').onclick = () => { max += 60; draw(); };
    m.querySelector('#fl').addEventListener('click', e => {
      const d = e.target.closest('[data-ed]'), wa = e.target.closest('[data-wa]'), sh = e.target.closest('[data-sh]'), mo = e.target.closest('[data-mo]');
      if (mo) moneyDetail(mo.dataset.mo, mo.dataset.id, again);
      if (d) { if (d.dataset.sale) editInvoice('sale', d.dataset.ed, again); else moneyDetail('buy', d.dataset.ed, again); }
      if (wa) sendReceipt(sales.find(s => s.id === wa.dataset.wa));
      if (sh) shiftDetail(sh.dataset.sh, again);
    });
    draw();
  });
  return back;
}

async function openSales() {
  let [sales, voids, moves] = await Promise.all([db.byIndex('sales', 'shiftId', S.shift.id), db.byIndex('voids', 'shiftId', S.shift.id), db.all('stock_moves')]);
  const left = leftAfter(moves);
  const voided = new Map(voids.map(v => [v.saleId, v]));
  if (!seesShift(S.shift)) sales = sales.filter(byMe); // helping in someone else's shift: own invoices only
  sales.sort((a, b) => b.at.localeCompare(a.at));
  const back = openModal(`<h2>فواتير الشفت ${closeBtn}</h2>
    <button type="button" id="find" class="btn-big" style="width:100%">🔍 بحث بكل الفواتير</button>
    <div class="list">${sales.length ? sales.map(s => {
      const v = voided.get(s.id);
      return `<div class="item ${v ? 'void' : ''}">
        <div class="row"><b>#${s.no}</b><span class="muted">${tm(s.at)}</span><span>${METHOD_NAME[s.method]}${s.customerName ? ` · ${esc(s.customerName)}` : ''}</span><b class="num" style="text-align:end">${fmt(s.totalFils)}</b></div>
        <div class="muted" style="font-size:.85rem">${s.lines.map(l => `${l.qty}× ${esc(l.name)}${v ? '' : leftTxt(s, l, left)}`).join('، ')} · <b>${esc(s.userName)}</b>${editedTag(s)}</div>
        ${v ? `<div class="warn" style="text-decoration:none">ملغاة: ${esc(v.reason)} (${esc(v.userName)})</div>` : `<div class="row" style="margin-top:6px">
          ${s.kind === 'sale' ? `<button data-wa="${s.id}">وصل واتساب</button>` : ''}
          <button data-edit="${s.id}">✏️ تعديل</button><button class="btn-bad" data-void="${s.id}">إلغاء</button></div>`}
      </div>`;
    }).join('') : '<p class="muted">لسا ما في فواتير بهذا الشفت</p>'}</div>`, m => {
    m.querySelector('#find').onclick = () => { closeModal(back); openFind(); };
    m.addEventListener('click', async e => {
      const wa = e.target.closest('[data-wa]');
      if (wa) { sendReceipt(sales.find(s => s.id === wa.dataset.wa)); return; }
      const ed = e.target.closest('[data-edit]');
      if (ed) { editInvoice('sale', ed.dataset.edit, () => { closeModal(back); openSales(); }); return; }
      const vb = e.target.closest('[data-void]');
      if (!vb) return;
      voidSale(vb.dataset.void, () => { closeModal(back); openSales(); });
    });
  });
}

/* ---------- shift summary + close ---------- */
async function shiftTotals(shift, swap = {}) {
  let [sales, voids, cols, buys, exps] = await Promise.all([
    db.byIndex('sales', 'shiftId', shift.id), db.byIndex('voids', 'shiftId', shift.id), db.byIndex('collections', 'shiftId', shift.id),
    db.byIndex('purchases', 'shiftId', shift.id), db.byIndex('expenses', 'shiftId', shift.id)]);
  const put = (rows, k) => (swap[k] ? [...rows.filter(r => !swap[k].some(x => x.id === r.id)), ...swap[k]] : rows);
  sales = put(sales, 'sales'); voids = put(voids, 'voids'); buys = put(buys, 'purchases'); exps = put(exps, 'expenses'); cols = put(cols, 'collections');
  const voided = new Set(voids.map(v => v.saleId));
  const t = { count: 0, total: 0, tobacco: 0, goods: 0, cash: 0, cliq: 0, credit: 0, giftCount: 0, giftValue: 0, voidCount: 0, voidValue: 0, colCash: 0, colCliq: 0, trCount: 0, trCash: 0, trCliq: 0 };
  for (const s of sales) {
    if (voided.has(s.id)) { t.voidCount++; t.voidValue += s.totalFils; continue; }
    if (s.kind === 'gift') { t.giftCount++; t.giftValue += s.lines.reduce((a, l) => a + l.qty * l.listFils, 0); continue; }
    t.count++; t.total += s.totalFils; t.tobacco += s.deptFils?.tobacco || 0; t.goods += s.deptFils?.goods || 0;
    for (const p of s.payments) t[p.method] += p.fils;
  }
  for (const c of cols) { if (isTransfer(c)) { if (!c.voidedAt) { t.trCount++; t.trCash += c.fils; t.trCliq += c.cliqFils; } } else if (c.method === 'cash') t.colCash += c.fils; else t.colCliq += c.fils; }
  const fromDrawer = r => r.paidFrom === 'drawer' && !r.voidedAt;
  t.outBuys = buys.filter(fromDrawer).reduce((a, r) => a + r.totalFils, 0);
  t.outExps = exps.filter(fromDrawer).reduce((a, r) => a + r.amountFils, 0);
  t.expectedCash = shift.openingFils + t.cash + t.colCash + t.trCash - t.outBuys - t.outExps;
  return t;
}

function totalsHTML(shift, t) {
  return `<div class="kv">
    <span>فتح الشفت</span><span>${esc(shift.userName)} · ${tm(shift.openedAt)}</span>
    <span>عدد الفواتير</span><span class="num">${t.count}</span>
    <span class="sep"></span>
    <span>مبيعات الدخان</span><span class="num">${fmt(t.tobacco)}</span>
    <span>مبيعات البضاعة</span><span class="num">${fmt(t.goods)}</span>
    <span><b>مجموع المبيعات</b></span><span class="num"><b>${fmt(t.total)}</b></span>
    <span class="sep"></span>
    <span>كاش</span><span class="num">${fmt(t.cash)}</span>
    <span>كليك</span><span class="num">${fmt(t.cliq)}</span>
    <span>دين</span><span class="num">${fmt(t.credit)}</span>
    ${t.colCash || t.colCliq ? `<span>تحصيل ديون (كاش / كليك)</span><span class="num">${fmt(t.colCash)} / ${fmt(t.colCliq)}</span>` : ''}
    ${t.trCount ? `<span>حوالات (${t.trCount}): للدرج</span><span>${signed(t.trCash)}</span><span>حوالات: لكليك</span><span>${signed(t.trCliq)}</span><span>ربح الحوالات</span><span>${signed(t.trCash + t.trCliq)}</span>` : ''}
    <span>هدايا</span><span class="num">${t.giftCount} (${fmt(t.giftValue)})</span>
    <span>فواتير ملغاة</span><span class="num">${t.voidCount} (${fmt(t.voidValue)})</span>
    <span class="sep"></span>
    <span>فكة البداية</span><span class="num">${fmt(shift.openingFils)}</span>
    ${t.outBuys ? `<span>مشتريات انْدفعت من الدرج</span><span class="num">-${fmt(t.outBuys)}</span>` : ''}
    ${t.outExps ? `<span>مصاريف انْدفعت من الدرج</span><span class="num">-${fmt(t.outExps)}</span>` : ''}
    <span><b>المفروض بالدرج</b></span><span class="num"><b>${fmt(t.expectedCash)}</b></span>
  </div>`;
}

async function openShift() {
  if (!seesShift(S.shift)) { S.helping = null; await needShift(); return; }
  const t = await shiftTotals(S.shift);
  const back = openModal(`<h2>الشفت ${closeBtn}</h2>${totalsHTML(S.shift, t)}
    <button class="btn-dark btn-big" id="close-shift">إغلاق الشفت وعدّ الدرج</button>`, m => {
    m.querySelector('#close-shift').onclick = () => { closeModal(back); closeShiftFlow(t); };
  });
}

function closeShiftFlow(t) {
  const sid = S.shift.id;
  const back = openModal(`<h2>إغلاق الشفت ${closeBtn}</h2>
    <button class="btn-big" id="cnt" style="margin-bottom:10px">📦 اعمل جرد البضاعة أول</button>
    <div class="kv"><span>المفروض بالدرج</span><span class="num"><b>${fmt(t.expectedCash)}</b></span></div>
    <label>كم عدّيت بالدرج؟</label><input id="counted" inputmode="decimal" class="num" autofocus autocomplete="off">
    <div class="change" id="diff"></div>
    <label>ملاحظة (اختياري)</label><input id="cnote" autocomplete="off">
    ${boss() ? '' : '<p class="muted">🔒 بعد الإغلاق ما بتقدر تعدّل إشي على الشفت. التعديل بيصير للمالك بس.</p>'}
    <button class="btn-dark btn-big" id="do-close" disabled style="margin-top:12px">إغلاق الشفت</button>`, m => {
    m.querySelector('#cnt').onclick = () => { closeModal(back); openAdmin('stock'); };
    const inp = m.querySelector('#counted'), btn = m.querySelector('#do-close'), diffEl = m.querySelector('#diff');
    inp.addEventListener('input', () => {
      const f = parseJOD(inp.value);
      if (f === null) { diffEl.textContent = ''; btn.disabled = true; return; }
      const d = f - t.expectedCash;
      diffEl.innerHTML = d === 0 ? '<b style="color:var(--good)">مضبوط ✓</b>' : d > 0 ? `زيادة <b class="num">${fmt(d)}</b>` : `<span class="warn">ناقص <span class="num">${fmt(-d)}</span></span>`;
      btn.disabled = false;
    });
    btn.onclick = async () => {
      if (btn.disabled) return; btn.disabled = true;
      const counted = parseJOD(inp.value), cur = await db.get('shifts', sid);
      if (cur.closedAt) { toast('هالشفت انسكر من جهاز ثاني', true); closeModal(back); await reload(); renderPOS(); return; }
      t = await shiftTotals(cur); // sales from another phone may have arrived meanwhile
      const closed = {
        ...cur, closedAt: nowISO(), closedById: S.user.id, closedByName: who(),
        countedFils: counted, expectedFils: t.expectedCash, diffFils: counted - t.expectedCash,
        note: m.querySelector('#cnote').value.trim() || null, totals: t,
      };
      await db.putMany([{ store: 'shifts', value: closed }, closeEvent(closed)]);
      closeModal(back);
      S.shift = null; S.cart = []; S.person = null; // the next shift may be someone else's
      showClosed(closed);
    };
  });
}

function showClosed(shift) {
  S.screen = 'closed';
  $('#app').innerHTML = `<div class="center"><div class="card">
    <div class="brand">${brandName()}<small>انسكر الشفت ✓</small></div>
    ${totalsHTML(shift, shift.totals)}
    <div class="kv"><span>عدّ الدرج</span><span class="num">${fmt(shift.countedFils)}</span>
    <span><b>الفرق</b></span><span class="num"><b>${fmt(shift.diffFils)}</b></span></div>
    <button class="btn-primary btn-big" id="ok">تمام</button></div></div>`;
  $('#ok').onclick = () => renderPOS(); // stays logged in, with no shift open
}

const INVITE_KEY = 'hufhuf-invite';
function staffLinkSection(box) {
  const link = code => `${location.origin}${location.pathname}#join=${code}`;
  const draw = async () => {
    const code = localStorage.getItem(INVITE_KEY);
    box.innerHTML = `<hr><h3>👥 رابط الموظفين</h3>
      <p class="muted">ابعت هالرابط لكل موظف. أول ما يفتحه، الجهاز بينربط بالمحل وبتطلعله أسماءكم على طول، وبيضل محفوظ. على الآيفون: يفتحه من Safari، ولو بده أيقونة على الشاشة يضيفها، وإذا ما طلعت الأسماء من الأيقونة يكتب الكود من شاشة "تجهيز أول مرة".</p>
      ${code ? `<div class="kv"><span>الكود</span><span class="num" dir="ltr">${code}</span></div>
        <input readonly dir="ltr" value="${esc(link(code))}" id="inv-link" style="font-size:.8rem">
        <div class="row" style="margin-top:8px"><button id="inv-copy">نسخ الرابط</button><button id="inv-wa">واتساب</button></div>
        <button class="btn-ghost" id="inv-new" style="width:100%;margin-top:8px">رابط جديد (القديم بيوقف للأجهزة الجديدة)</button>`
        : '<button class="btn-primary btn-big" id="inv-new">اعمل رابط للموظفين</button>'}
      <h3 style="margin-top:14px">الأجهزة المربوطة</h3><div class="list" id="inv-devs"><p class="muted">عم نحمّل…</p></div>`;
    box.querySelector('#inv-wa')?.addEventListener('click', () => window.open(`https://wa.me/?text=${encodeURIComponent('رابط كاشير ' + SHOP.name + ': ' + link(code))}`, '_blank', 'noopener'));
    box.querySelector('#inv-copy')?.addEventListener('click', async () => {
      try { await navigator.clipboard.writeText(link(code)); toast('انسخ الرابط'); } catch { box.querySelector('#inv-link').select(); }
    });
    box.querySelector('#inv-new').onclick = async () => {
      if (code && !(await confirmModal('رابط جديد', 'الأجهزة اللي انربطت بتضل شغالة. الرابط القديم بيوقف للأجهزة الجديدة.', 'اعمل رابط جديد'))) return;
      try { localStorage.setItem(INVITE_KEY, await sync.newInvite(code)); draw(); } catch (e) { toast(e.message, true); }
    };
    try {
      const [devs, beats] = await Promise.all([sync.members(), sync.devices().catch(() => [])]);
      const ago = t => { const m = Math.round((Date.now() - new Date(t)) / 60000); return m < 2 ? 'هلأ' : m < 60 ? `قبل ${m} دقيقة` : m < 1440 ? `قبل ${Math.round(m / 60)} ساعة` : `قبل ${Math.round(m / 1440)} يوم`; };
      box.querySelector('#inv-devs').innerHTML = devs.length ? devs.map(d => { const b = beats.find(x => x.id === d.id);
        return `<div class="item"><div class="row">
          <span>${/iPhone|iPad/.test(d.ua) ? '📱 آيفون' : /Android/.test(d.ua) ? '📱 أندرويد' : '💻 جهاز'} ${b?.user ? `<b>${esc(b.user)}</b>` : ''}
            <span class="muted" style="font-size:.8rem">${b?.t ? `آخر مزامنة ${ago(b.t)}${b.pending ? ` · ${b.pending} لسا ما طلعوا` : ''}` : `انربط ${d.at ? dtm(d.at) : ''} · ما وصل منه شي لسا`}</span></span>
          <button class="btn-ghost" data-rm="${d.id}" style="flex:none">فصل</button></div></div>`; }).join('') : '<p class="muted">ولا جهاز لسا.</p>';
      box.querySelector('#inv-devs').onclick = async e => {
        const b = e.target.closest('[data-rm]'); if (!b) return;
        if (!(await askPin('فصل الجهاز', 'هالجهاز ما رح يقدر يحفظ أو ينزّل من السحابة بعد هيك.', 'فصل'))) return;
        await sync.removeMember(b.dataset.rm); draw();
      };
    } catch (e) { box.querySelector('#inv-devs').innerHTML = `<p class="warn">${esc(e.message)}</p>`; }
  };
  draw();
}

/* ---------- purchases (goods and coffee supplies) and expenses (water, gas...) ----------
   Anyone signed in can record them; cancelling one needs the owner. Money paid from the
   drawer during a shift comes off what the drawer should hold at close. */
const EXPENSE_KINDS = [
  ['water', 'مي (قوارير / جالونات)'], ['gas', 'غاز'], ['ice', 'ثلج'], ['cups', 'كاسات كرتون'],
  ['cleaning', 'تنظيف'], ['electric', 'كهربا'], ['transport', 'مواصلات وتوصيل'], ['rent', 'إيجار'],
  ['repair', 'صيانة'], ['other', 'أشي ثاني'],
];
const PAID_NAME = { drawer: 'من الدرج', cliq: 'من كليك', outside: 'من برّا الدرج' };
const qtyFmt = q => (Number.isInteger(q) ? String(q) : String(+q.toFixed(3)));
const GRAMS_RE = /^([\d.]+)\s*(غ|غم|غرام|جرام|g|gr|gram|grams)$/i;
function parseQty(v) {
  let s = String(v ?? '').trim().replace(/[٠-٩]/g, d => '٠١٢٣٤٥٦٧٨٩'.indexOf(d)).replace(/[٫,،]/g, '.');
  const g = s.match(GRAMS_RE); if (g) s = String(+g[1] / 1000);
  const n = Number(s);
  return s && Number.isFinite(n) && n > 0 ? n : null;
}

// v: true = from outside (the old way), or 'drawer' / 'cliq' / 'outside'. drawer: there is a shift whose drawer could have paid.
const paidKey = v => (v === true ? 'outside' : v === false ? 'drawer' : v);
function paidFromHTML(v = !S.shift, drawer = Boolean(S.shift)) {
  const on = k => `data-p="${k}" aria-pressed="${paidKey(v) === k}"`;
  return `<label>من وين انْدفع؟</label><div class="seg" id="paid">
    <button type="button" ${on('drawer')} ${drawer ? '' : 'disabled'}>من درج الشفت</button>
    <button type="button" ${on('cliq')}>من كليك (البنك)</button>
    <button type="button" ${on('outside')}>من جيبي / برّا</button></div>
    ${drawer ? '' : '<p class="muted" style="font-size:.85rem">ما في شفت مفتوح، فما بينحسب من الدرج.</p>'}`;
}
function bindPaid(m, v0 = !S.shift) {
  let v = paidKey(v0);
  m.querySelector('#paid').addEventListener('click', e => {
    const b = e.target.closest('[data-p]'); if (!b || b.disabled) return;
    v = b.dataset.p; m.querySelectorAll('#paid [data-p]').forEach(x => x.setAttribute('aria-pressed', x === b));
  });
  return () => v;
}

async function moneyRecords() {
  const [buys, exps, cols] = await Promise.all([db.all('purchases'), db.all('expenses'), db.all('collections')]);
  const mine = boss() ? null : await ownShiftIds();
  return [...buys.map(r => ({ ...r, _type: 'buy' })), ...exps.map(r => ({ ...r, _type: 'exp' })), ...cols.filter(isTransfer).map(r => ({ ...r, _type: 'tr' }))].filter(r => !mine || mine.has(r.shiftId) || (byMe(r) && (!S.user.askName || !r.shiftId || r.shiftId === S.shift?.id)))
    .sort((a, b) => b.at.localeCompare(a.at));
}

function openMoney() {
  const back = openModal(`<h2>💸 مشتريات ومصاريف ${closeBtn}</h2>
    <div class="seg"><button class="btn-big" data-go="buy">🛒 شراء بضاعة أو مواد</button><button class="btn-big" data-go="exp">🧾 مصروف</button><button class="btn-big" data-go="tr">💱 حوالة</button></div>
    ${boss() ? '<button class="btn-big" data-go="book" style="width:100%">📒 مرجع الأسعار: آخر كلفة لكل صنف</button>' : ''}
    <div id="mbox"></div>
    <div id="msum" class="kv" style="margin-top:10px"></div>
    <h3 style="margin:14px 0 6px">آخر الحركات</h3><div class="list" id="mlist"></div>`, m => {
    const draw = async () => {
      boxCard(m.querySelector('#mbox'));
      const rows = await moneyRecords();
      const month = new Date().toISOString().slice(0, 7);
      const live = rows.filter(r => !r.voidedAt && r.at.startsWith(month));
      const sum = type => live.filter(r => r._type === type).reduce((a, r) => a + (r.totalFils ?? r.amountFils), 0);
      m.querySelector('#msum').innerHTML = `<span>مشتريات${boss() ? '' : 'ي'} هالشهر</span><span class="num">${fmt(sum('buy'))}</span>
        <span>${boss() ? 'مصاريف' : 'مصاريفي'} هالشهر</span><span class="num">${fmt(sum('exp'))}</span>
        <span>ربح الحوالات هالشهر</span><span>${signed(live.filter(isTransfer).reduce((a, r) => a + feeOf(r), 0))}</span>`;
      m.querySelector('#mlist').innerHTML = rows.length ? rows.slice(0, 40).map(r => isTransfer(r) ? `
        <button class="item" style="text-align:start${r.voidedAt ? ';opacity:.5' : ''}" data-id="${r.id}" data-type="tr"><b>💱 ${esc(r.customerName)}</b><div style="font-size:.85rem">${r.voidedAt ? 'ملغية' : transferTxt(r)}</div>
          <div class="muted" style="font-size:.8rem">${dtm(r.at)} · ${esc(r.userName)}${r.note ? ' · ' + esc(r.note) : ''}${editedTag(r)}</div></button>` : `
        <button class="item" style="text-align:start${r.voidedAt ? ';opacity:.5' : ''}" data-id="${r.id}" data-type="${r._type}">
          <div class="row"><b>${r._type === 'buy' ? '🛒 ' + esc(r.supplier || 'مشتريات') : '🧾 ' + esc(r.kindName)}</b>
            <span class="num" style="text-align:end">${fmt(r.totalFils ?? r.amountFils)}</span></div>
          <div class="muted" style="font-size:.8rem">${dtm(r.at)} · ${esc(r.userName)} · ${PAID_NAME[r.paidFrom]}${r._type === 'buy' ? ` · ${r.lines.length} صنف` : ''}${r.note ? ' · ' + esc(r.note) : ''}${r.voidedAt ? ' · ملغي' : ''}</div>
        </button>`).join('') : '<p class="muted">لسا ما في أي حركة.</p>';
    };
    m.addEventListener('click', async e => {
      const go = e.target.closest('[data-go]');
      if (go) { if (go.dataset.go === 'buy') startPurchase(draw); else if (go.dataset.go === 'tr') openTransfer(draw); else if (go.dataset.go === 'book') openAdmin('costs'); else openExpense(draw); return; }
      const it = e.target.closest('[data-id]');
      if (it) moneyDetail(it.dataset.type, it.dataset.id, draw);
    });
    draw();
  });
}

async function moneyDetail(type, id, after) {
  const store = { buy: 'purchases', exp: 'expenses', tr: 'collections' }[type], tr = type === 'tr';
  const r = (await db.all(store)).find(x => x.id === id); if (!r) return;
  const can = await mayEdit(r);
  const body = type === 'buy'
    ? `<div class="kv">${r.lines.map(l => `<span>${esc(l.name)} × ${qtyFmt(l.qty)}</span><span class="num">${fmt(l.totalFils)}</span>`).join('')}
        <span class="sep"></span><span><b>المجموع</b></span><span class="num"><b>${fmt(r.totalFils)}</b></span></div>`
    : tr ? `<div class="kv"><span>${DIR_NAME[r.dir]}</span><span></span><span>الدرج</span><span>${signed(r.fils)}</span><span>كليك</span><span>${signed(r.cliqFils)}</span><span><b>ربحنا</b></span><span>${signed(feeOf(r))}</span></div>`
    : `<div class="kv"><span>النوع</span><span>${esc(r.kindName)}</span><span><b>المبلغ</b></span><span class="num"><b>${fmt(r.amountFils)}</b></span></div>`;
  const back = openModal(`<h2>${type === 'buy' ? '🛒 ' + esc(r.supplier || 'مشتريات') : tr ? '💱 ' + esc(r.customerName) : '🧾 ' + esc(r.kindName)} ${closeBtn}</h2>${body}
    <p class="muted">${dtm(r.at)} · ${esc(r.userName)}${tr ? '' : ` · ${PAID_NAME[r.paidFrom]}`}${r.note ? '<br>' + esc(r.note) : ''}${editedTag(r)}</p>
    ${r.voidedAt ? `<p class="warn">ملغي (${esc(r.voidedByName)})</p>` : !can ? `<p class="muted">${r.shiftId ? CLOSED_TXT : '🔒 انسجلت بدون شفت مفتوح، والتعديل عليها للمالك بس'}</p>` : `${r.legacy ? '' : `<button class="btn-big" id="medit" style="width:100%;margin-bottom:8px">✏️ ${type === 'buy' ? 'تعديل الأصناف' : tr ? 'تعديل الحوالة' : 'تعديل المصروف'}</button>`}<button class="btn-bad" id="mvoid" style="width:100%">إلغاء هاي الحركة</button>`}`, m => {
    m.querySelector('#medit')?.addEventListener('click', () => { const ok = () => { closeModal(back); after?.(); }; if (type === 'buy') editInvoice('buy', id, ok); else if (tr) openTransfer(ok, id); else openExpense(ok, r); });
    m.querySelector('#mvoid')?.addEventListener('click', async () => {
      const owner = approver();
      if (!(await askPin('إلغاء', 'بدك تلغي هاي الحركة؟ بتضل مسجلة بس ما بتنحسب.', 'إلغاء الحركة'))) return;
      if (!(await mayEdit(r))) { toast(CLOSED_TXT, true); closeModal(back); after?.(); return; }
      const voided = { ...(await db.get(store, r.id)), voidedAt: nowISO(), voidedById: owner.id, voidedByName: owner.name };
      if (tr) Object.assign(voided, { was: { fils: voided.fils, cliqFils: voided.cliqFils }, fils: 0, cliqFils: 0 }); // zero, so a phone on an older version adds nothing either
      const ops = [{ store, value: voided }, logEvent(type === 'buy' ? 'purchase_void' : tr ? 'transfer_void' : 'expense_void', tr ? { id: r.id, dir: r.dir, fils: r.fils, cliqFils: r.cliqFils, person: r.person } : { id: r.id, kind: r.kind, amountFils: r.amountFils })];
      if ((await db.get(store, r.id))?.voidedAt) { closeModal(back); after?.(); toast('هاي الحركة ملغية من قبل', true); return; }
      if (!r.legacy) { // take back exactly what this purchase added, also when a later count had already included it
        const net = new Map(); for (const v of await db.all('stock_moves')) if (v.refId === r.id && ['purchase', 'purchase_late'].includes(v.kind)) net.set(v.sku, (net.get(v.sku) || 0) + v.qty);
        for (const [sku, q] of net) if (q) ops.push({ store: 'stock_moves', value: { id: uuid(), at: nowISO(), sku, qty: -q, kind: 'purchase_void', refId: r.id } });
      }
      ops.push(...await closedOps(r.shiftId, { [store]: [voided] }));
      await db.putMany(ops);
      closeModal(back); after?.(); toast('انلغت');
    });
  });
}

/* ---------- money transfers for customers (cash against CliQ) ----------
   Kept with the collections: fils = what came into the drawer (minus: went out), cliqFils = the same for the bank account.
   Only the difference between the two is the shop's profit; the amounts themselves are never sales. */
const isTransfer = r => r.type === 'transfer';
const feeOf = r => r.fils + r.cliqFils;
const DIR_NAME = { out: 'حوّلنا كليك وأخذنا كاش', in: 'وصلنا كليك وعطينا كاش' };
const signed = v => `<b class="num ${tone(v)}" dir="ltr">${v > 0 ? '+' : v < 0 ? '-' : ''}${fmt(Math.abs(v))}</b>`;
const transferTxt = r => `الدرج ${signed(r.fils)} · كليك ${signed(r.cliqFils)} · ربح ${signed(feeOf(r))}`;
// The shop's own fee list: the items named "حوالة 30-50", "حوالة أقل من 20"... at their prices. Only fills the box in; it can be changed.
function feeFor(fils) {
  let best = null;
  for (const p of S.products) { if (!isService(p) || p.status === 'inactive' || p.merged_into || !(p.price_fils > 0)) continue;
    const top = (p.name.replace(/[٠-٩]/g, d => '٠١٢٣٤٥٦٧٨٩'.indexOf(d)).match(/\d+/g) || []).pop() * 1000; if (!top) continue;
    if ((/[أا]قل/.test(p.name) ? fils < top : fils <= top) && (!best || top < best.top)) best = { top, fee: p.price_fils }; }
  return best?.fee ?? 0;
}
async function openTransfer(after, id) {
  const r = id ? await db.get('collections', id) : null, mark = JSON.stringify(r);
  if (id ? !r || r.voidedAt : !(await needShift())) return;
  if (r && !(await mayEdit(r))) { toast(CLOSED_TXT, true); return; }
  let dir = r?.dir || 'out', sure = false;
  const back = openModal(`<h2>${r ? '✏️ تعديل الحوالة' : '💱 حوالة'} ${closeBtn}</h2>
    <form id="tf"><div class="seg" id="tdir" style="grid-template-columns:1fr 1fr"><button type="button" class="btn-big" data-d="out">الزبون بيعطينا كاش<br><small>وإحنا بنحوّل كليك</small></button><button type="button" class="btn-big" data-d="in">الزبون بيحوّلنا كليك<br><small>وبياخد كاش</small></button></div>
      <div class="row"><div><label id="lq"></label><input name="cliq" inputmode="decimal" class="num" autocomplete="off" value="${r ? fmt(Math.abs(r.cliqFils)) : ''}"></div>
        <div><label id="lc"></label><input name="cash" inputmode="decimal" class="num" autocomplete="off" value="${r ? fmt(Math.abs(r.fils)) : ''}"></div></div>
      <p class="alert" id="tsum"></p>
      <label>اسم الزبون أو رقمه (اختياري)</label><input name="name" autocomplete="off" value="${esc(r?.person || '')}">
      <label>ملاحظة (اختياري)</label><input name="note" autocomplete="off" value="${esc(r?.note || '')}">
      <p class="warn" hidden></p><button class="btn-primary btn-big" style="margin-top:12px;width:100%">${r ? 'حفظ التعديلات' : 'حفظ الحوالة'}</button></form>`, m => {
    const f = m.querySelector('#tf'), warn = f.querySelector('.warn'), say = t => { warn.hidden = false; warn.textContent = t; };
    let typed = Boolean(r);
    const read = () => { const q = parseJOD(f.elements.cliq.value), c = parseJOD(f.elements.cash.value), s = dir === 'out' ? 1 : -1; return q > 0 && c > 0 ? { fils: s * c, cliqFils: -s * q } : null; };
    const draw = () => {
      m.querySelectorAll('[data-d]').forEach(b => b.setAttribute('aria-pressed', b.dataset.d === dir));
      m.querySelector('#lq').textContent = dir === 'out' ? 'كم حوّلنا كليك؟' : 'كم وصلنا كليك؟'; m.querySelector('#lc').textContent = dir === 'out' ? 'كم أخذنا كاش؟' : 'كم عطينا كاش؟';
      const v = read(); m.querySelector('#tsum').innerHTML = v ? transferTxt(v) : 'اكتب المبلغين، والفرق بينهم ربحنا';
      sure = false; warn.hidden = true;
    };
    m.querySelector('#tdir').addEventListener('click', e => { const b = e.target.closest('[data-d]'); if (b) { dir = b.dataset.d; fill(); draw(); } });
    f.elements.cash.addEventListener('input', () => { typed = f.elements.cash.value.trim() !== ''; });
    const fill = () => { const q = parseJOD(f.elements.cliq.value); if (!typed) f.elements.cash.value = q > 0 ? fmt(Math.max(0, dir === 'out' ? q + feeFor(q) : q - feeFor(q))) : ''; };
    f.elements.cliq.addEventListener('input', fill);
    f.addEventListener('input', draw); draw();
    f.addEventListener('submit', async e => {
      e.preventDefault(); const btn = f.querySelector('.btn-primary'); if (btn.disabled) return;
      const v = read(); if (!v) { say('اكتب المبلغين بالدينار، مثلاً 20 و 20.500'); return; }
      if (feeOf(v) < 0 && !sure) { say(`هيك بنخسر ${fmt(-feeOf(v))}. إذا الأرقام صح اكبس حفظ كمان مرة`); sure = true; return; }
      const now = nowISO(), person = f.elements.name.value.trim() || null, note = f.elements.note.value.trim() || null;
      const base = { type: 'transfer', dir, method: 'cash', ...v, person, note, customerId: null, customerName: `حوالة${person ? ' ' + person : ''}` };
      btn.disabled = true;
      try {
        if (!r) {
          const rec = { id: uuid(), at: now, shiftId: S.shift.id, userId: S.user.id, userName: who(), ...base };
          await db.putMany([{ store: 'collections', value: rec }, logEvent('transfer', { id: rec.id, dir, fils: v.fils, cliqFils: v.cliqFils, person })]);
          closeModal(back); after?.(); toast(`انحفظت الحوالة. ربحنا ${fmt(feeOf(v))}`); return;
        }
        const diff = [r.dir !== dir && `${DIR_NAME[r.dir]} ← ${DIR_NAME[dir]}`, r.cliqFils !== v.cliqFils && `كليك ${fmt(Math.abs(r.cliqFils))} ← ${fmt(Math.abs(v.cliqFils))}`, r.fils !== v.fils && `كاش ${fmt(Math.abs(r.fils))} ← ${fmt(Math.abs(v.fils))}`,
          r.person !== person && `الاسم ${r.person || '—'} ← ${person || '—'}`, r.note !== note && `ملاحظة ${r.note || '—'} ← ${note || '—'}`].filter(Boolean);
        if (!diff.length) { closeModal(back); return; }
        const next = { ...r, ...base, updatedAt: now, edits: [...(r.edits || []), { at: now, by: who(), diff }] };
        if (await saveMoneyEdit('collections', r, next, mark, diff, 'transfer_edit', say)) { closeModal(back); after?.(); toast('انحفظ التعديل'); }
        btn.disabled = false;
      } catch { btn.disabled = false; say('ما انحفظ. جرّب كمان مرة'); }
    });
  });
}
// One password, then the record, its closed shift and the log together. extra: other records that change with it.
async function saveMoneyEdit(store, r, next, mark, diff, event, say, extra = async () => []) {
  if (!(await askPin('حفظ التعديل', diff.map(esc).join('<br>'), 'احفظ'))) return false;
  if (!(await mayEdit(r))) { say(CLOSED_TXT); return false; }
  if (JSON.stringify(await db.get(store, r.id)) !== mark) { say('هاي الحركة تغيّرت من جهاز ثاني. سكّر الشاشة وافتحها من جديد'); return false; }
  await db.putMany([{ store, value: next }, ...await extra(), ...await closedOps(r.shiftId, { [store]: [next] }), logEvent(event, { id: r.id, diff })]);
  return true;
}
// An expense that went into the stock as cups or sugar: its stock follows the corrected amount and count.
async function expenseStock(r, next) {
  const all = (await db.all('stock_moves')).map(m => ({ ...m })), l = all.find(m => m.id === `link-${r.id}`); if (!l) return [];
  const before = new Map(all.map(m => [m.id, JSON.stringify(m)])), now = next.updatedAt, item = S.products.find(p => p.sku === l.sku), g = goodsIn(next);
  const stays = g && item === (g.what === 'cup' ? cupItem() : sugarItem()), qty = stays ? g.qty : 0;
  shiftNextCount(all, l.sku, l.at, +(qty - l.qty).toFixed(4), now);
  Object.assign(l, { qty, costFils: stays ? next.amountFils : 0, updatedAt: now }); if (!stays) { l.fromExpense = false; l.refId = null; } // an ordinary expense again
  const ops = all.filter(m => before.get(m.id) !== JSON.stringify(m)).map(value => ({ store: 'stock_moves', value }));
  if (stays && item.last_bought_at === r.at) ops.push({ store: 'products', value: { ...item, cost_fils: Math.round(next.amountFils / qty), updatedAt: now } });
  return ops;
}

/* ---------- how much cash and how much in the bank ----------
   The owner types two numbers once: the cash kept outside the drawer, and the CliQ account. From then on:
   drawer = what the open shift should hold (or the last count); outside = typed + what was taken out between one shift's end and
   the next one's start; bank = typed + every CliQ payment in, minus what was paid or sent from it. */
async function boxNow() {
  const shifts = (await db.all('shifts')).filter(s => !s.legacy).sort((a, b) => a.openedAt.localeCompare(b.openedAt)), open = shifts.filter(s => !s.closedAt).pop();
  const endOf = s => s.countedFils ?? s.expectedFils ?? 0, lastShut = shifts.filter(s => s.closedAt).sort((a, b) => a.closedAt.localeCompare(b.closedAt)).pop();
  const drawer = open ? (await shiftTotals(open)).expectedCash : lastShut ? endOf(lastShut) : 0, b = SHOP.box;
  if (!b) return { drawer, open };
  const [sales, voids, cols, buys, exps] = await Promise.all(['sales', 'voids', 'collections', 'purchases', 'expenses'].map(s => db.all(s)));
  const T = b.at, dead = new Set(voids.map(v => v.saleId)); let safe = b.safeFils, bank = b.bankFils;
  shifts.forEach((s, i) => { if (i && s.openedAt > T && shifts[i - 1].closedAt) safe += endOf(shifts[i - 1]) - s.openingFils; });
  for (const s of sales) if (s.at > T && !s.legacy && !dead.has(s.id)) for (const p of s.payments || []) if (p.method === 'cliq') bank += p.fils;
  for (const c of cols) if (c.at > T && !c.voidedAt) bank += isTransfer(c) ? c.cliqFils : c.method === 'cliq' ? c.fils : 0;
  // A paper invoice carries its own date: written today for today counts, one from before the starting day was paid before it.
  const since = r => r.at > T || (r.enteredAt > T && dayOf(r.at) >= dayOf(T));
  for (const r of [...buys, ...exps]) if (r.paidFrom === 'cliq' && !r.voidedAt && !r.legacy && since(r)) bank -= r.totalFils ?? r.amountFils;
  return { drawer, open, safe, bank, cash: drawer + safe, total: drawer + safe + bank, at: T, by: b.by };
}
async function boxCard(box) {
  if (!boss() || !box) return;
  const b = await boxNow(), set = b.total != null;
  box.innerHTML = `<div class="item"><b>💰 كم معنا هلأ</b>${set ? `<div class="tiles"><div class="tile"><small>كاش</small><b class="num" id="bx-cash" dir="ltr">${fmt(b.cash)}</b></div><div class="tile"><small>بالبنك (كليك)</small><b class="num" id="bx-bank" dir="ltr">${fmt(b.bank)}</b></div><div class="tile"><small>المجموع</small><b class="num" id="bx-all" dir="ltr">${fmt(b.total)}</b></div></div>
      <div class="kv"><span>${b.open ? 'المفروض بالدرج هلأ' : 'بالدرج من آخر إغلاق'}</span><span class="num">${fmt(b.drawer)}</span><span>كاش برّا الدرج</span><span class="num" dir="ltr">${fmt(b.safe)}</span></div>
      <p class="muted" style="font-size:.8rem">محسوب من أرقام ${dtm(b.at)} (${esc(b.by)}).</p>` : '<p class="muted">اكتب الرقمين مرة وحدة، وبعدها بينحسب لحاله مع كل بيع وشراء ومصروف وحوالة.</p>'}
    <details ${set ? '' : 'open'}><summary>${set ? 'صحّح الأرقام' : 'أرقام البداية'}</summary><form><div class="row"><div><label>كاش برّا الدرج (دينار)</label><input name="safe" inputmode="decimal" class="num" autocomplete="off"></div><div><label>رصيد كليك بالبنك هلأ</label><input name="bank" inputmode="decimal" class="num" autocomplete="off"></div></div>
      <p class="muted" style="font-size:.8rem">الكاش اللي بالدرج (${fmt(b.drawer)}) بينحسب لحاله، لا تكتبه. إذا ما في كاش برّا اكتب 0.</p><p class="warn" hidden></p><button class="btn-primary btn-big" style="width:100%">احفظ</button></form></details></div>`;
  box.querySelector('form').addEventListener('submit', async e => {
    e.preventDefault(); const f = e.target, v = k => (f.elements[k].value.trim() === '' ? null : parseJOD(f.elements[k].value)), safe = v('safe'), bank = v('bank'), w = f.querySelector('.warn');
    if (safe === null || bank === null) { w.hidden = false; w.textContent = 'اكتب الرقمين بالدينار'; return; }
    if (!(await askPin('أرقام الكاش والبنك', `كاش برّا الدرج ${fmt(safe)}<br>كليك بالبنك ${fmt(bank)}`, 'احفظ'))) return;
    const next = { ...SHOP, ...(await db.getMeta('shop', {})), box: { safeFils: safe, bankFils: bank, at: nowISO(), by: who() } };
    await db.putMany([{ store: 'meta', value: { key: 'shop', value: next } }, logEvent('box_set', { safeFils: safe, bankFils: bank })]); SHOP = next; await boxCard(box); toast('انحفظت الأرقام');
  });
}

async function openExpense(after, old) { // old: the expense being corrected
  const r = old ? await db.get('expenses', old.id) : null, mark = JSON.stringify(r);
  if (r && !(await mayEdit(r))) { toast(CLOSED_TXT, true); return; }
  let kind = r?.kind ?? null;
  const back = openModal(`<h2>${r ? '✏️ تعديل المصروف' : '🧾 مصروف'} ${closeBtn}</h2>
    <form id="ef"><label>شو المصروف؟</label>
      <div class="seg" id="ekind" style="flex-wrap:wrap">${EXPENSE_KINDS.map(([k, t]) => `<button type="button" class="chip" data-k="${k}" aria-pressed="${k === kind}">${t}</button>`).join('')}</div>
      <input name="other" placeholder="اكتب شو هو" ${kind === 'other' ? `value="${esc(r.kindName)}"` : 'hidden'} autocomplete="off">
      <label>المبلغ (دينار)</label><input name="amount" inputmode="decimal" class="num" autocomplete="off" value="${r ? fmt(r.amountFils) : ''}">
      ${r ? paidFromHTML(r.paidFrom, Boolean(r.shiftId)) : paidFromHTML()}
      <label>ملاحظة (اختياري)</label><input name="note" autocomplete="off" value="${esc(r?.note || '')}">
      <p class="warn" hidden></p>
      <div id="goods" class="alert" hidden>هاي بضاعة بتنعدّ؟ سجّلها شراء عشان تنزل بالمخزون وتنحسب كلفتها. إذا لأ (صيانة مثلاً) اكبس حفظ كمان مرة.<button type="button" id="togoods" style="width:100%;margin-top:6px">🛒 سجّلها شراء</button></div>
      <button class="btn-primary btn-big" style="margin-top:12px">${r ? 'حفظ التعديلات' : 'حفظ المصروف'}</button></form>`, m => {
    const f = m.querySelector('#ef'); const paid = r ? bindPaid(m, r.paidFrom) : bindPaid(m), forget = autoKeep(f, `hufhuf-exp-${S.user.id}${r ? '-' + r.id : ''}`);
    m.querySelector('#ekind').addEventListener('click', e => {
      const b = e.target.closest('[data-k]'); if (!b) return;
      if (b.dataset.k === 'cups' && !r) { toGoods('#add-cup'); return; }
      kind = b.dataset.k; m.querySelectorAll('#ekind [data-k]').forEach(x => x.setAttribute('aria-pressed', x === b));
      f.other.hidden = kind !== 'other'; if (kind === 'other') f.other.focus(); else f.amount.focus();
    });
    let asked = false;
    const maybe = () => { const t = f.other.value; return CUP_RE.test(t) ? '#add-cup' : SUGAR_RE.test(t) ? '#add-sugar' : COFFEE_RE.test(t) ? '#add-bean' : null; };
    m.querySelector('#togoods').onclick = () => toGoods(maybe() || '#add-cup');
    f.other.addEventListener('input', () => { asked = false; m.querySelector('#goods').hidden = true; });
    const toGoods = async id => {
      const total = f.amount.value.trim(), note = f.note.value.trim(), from = paid(); forget(); closeModal(back); await startPurchase(after);
      const box = [...document.querySelectorAll('#modal-root #psave')].pop()?.parentElement; if (!box) return;
      if (note && !box.querySelector('#pnote').value) box.querySelector('#pnote').value = note;
      box.querySelector(`#paid [data-p="${from}"]`)?.click(); S.seed = total ? { total } : null; box.querySelector(id)?.click(); toast('هاي بضاعة: اكتب العدد والمجموع، والنظام بيحسب كلفة الوحدة');
    };
    f.addEventListener('submit', async e => {
      e.preventDefault();
      const warn = f.querySelector('.warn'); const say = t => { warn.hidden = false; warn.textContent = t; toast(t, true); };
      const btn = f.querySelector('.btn-primary'); if (btn.disabled) return;
      warn.hidden = true;
      if (!kind) return say('اختار نوع المصروف');
      if (!r && kind === 'other' && !asked && maybe()) { asked = true; m.querySelector('#goods').hidden = false; return; }
      const kindName = kind === 'other' ? f.other.value.trim() : EXPENSE_KINDS.find(k => k[0] === kind)[1];
      if (!kindName) return say('اكتب شو المصروف');
      const amount = parseJOD(f.amount.value);
      if (!amount) return say('اكتب المبلغ بالدينار، مثلاً 1.500');
      if (r) {
        const now = nowISO(), note = f.note.value.trim() || null, next = { ...r, kind, kindName, amountFils: amount, paidFrom: paid(), note, updatedAt: now };
        const diff = [r.kindName !== kindName && `${r.kindName} ← ${kindName}`, r.amountFils !== amount && `المبلغ ${fmt(r.amountFils)} ← ${fmt(amount)}`, r.paidFrom !== next.paidFrom && `${PAID_NAME[r.paidFrom]} ← ${PAID_NAME[next.paidFrom]}`, (r.note || null) !== note && `ملاحظة ${r.note || '—'} ← ${note || '—'}`].filter(Boolean);
        if (!diff.length) { forget(); closeModal(back); return; }
        next.edits = [...(r.edits || []), { at: now, by: who(), diff }]; btn.disabled = true;
        try { if (await saveMoneyEdit('expenses', r, next, mark, diff, 'expense_edit', say, () => expenseStock(r, next))) { forget(); await reload(); closeModal(back); after?.(); toast('انحفظ التعديل'); } } catch { say('ما انحفظ التعديل. جرّب كمان مرة'); }
        btn.disabled = false; return;
      }
      const rec = { id: uuid(), at: nowISO(), userId: S.user.id, userName: who(), shiftId: S.shift?.id ?? null,
        kind, kindName, amountFils: amount, paidFrom: paid(), note: f.note.value.trim() || null };
      btn.disabled = true;
      try {
        await db.putMany([{ store: 'expenses', value: rec }, logEvent('expense', { id: rec.id, kind, amountFils: amount, paidFrom: rec.paidFrom })]);
      } catch { btn.disabled = false; return say('ما انحفظ المصروف. جرّب كمان مرة، وإذا ضلت سكّر التطبيق وافتحه'); }
      forget(); closeModal(back); after?.(); toast(`انحفظ المصروف ${fmt(amount)}`);
    });
  });
}

// A supplier invoice prepared as a file (type 'hufhuf-invoice'): it opens the purchase screen already filled,
// to be checked and saved there. Its number is the record's id, so the same invoice can never be entered twice.
async function openInvoiceFile(text, after) {
  let d; try { d = JSON.parse(text); } catch { /* checked below */ }
  const ok = d?.type === 'hufhuf-invoice' && d.no && !Number.isNaN(Date.parse(d.at)) && Array.isArray(d.lines) && d.lines.length
    && d.lines.every(l => l.label && l.qty > 0 && Number.isInteger(l.totalFils) && l.totalFils > 0)
    && d.lines.reduce((a, l) => a + l.totalFils, 0) === d.totalFils;
  if (!ok) { toast('هاد مش ملف فاتورة صحيح', true); return; }
  matchLines(d.lines);
  await openInvoice(d, after);
}

// Find each line's item in the shop's list. Items the shop added itself may carry a slightly different name in the file,
// so a similar one among them is asked about; a new item is only made when nothing the shop added looks like it.
const into = p => (p?.merged_into && S.products.find(x => x.sku === p.merged_into)) || p;
function matchLines(lines) {
  const SUPPLY = norm('مواد'), builtIn = new Set(SEED_PRODUCTS.map(p => p.sku));
  for (const l of lines) {
    if (l.sku && S.products.some(p => p.sku === l.sku)) continue;
    const coded = l.barcode ? byCode(l.barcode) : null, p = into(coded || S.products.find(x => !isLoose(x) && norm(x.name) === norm(l.label)));
    l.supply = l.cat ? norm(l.cat).startsWith(SUPPLY) : false;
    const sect = l.cat && !l.supply ? pickCats().find(c => norm(c.name) === norm(l.cat)) : null;
    if (l.cat || !l.category) l.category = l.supply ? 'hot' : sect?.id || 'other';
    l.catUnknown = Boolean(l.cat && !l.supply && !sect);
    if (p) { l.sku = p.sku; l.check = Boolean(coded && norm(coded.name) !== norm(l.label)); continue; }
    const like = findItems(S.products.filter(x => !isLoose(x)), l.label), own = like.filter(x => !builtIn.has(x.sku));
    const twice = l.barcode && lines.some(x => x !== l && x.barcode === l.barcode && x.label !== l.label);
    if (own.length) l.maybe = own.slice(0, 3).map(x => x.name);
    else if ((l.sellFils || l.supply) && !twice) l.create = true;
    else if (like.length === 1) { l.sku = like[0].sku; l.check = true; }
  }
}

// The filled Excel template: find each item in the shop's list, then open the same screen for checking.
async function openPurchaseSheet(buf, after) {
  let d; try { d = await readPurchase(buf); } catch (e) { d = { errors: [/[\u0600-\u06FF]/.test(e.message) ? e.message : 'ما قدرت أقرا الملف'] }; }
  const today = new Intl.DateTimeFormat('en-CA', { timeZone: 'Asia/Amman' }).format(new Date());
  if (!d.errors && d.date > today) d.errors = ['تاريخ الفاتورة بالمستقبل'];
  if (d.errors) { openModal(`<h2>الملف بده تصليح ${closeBtn}</h2><p>ما دخل شي. صلّح هدول بالملف وارفعه كمان مرة:</p><ul>${d.errors.slice(0, 30).map(x => `<li>${esc(x)}</li>`).join('')}</ul>`); return; }
  matchLines(d.lines);
  const stampDay = d.date || today;
  await openInvoice({ ...d, fromSheet: true, no: d.no || `x${(await sha256(JSON.stringify([stampDay, d]))).slice(0, 16)}`, noNumber: !d.no,
    at: stampDay === today ? nowISO() : `${stampDay}T12:00:00+03:00` }, after);
}

async function openInvoice(d, after) {
  const same = (await db.all('purchases')).filter(r => r.id === `inv-${d.no}` || r.id.startsWith(`inv-${d.no}~`));
  // Two suppliers can use the same number: it is the same invoice only if the supplier or the total also match.
  const old = same.find(r => !r.voidedAt && (r.totalFils === d.totalFils || norm(r.supplier) === norm(d.supplier)));
  if (same.length && !old) d.idSuffix = `~${same.length + 1}`;
  if (old) { toast(`هاي الفاتورة مسجّلة من قبل (${old.userName})`, true); return; }
  // The same invoice typed by hand, or taken from another file, has another number: same day and same total is enough to stop and ask.
  const twin = (await db.all('purchases')).find(r => !r.voidedAt && !r.legacy && r.totalFils === d.totalFils && dayOf(r.at) === dayOf(d.at));
  if (twin && !(await confirmModal('يمكن مسجّلة من قبل', `في مشتريات بنفس اليوم ونفس المجموع <b class="num">${fmt(twin.totalFils)}</b> سجّلها ${esc(twin.userName)}${twin.supplier ? ` (${esc(twin.supplier)})` : ''}. إذا دخلت مرتين بيتضاعف المخزون.`, 'هاي فاتورة ثانية، كمّل', true))) return;
  // Items counted after the goods arrived: their count already includes them.
  const moves = await db.all('stock_moves'), t = new Date(d.at).toISOString();
  d.late = [...new Set(moves.filter(m => m.reason === 'count' && m.at > t).map(m => m.sku))];
  openPurchase(after, d);
}

// An invoice line with no matching item yet: link it to an item that exists, or add it as new with its selling price.
function resolveLine(l) {
  return new Promise(resolve => {
    let picked = null;
    const back = openModal(`<h2>${esc(l.label)} ${closeBtn}</h2>
      <p class="muted">تكلفة الحبة <b class="num">${fmt(Math.round(l.totalFils / l.qty))}</b> · الكمية ${qtyFmt(l.qty)}</p>
      <button type="button" class="btn-big" id="r-old" style="width:100%">موجود عندي: اختاره من القائمة</button>
      <form id="r-new"><h3>أو صنف جديد</h3>
        <label>الاسم</label><input name="pname" value="${esc(l.name || l.label)}" autocomplete="off"><div data-like></div>
        <label>سعر البيع للحبة (دينار)</label><input name="price" inputmode="decimal" class="num" value="${l.sellFils ? fmt(l.sellFils) : ''}" autocomplete="off">
        <label>الباركود (اختياري)</label><div class="row"><input name="barcode" data-scan-target class="num" value="${esc(l.barcode)}" autocomplete="off"><button type="button" data-cam style="flex:none">📷</button></div>
        <p class="warn" hidden></p><button class="btn-primary btn-big" style="margin-top:12px">زيده صنف جديد</button></form>`, (m, b0) => {
      const use = p => { picked = { product: p, isNew: isUnsaved(p) }; closeModal(b0); };
      m.querySelector('#r-old').onclick = async () => { const p = await pickProduct('اختار الصنف', { like: l.label }); if (p) use(p); };
      const f = m.querySelector('#r-new'), like = () => { m.querySelector('[data-like]').innerHTML = likeHTML(f.pname.value); };
      f.pname.addEventListener('input', like); like();
      m.addEventListener('click', e => { const b = e.target.closest('[data-use]'); if (b) use(S.products.find(p => p.sku === b.dataset.use)); });
      const scan = code => { f.barcode.value = code; };
      b0._onScan = scan; m.querySelector('[data-cam]').onclick = () => openScanner(scan);
      f.barcode.addEventListener('keydown', e => { if (e.key === 'Enter') e.preventDefault(); });
      f.addEventListener('submit', () => {
        const warn = f.querySelector('.warn'), say = (t, p) => { warn.hidden = false; warn.innerHTML = esc(t) + (p ? `<br>${useBtn(p, `استعمل ${p.name}`)}` : ''); };
        const name = f.pname.value.trim(), price = parseJOD(f.price.value), code = cleanCode(f.barcode.value) || null;
        if (!name) return say('اكتب اسم الصنف');
        const twin = sameName(name); if (twin) return say('هالاسم موجود عندك.', twin);
        if (!price) return say('اكتب سعر البيع، مثلاً 2.600');
        const clash = code && byCode(code); if (clash) return say(`الباركود مربوط بـ ${clash.name}.`, clash);
        const category = l.category || 'other';
        use(addUnsaved({ sku: nextSku(), name, category, department: DEPT_OF(category), price_fils: price, barcode: code,
          status: 'confirmed', units_per_pack: null, parent_sku: null, updatedAt: nowISO() }));
      });
    });
    back._onClose = () => resolve(picked);
  });
}

// New items of the open purchase: usable straight away, written only when the purchase is saved.
const isUnsaved = p => S.unsaved.some(x => x.sku === p.sku);
function addUnsaved(p) { S.unsaved.push(p); if (!S.products.some(x => x.sku === p.sku)) S.products.push(p); return p; }
const buyKey = () => `hufhuf-buy-${S.user.id}`;

// Open the purchase screen, with what was typed last time if it was never saved.
async function startPurchase(after) {
  const d = kept(buyKey());
  if (d?.lines?.length && !(await db.get('purchases', d.recId))) { openPurchase(after, d.inv, d); return; }
  keep(buyKey(), null); openPurchase(after);
}

function openPurchase(after, inv = null, draft = null) {
  const recId = draft?.recId || (inv ? `inv-${inv.no}${inv.idSuffix || ''}` : uuid()); // fixed once: saving twice can only write the same record
  let saved = false;
  S.unsaved = [];
  const made = new Map(); // new items of the file, one per name
  const lines = draft ? draft.lines.map(l => {
    const p = S.products.find(x => x.sku === l.sku);
    return { ...l, product: l.isNew ? (isUnsaved(l) ? p : addUnsaved(l.product)) : p || l.product };
  }) : (inv?.lines || []).map(l => { // { sku, name, qty, totalFils, product (new or changed), isNew }
    let p = l.sku && S.products.find(x => x.sku === l.sku), isNew = false;
    if (l.create) {
      p = made.get(norm(l.label)); isNew = true;
      if (!p) {
        p = { sku: nextSku(), name: l.label, category: l.category, department: DEPT_OF(l.category), price_fils: l.supply ? null : l.sellFils, barcode: l.barcode,
          status: l.supply ? 'supply' : 'confirmed', units_per_pack: null, parent_sku: null, updatedAt: nowISO() };
        made.set(norm(l.label), addUnsaved(p));
      }
    }
    return { sku: p?.sku, name: p?.name || l.label, qty: l.qty, totalFils: l.totalFils, product: p || null, isNew, src: l };
  });
  // What the file said about a line, and whether it needs a look before saving.
  const lineNote = l => {
    if (!l.product) return ['warn', l.src.maybe ? `شبيه بـ ${l.src.maybe.map(esc).join('، ')}: اكبس اختار وحدّد إذا نفسه أو جديد` : 'مش معروف: لازم تختاره أو تزيده جديد'];
    if (l.isNew && l.src.catUnknown) return ['warn', `صنف جديد · القسم "${esc(l.src.cat)}" مش موجود بالتطبيق، فبيدخل تحت أخرى`];
    if (l.isNew) return ['', `صنف جديد${l.product.price_fils != null ? ` · بيع ${fmt(l.product.price_fils)}` : ' · مواد مش للبيع'}. تأكد إنه مش مسجّل باسم ثاني`];
    if (inv?.late?.includes(l.sku)) return ['warn', 'انعدّ بعد هالفاتورة: عدده ما بيزيد، بس الكلفة بتنسجل'];
    if (l.src.check) return ['warn', `بالملف: ${esc(l.src.label)} (تأكد إنه نفسه)`];
    if (l.src.sellFils && l.product.price_fils != null && l.src.sellFils !== l.product.price_fils) return ['warn', `سعر البيع بالملف ${fmt(l.src.sellFils)} وبالتطبيق ${fmt(l.product.price_fils)}: سعر التطبيق ما رح يتغيّر`];
    return ['muted', `بالملف: ${esc(l.src.label)}`];
  };
  const back = openModal(`<h2>🛒 شراء بضاعة أو مواد ${closeBtn}</h2>
    ${draft ? '<p class="alert">رجّعنا المشتريات اللي ما انحفظت. كمّلها واحفظها، أو <button type="button" class="btn-ghost" id="pfresh">امسحها وابدأ من جديد</button></p>' : ''}
    <label>من وين؟ (المورّد أو المحل، اختياري)</label><input id="sup" autocomplete="off">
    <div class="row" style="margin-top:10px;gap:6px">
      <button type="button" id="add-old">+ صنف مسجّل</button><button type="button" id="add-new">+ صنف جديد</button><button type="button" id="add-cam" style="flex:none">📷</button></div>
    ${inv ? '' : '<div class="row" style="margin-top:6px;gap:6px"><button type="button" id="add-bean">☕ أكياس بن ربع</button><button type="button" id="add-cup">🥤 كاسات كرتون</button><button type="button" id="add-sugar">🍚 سكر</button></div>'}
    ${inv ? `<p class="muted">${inv.noNumber ? 'فاتورة بدون رقم' : `فاتورة رقم <b class="num">${esc(inv.no)}</b>`} · ${dtm(inv.at)}<br>راجع الأصناف، وبعدين احفظ. ما بينحفظ شي قبل ما تكبس حفظ.</p>`
      : '<button type="button" id="add-file" style="width:100%;margin-top:6px">📥 ارفع ملف مشتريات (إكسل)</button><input type="file" id="add-filef" accept=".xlsx,.json,application/json,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" hidden><p style="margin:6px 0 0;font-size:.85rem"><a href="hufhuf-purchases-template.xlsx" download>⬇️ نزّل القالب الفاضي</a></p>'}
    <div class="list" id="plines" style="margin-top:8px"></div>
    <div class="kv" id="ptotal"></div>
    ${paidFromHTML(!S.shift || Boolean(inv))}
    <label>ملاحظة (اختياري)</label><input id="pnote" autocomplete="off">
    <p class="warn" hidden></p>
    <button class="btn-primary btn-big" id="psave" style="margin-top:12px">حفظ المشتريات</button>`, (m, back0) => {
    const paid = bindPaid(m, !S.shift || Boolean(inv));
    const draw = () => {
      m.querySelector('#plines').innerHTML = lines.length ? lines.map((l, i) => `
        <div class="item"><div class="row"><b>${esc(l.name)}${l.isNew ? ' <span class="badge">جديد</span>' : ''}</b>
          <span class="num" style="text-align:end">${fmt(l.totalFils)}</span></div>
          ${l.src ? `<div class="row" style="font-size:.85rem"><span class="${lineNote(l)[0]}">${lineNote(l)[1]}</span>
            <button type="button" class="${l.product ? 'btn-ghost' : 'btn-primary'}" data-fix="${i}" style="flex:none">${l.product ? 'غيّر' : 'اختار'}</button></div>` : ''}
          <div class="row muted" style="font-size:.85rem"><span>${qtyFmt(l.qty)} × ${fmt(Math.round(l.totalFils / l.qty))}</span>
          <span style="flex:none"><button type="button" class="btn-ghost" data-ed="${i}">✏️ عدّل</button><button type="button" class="btn-ghost" data-rm="${i}">حذف</button></span></div>
          ${l.set?.price_fils != null ? `<div class="muted" style="font-size:.8rem">سعر البيع بيصير <span class="num">${fmt(l.set.price_fils)}</span></div>` : ''}
          ${l.link ? `<div class="muted" style="font-size:.8rem">🏷️ رح ينربط باركود <span class="num">${esc(l.link)}</span></div>` : ''}</div>`).join('')
        : '<p class="muted">زيد الأصناف اللي اشتريتها.</p>';
      const total = lines.reduce((a, l) => a + l.totalFils, 0);
      m.querySelector('#ptotal').innerHTML = lines.length ? `<span><b>المجموع</b></span><span class="num"><b>${fmt(total)}</b></span>` : '';
      m.querySelector('p.warn').hidden = true; stash();
    };
    const stash = () => keep(buyKey(), lines.length ? { recId, inv, lines, sup: m.querySelector('#sup').value, note: m.querySelector('#pnote').value } : null);
    m.querySelector('#sup').addEventListener('input', stash); m.querySelector('#pnote').addEventListener('input', stash);
    m.querySelector('#pfresh')?.addEventListener('click', async () => {
      if (!(await askPin('ابدأ من جديد', `بدك تمسح ${lines.length} صنف ما انحفظوا؟`, 'امسح'))) return;
      await db.putMany([logEvent('draft_clear', { what: 'مشتريات', items: lines.map(l => `${l.name} × ${qtyFmt(l.qty)} = ${fmt(l.totalFils)}`) })]);
      lines.length = 0; keep(buyKey(), null); closeModal(back); openPurchase(after);
    });
    const push = l => { if (l) { lines.push(l); draw(); } }, seed = () => { const s = S.seed || null; S.seed = null; return s; };
    m.querySelector('#add-file')?.addEventListener('click', () => m.querySelector('#add-filef').click());
    m.querySelector('#add-filef')?.addEventListener('change', async e => {
      const file = e.target.files[0]; e.target.value = ''; if (!file) return;
      if (lines.length) { toast('احفظ أو احذف الأصناف اللي زدتها أول', true); return; }
      const buf = await file.arrayBuffer(); closeModal(back);
      if (new Uint8Array(buf)[0] === 0x50) openPurchaseSheet(buf, after); else openInvoiceFile(new TextDecoder().decode(buf), after);
    });
    m.querySelector('#plines').addEventListener('click', async e => {
      const b = e.target.closest('[data-fix]'); if (!b) return;
      const l = lines[+b.dataset.fix], r = await resolveLine(l.src); if (!r) return;
      Object.assign(l, { product: r.product, isNew: r.isNew, sku: r.product.sku, name: r.product.name }); l.src = { ...l.src, check: false }; draw();
    });
    m.querySelector('#plines').addEventListener('click', async e => {
      const b = e.target.closest('[data-ed]'); if (!b) return;
      const l = lines[+b.dataset.ed]; if (!l.product) { toast('اكبس "اختار" أول', true); return; }
      const r = await purchaseLine(l.product, null, { per: l.per || '', qty: +(l.per ? l.qty / l.per : l.qty).toFixed(3), total: fmt(l.totalFils), set: l.set, link: l.link });
      if (r) { Object.assign(l, { qty: r.qty, totalFils: r.totalFils, per: r.per, name: r.name, set: r.set, link: r.link }); draw(); }
    });
    m.querySelector('#plines').addEventListener('click', async e => {
      const b = e.target.closest('[data-rm]'), l = b && lines[+b.dataset.rm]; if (!l) return;
      if (!(await askPin('حذف من المشتريات', `<b>${esc(l.name)}</b> × ${qtyFmt(l.qty)} = ${fmt(l.totalFils)}`, 'احذفه'))) return;
      await db.putMany([logEvent('draft_clear', { what: 'مشتريات', items: [`${l.name} × ${qtyFmt(l.qty)} = ${fmt(l.totalFils)}`] })]);
      lines.splice(lines.indexOf(l), 1); draw();
    });
    const addOld = async () => {
      const p = await pickProduct('شو اشتريت؟', { canAdd: true }); if (!p) return;
      push(await (p.add ? purchaseLine(null, /^\d{6,}$/.test(p.add) ? p.add : null, { name: /^\d{6,}$/.test(p.add) ? '' : p.add }) : purchaseLine(p)));
    };
    // A scanned code: the item it belongs to; or ask, because an item can exist and simply not have its barcode yet.
    const addCode = async code => {
      const p = byCode(code); if (p) { push(await purchaseLine(p)); return; }
      const how = await chooseModal(`الباركود ${code} مش مربوط بصنف`, [['old', 'الصنف موجود عندي'], ['new', 'صنف جديد']]);
      if (how === 'new') push(await purchaseLine(null, code));
      if (how !== 'old') return;
      const q = await pickProduct('أي صنف هاد؟'); if (!q) return;
      push(await purchaseLine(q, code));
    };
    back0._onScan = addCode;
    m.querySelector('#add-old').onclick = addOld;
    m.querySelector('#add-new').onclick = async () => push(await purchaseLine(null));
    m.querySelector('#add-cam').onclick = () => openScanner(addCode);
    m.querySelector('#add-cup')?.addEventListener('click', async () => push(await purchaseLine(await ensureCup(), null, seed())));
    m.querySelector('#add-sugar')?.addEventListener('click', async () => push(await purchaseLine(await ensureSugar(), null, seed())));
    m.querySelector('#add-bean')?.addEventListener('click', async () => { const b = newest(supplies().filter(isBean)); push(await (b ? purchaseLine(b) : purchaseLine(null, null, { name: 'قهوة عميد', supply: true }))); });
    m.querySelector('#psave').onclick = async () => {
      const warn = m.querySelector('p.warn');
      if (!lines.length) { warn.hidden = false; warn.textContent = 'زيد صنف واحد على الأقل'; return; }
      const open = lines.filter(l => !l.product).length;
      if (open) { warn.hidden = false; warn.textContent = `في ${open} صنف لسا مش معروف: اكبس "اختار" جنبه`; toast(warn.textContent, true); m.querySelector('#plines .btn-primary[data-fix]')?.scrollIntoView({ block: 'center' }); return; }
      const btn = m.querySelector('#psave'); if (btn.disabled) return; btn.disabled = true; btn.textContent = 'عم نحفظ…'; warn.hidden = true;
      const stop = t => { btn.disabled = false; btn.textContent = 'حفظ المشتريات'; warn.hidden = false; warn.textContent = t; toast(t, true); };
      let rec;
      try {
        // The list may have changed from another phone meanwhile: keep its newest prices and barcodes, and give new items free numbers.
        const fresh = new Map((await db.all('products')).map(p => [p.sku, p]));
        for (const p of new Set(lines.filter(l => l.isNew).map(l => l.product))) {
          const clash = p.barcode && byCode(p.barcode, [...fresh.values()]);
          if (clash) {
            const how = await chooseModal(`الباركود تبع "${p.name}" مربوط بـ "${clash.name}"`, [['same', `نفس الصنف: سجّلها على ${clash.name}`], ['new', 'صنف ثاني: احفظه بدون باركود']]);
            if (!how) { stop('اختار شو نعمل بالباركود، وبعدها اكبس حفظ'); return; }
            if (how === 'same') { S.unsaved = S.unsaved.filter(x => x !== p); for (const l of lines) if (l.product === p) Object.assign(l, { product: clash, sku: clash.sku, name: clash.name, isNew: false, set: undefined, link: undefined }); continue; }
            p.barcode = null;
          }
          if (fresh.has(p.sku)) p.sku = nextSku([...fresh.keys()]);
          fresh.set(p.sku, p);
        }
        for (const l of lines) l.sku = l.product.sku;
        const now = nowISO(), at = inv ? new Date(inv.at).toISOString() : now;
        rec = { id: recId, at, userId: S.user.id, userName: who(), shiftId: inv && paid() !== 'drawer' && dayOf(at) !== dayOf(now) ? null : S.shift?.id ?? null, ...(inv ? { invoiceNo: inv.noNumber ? null : inv.no, enteredAt: now } : {}),
          supplier: m.querySelector('#sup').value.trim() || null, paidFrom: paid(), note: m.querySelector('#pnote').value.trim() || null,
          lines: lines.map(l => ({ sku: l.sku, name: l.name, qty: l.qty, totalFils: l.totalFils, unitFils: Math.round(l.totalFils / l.qty) })),
          totalFils: lines.reduce((a, l) => a + l.totalFils, 0) };
        const ops = [{ store: 'purchases', value: rec }], sum = new Map();
        lines.forEach((l, i) => {
          const t = sum.get(l.sku) || { qty: 0, fils: 0, line: l }; t.qty += l.qty; t.fils += l.totalFils; t.per = l.per || t.per; sum.set(l.sku, t);
          ops.push({ store: 'stock_moves', value: { id: `${recId}-${i}`, at, sku: l.sku, qty: l.qty, kind: 'purchase', refId: rec.id, costFils: l.totalFils } });
        });
        // Stock follows the goods: (1) sales of an item nobody had ever counted or bought through the system left it below zero, so it
        // starts from zero when these goods arrive; (2) goods already inside a later count are not added a second time.
        const moves = await db.all('stock_moves');
        for (const [sku, t] of sum) {
          const mine = moves.filter(v => v.sku === sku), before = mine.filter(v => v.at < at), counted = mine.filter(v => v.reason === 'count' && v.at > at).sort((a, b) => a.at.localeCompare(b.at))[0];
          const bal = stockOf(before);
          if (counted) ops.push({ store: 'stock_moves', value: { id: `${recId}-late-${sku}`, at: counted.at, sku, qty: -t.qty, kind: 'purchase_late', refId: rec.id } });
          else if (bal < 0 && !before.some(v => v.reason === 'count' || (v.kind === 'purchase' && v.qty))) ops.push({ store: 'stock_moves', value: { id: `${recId}-zero-${sku}`, at: new Date(new Date(at) - 1).toISOString(), sku, qty: -bal, kind: 'opening', refId: rec.id } });
        }
        // Only cost, box size and the purchase date change on an item. An older invoice entered late does not replace a newer cost. The same item on two lines gets the average cost; a free gift keeps the old cost.
        for (const [sku, t] of sum) {
          const base = fresh.get(sku) || t.line.product;
          if (base.last_bought_at > at && base.cost_fils != null) continue;
          fresh.set(sku, { ...base, ...(t.fils > 0 && !(base.cost_fils != null && base.fs?.cost_fils > at) ? { cost_fils: Math.round(t.fils / t.qty) } : {}), ...(t.per ? { pack_size: t.per } : {}), last_bought_at: at, updatedAt: now });
        }
        // Name and selling price typed with the purchase: only what was changed there.
        for (const l of lines) if (l.set) {
          const b = fresh.get(l.sku), v = { ...b, ...l.set, updatedAt: now }; fresh.set(l.sku, v);
          if (!l.isNew) ops.push(logEvent('product_edit', { sku: l.sku, from: 'purchase', before: { name: b.name, price_fils: b.price_fils }, after: { name: v.name, price_fils: v.price_fils } }));
        }
        for (const l of lines) if (l.link && !byCode(l.link, [...fresh.values()])) {
          const p = fresh.get(l.sku); fresh.set(l.sku, withCode(p, l.link)); ops.push(logEvent('barcode_link', { sku: l.sku, barcode: l.link, extra: Boolean(p.barcode) }));
        }
        for (const sku of sum.keys()) ops.push({ store: 'products', value: fresh.get(sku) });
        ops.push(logEvent('purchase', { id: rec.id, supplier: rec.supplier, totalFils: rec.totalFils, paidFrom: rec.paidFrom, newSkus: [...new Set(lines.filter(l => l.isNew).map(l => l.sku))] }));
        for (const l of lines.filter((x, i) => x.isNew && lines.findIndex(y => y.sku === x.sku) === i)) ops.push(logEvent('product_add', { sku: l.sku, from: 'purchase', after: { name: fresh.get(l.sku).name, price_fils: fresh.get(l.sku).price_fils, barcode: fresh.get(l.sku).barcode } }));
        await db.putMany(ops);
      } catch (e) { stop(`ما انحفظت المشتريات. الأصناف ما راحت: اكبس حفظ كمان مرة (${errText(e)})`); return; }
      saved = true; keep(buyKey(), null); S.unsaved = [];
      const lv = await stockLevels(), skus = [...new Set(rec.lines.map(l => l.sku))];
      closeModal(back); toast(`انحفظت المشتريات ${fmt(rec.totalFils)}. المخزون هلأ: ${skus.slice(0, 3).map(s => `${rec.lines.find(l => l.sku === s).name} ${qtyFmt(+(lv.get(s)?.qty ?? 0).toFixed(3))}`).join('، ')}${skus.length > 3 ? `، و${skus.length - 3} غيرهم` : ''}`); // _onClose refreshes the screen
    };
    if (inv) { m.querySelector('#sup').value = inv.supplier || ''; m.querySelector('#pnote').value = inv.note || ''; }
    if (draft) { m.querySelector('#sup').value = draft.sup || ''; m.querySelector('#pnote').value = draft.note || ''; }
    draw();
  });
  back._onClose = async () => {
    if (!saved && lines.length) toast('الأصناف محفوظة كمسودة. افتح "شراء بضاعة" وبترجع');
    S.unsaved = []; await reload(); if (S.screen === 'pos') renderGrid(); after?.();
  };
}

// One bought item: an existing product, or a new one (for sale, or a coffee supply that is not sold).
// `was`: values to start from (editing a line, or moving from the new-item form to an item that exists).
function purchaseLine(p, barcode = null, was = null) {
  return new Promise(resolve => {
    let line = null, forSale = true, next = null, sure = '';
    const isNew = !p, isCup = p?.status === 'supply' && CUP_RE.test(p.name), sells = p && p.status !== 'supply' && !p.price_presets;
    const back = openModal(`<h2>${isNew ? 'صنف جديد' : esc(p.name)} ${closeBtn}</h2>
      <form id="lf">
        ${isNew ? `<label>الاسم</label><input name="name" value="${esc(was?.name)}" autocomplete="off" autofocus><div data-like></div>
          <div class="seg" id="ltype"><button type="button" data-s="1" aria-pressed="true">صنف للبيع</button><button type="button" data-s="0">مواد للقهوة (مش للبيع)</button></div>
          <label>التصنيف</label><select name="category">${catOptions('other')}</select>
          <div id="sell"><label>سعر البيع للحبة (اختياري)</label><input name="price" inputmode="decimal" class="num" value="${esc(was?.price)}" autocomplete="off"></div>
          <label>الباركود (اختياري)</label><div class="row"><input name="barcode" data-scan-target class="num" value="${esc(barcode)}" autocomplete="off"><button type="button" data-cam style="flex:none">📷</button></div>`
        : `${boss() ? `<div class="item" id="lastcost" style="text-align:center;margin-bottom:8px">${p.cost_fils != null ? `<small class="muted">آخر كلفة (${unitOf(p)})</small><div class="num" style="font-size:1.6rem;font-weight:800">${fmt(p.cost_fils)}</div>` : '<small class="muted">أول مرة بتسجّل تكلفته</small>'}<div class="muted" data-book style="font-size:.8rem"></div></div>` : ''}<p class="muted">${p.price_fils != null && p.status !== 'supply' ? `سعر البيع <span class="num">${fmt(p.price_fils)}</span>` : ''}${visible(p) || p.status === 'supply' ? '' : '<br><span class="warn">هالصنف موقوف، وما بيطلع بشاشة البيع</span>'}</p>
          <label>الاسم</label><input name="name" value="${esc(was?.set?.name ?? p.name)}" autocomplete="off">
          ${sells ? `<label>سعر البيع للحبة (اختياري)</label><input name="price" inputmode="decimal" class="num" value="${esc(was?.price ?? (was?.set?.price_fils ?? p.price_fils) != null ? was?.price ?? fmt(was?.set?.price_fils ?? p.price_fils) : '')}" autocomplete="off">` : ''}
          <label>${codesOf(p).length ? `الباركود 🔒 <span class="num">${esc(codesOf(p)[0])}</span> (باركود ثاني، اختياري)` : 'الباركود (اختياري)'}</label><div class="row"><input name="barcode" data-scan-target class="num" value="${esc(was?.link ?? (barcode && !hasCode(p, barcode) ? barcode : ''))}" autocomplete="off"><button type="button" data-cam style="flex:none">📷</button></div>`}
        <div class="row" id="perrow" ${isKiloItem(p) || isBean(p) ? 'hidden' : ''}><div><label>${isCup ? 'كم كاسة بالكيس أو الكرتونة' : 'بالعلبة/الكرتونة؟ كم حبة فيها'}</label><input name="per" inputmode="numeric" class="num" value="${isKiloItem(p) || isBean(p) ? '' : esc(was?.per ?? p?.pack_size ?? '')}" placeholder="فاضي = بالحبة" autocomplete="off"></div></div>
        <div class="seg" id="kq" ${isKiloItem(p) || isBean(p) ? '' : 'hidden'}><button type="button" data-kg="0.25">ربع كيلو</button><button type="button" data-kg="0.5">نص كيلو</button><button type="button" data-kg="1">كيلو</button><button type="button" data-kg="2">2 كيلو</button></div>
        <div class="row"><div><label id="qlbl">${isBean(p) ? 'كم كيس ربع' : isKiloItem(p) ? 'الوزن (كيلو)' : 'الكمية'}</label><input name="qty" inputmode="decimal" class="num" value="${esc(was?.qty)}" ${isNew ? '' : 'autofocus'} autocomplete="off"></div>
          <div><label>التكلفة كلها (دينار)</label><input name="total" inputmode="decimal" class="num" value="${esc(was?.total)}" autocomplete="off"></div></div>
        <p class="muted" id="unit" style="font-size:.85rem"></p>
        <p class="warn" hidden></p>
        <button class="btn-primary btn-big" style="margin-top:12px">${was?.qty && !isNew ? 'تم' : 'زيد'}</button></form>`, (m, b0) => {
      const f = m.querySelector('#lf');
      if (!isNew && boss()) costBook().then(b => { const r = b.get(p.sku), box = m.querySelector('[data-book]'); if (r && box && (r.buy || r.src)) box.innerHTML = costNote(r, { ...p, price_fils: null }); }).catch(() => {});
      if (isNew) {
        const like = () => { m.querySelector('[data-like]').innerHTML = likeHTML(f.elements.name.value); };
        f.elements.name.addEventListener('input', like); like();
        m.addEventListener('click', e => {
          const b = e.target.closest('[data-use]'); if (!b) return;
          next = S.products.find(x => x.sku === b.dataset.use); was = { qty: f.qty.value, total: f.total.value, ...(f.per.value ? { per: f.per.value } : {}), ...(next.price_fils == null && f.price.value.trim() ? { price: f.price.value } : {}) }; barcode = cleanCode(f.barcode.value) || null; closeModal(b0);
        });
      }
      const scan = code => { if (p && hasCode(p, code)) { toast('هالباركود محفوظ عليه من قبل'); return; } f.barcode.value = code; };
      b0._onScan = scan; m.querySelector('[data-cam]').onclick = () => openScanner(scan);
      m.querySelector('#ltype')?.addEventListener('click', e => {
        const b = e.target.closest('[data-s]'); if (!b) return;
        forSale = b.dataset.s === '1'; m.querySelectorAll('#ltype [data-s]').forEach(x => x.setAttribute('aria-pressed', x === b));
        m.querySelector('#sell').hidden = !forSale;
      });
      f.barcode?.addEventListener('keydown', e => { if (e.key === 'Enter') e.preventDefault(); });
      const byBag = () => isBean(p) || (isNew && !forSale && COFFEE_RE.test(f.elements.name.value) && !SUGAR_RE.test(f.elements.name.value) && !CUP_RE.test(f.elements.name.value));
      const byKilo = () => byBag() || isKiloItem(p) || (isNew && !forSale && SUGAR_RE.test(f.elements.name.value) && !CUP_RE.test(f.elements.name.value));
      const showUnit = () => {
        const q = parseQty(f.qty.value), t = parseJOD(f.total.value);
        const kilo = byKilo();
        m.querySelector('#perrow').hidden = kilo; const per = kilo ? null : parseQty(f.per.value);
        m.querySelector('#qlbl').textContent = per ? (isCup ? 'كم كيس أو كرتونة' : 'كم علبة') : byBag() ? 'كم كيس ربع' : kilo ? 'الوزن (كيلو)' : 'الكمية';
        m.querySelector('#kq').hidden = !kilo || !!per;
        f.qty.placeholder = byBag() ? 'مثلاً 6' : kilo ? '0.25 = ربع، أو 250غ' : '';
        if (byBag()) {
          const n = q && bagFor(q, f.qty.value), cups = n ? Math.round(n * BAG_KG * CUPS_PER_KG) : 0;
          m.querySelector('#unit').innerHTML = n ? `<b class="num">${qtyFmt(n)}</b> كيس ربع = ${qtyFmt(+(n * BAG_KG).toFixed(3))} كيلو${t ? ` · الكيس بـ <b class="num">${fmt(Math.round(t / n))}</b>` : ''} · بيطلع تقريباً <b class="num">${cups}</b> كاسة${t ? ` · بن الكاسة بـ <b class="num">${fmt(Math.round(t / cups))}</b>` : ''}` : 'اكتب عدد أكياس الربع. إذا بدك بالوزن اكتب 250غ';
          return;
        }
        if (kilo && q && !per) {
          m.querySelector('#unit').innerHTML = `${q < 1 ? `${Math.round(q * 1000)} غرام` : `${qtyFmt(+q.toFixed(3))} كيلو`}${t ? ` · الكيلو بـ <b class="num">${fmt(Math.round(t / q))}</b>` : ''}`;
          return;
        }
        m.querySelector('#unit').textContent = q && t ? (per ? `يعني ${qtyFmt(q * per)} حبة، الحبة بـ ${fmt(Math.round(t / (q * per)))} (العلبة ${fmt(Math.round(t / q))})` : `يعني ${kilo ? 'الكيلو' : 'الحبة'} بـ ${fmt(Math.round(t / q))}`) : '';
      };
      m.querySelector('#kq').addEventListener('click', e => { const b = e.target.closest('[data-kg]'); if (!b) return; f.qty.value = byBag() ? b.dataset.kg / BAG_KG : b.dataset.kg; showUnit(); f.total.focus(); });
      f.qty.addEventListener('input', showUnit); f.total.addEventListener('input', showUnit); f.per.addEventListener('input', showUnit); if (isNew) f.elements.name.addEventListener('input', showUnit); // f.name is the form's own name when there is no such field
      m.querySelector('#ltype')?.addEventListener('click', showUnit);
      f.addEventListener('submit', async e => {
        e.preventDefault();
        const warn = m.querySelector('p.warn'); const say = (t, x) => { warn.hidden = false; warn.innerHTML = esc(t) + (x ? `<br>${useBtn(x, `استعمل ${x.name}`)}` : ''); };
        if (!isKiloItem(p) && [f.qty.value, f.per.value].some(v => /^\s*[\d٠-٩]{1,3}[,،٬٫.][\d٠-٩]{3}\s*$/.test(v))) return say('اكتب العدد بدون فاصلة، مثلاً 1000');
        const per = byKilo() ? null : parseQty(f.per.value); if (!byKilo() && f.per.value.trim() && !per) return say('عدد الحبات بالعلبة لازم يكون رقم، مثلاً 24');
        const boxes = parseQty(f.qty.value); if (!boxes) return say(per ? 'اكتب كم علبة' : 'اكتب الكمية، مثلاً 10');
        const qty = byBag() ? bagFor(boxes, f.qty.value) : per ? boxes * per : boxes;
        if (byBag() && !Number.isInteger(qty)) return say('البن بينسجّل أكياس ربع كاملة، مثلاً 6');
        if (isNew && !forSale && CUP_RE.test(f.elements.name.value)) { const cup = await ensureCup(); next = cup; was = { qty: f.qty.value, total: f.total.value, per: f.per.value }; closeModal(b0); return; }
        const total = parseJOD(f.total.value); if (total === null) return say('اكتب المبلغ بالدينار، مثلاً 25.000');
        // Typing pieces where boxes are asked, or a wrong digit, spoils cost and stock: ask once when the numbers look odd.
        const unit = total / qty, sell = isNew ? (forSale ? parseJOD(f.price.value) : null) : !sells ? null : parseJOD(f.price.value) ?? p.price_fils, last = p?.cost_fils;
        const odd = total === 0 ? 'المبلغ صفر. إذا هدية من المورّد' : sell && unit >= sell ? `تكلفة الحبة ${fmt(Math.round(unit))} مش أقل من سعر البيع ${fmt(sell)}. تأكد من الكمية والمبلغ. إذا صح`
          : last > 0 && (unit > last * 1.6 || unit < last * 0.6) ? `تكلفة الحبة ${fmt(Math.round(unit))} بعيدة عن آخر مرة${boss() ? ` (${fmt(last)})` : ''}${per ? `، والكمية طلعت ${qtyFmt(qty)} حبة` : ''}. تأكد. إذا صح` : '';
        let product = p, link = null; const set = {};
        if (!isNew) {
          const name = f.elements.name.value.trim(); if (!name) return say('اكتب اسم الصنف');
          if (name !== p.name) { const twin = sameName(name); if (twin && twin.sku !== p.sku) return say(`في صنف ثاني اسمه ${twin.name}.`); set.name = name; }
          const v = sells ? f.price.value.trim() : '';
          if (v) { const price = parseJOD(v); if (price === null) return say('سعر البيع مش صحيح، مثلاً 0.350'); if (price !== p.price_fils) set.price_fils = price; if (p.status === 'review_variant_price') set.status = 'confirmed'; } // left empty: the saved price stays
          link = cleanCode(f.barcode.value) || null; if (link && hasCode(p, link)) link = null;
          const clash = link && byCode(link); if (clash) return say(`الباركود مربوط بـ ${clash.name}.`);
        }
        if (isNew) {
          const name = f.elements.name.value.trim(); if (!name) return say('اكتب اسم الصنف');
          const twin = sameName(name); if (twin) return say('هالاسم موجود عندك.', twin);
          let price = null;
          if (forSale) { price = parseJOD(f.price.value); if (price === null && f.price.value.trim()) return say('سعر البيع مش صحيح، مثلاً 0.350. أو اتركه فاضي'); }
          const code = cleanCode(f.barcode.value) || null;
          const clash = code && byCode(code);
          if (clash) return say(`الباركود مربوط بـ ${clash.name}.`, clash);
          const category = f.category.value;
          product = { sku: nextSku(), name, category, department: DEPT_OF(category), price_fils: price, barcode: code,
            status: forSale ? 'confirmed' : 'supply', units_per_pack: null, parent_sku: null, updatedAt: nowISO() };
        }
        const key = `${qty}|${total}`; if (odd && sure !== key) { sure = key; return say(`${odd} اكبس الزر كمان مرة`); }
        if (isNew) addUnsaved(product);
        line = { sku: product.sku, name: set.name ?? product.name, ...(Object.keys(set).length ? { set } : {}), ...(link ? { link } : {}), qty: +qty.toFixed(3), totalFils: total, product, isNew: isUnsaved(product), per };
        closeModal(b0);
      });
      if (was?.supply) m.querySelector('#ltype [data-s="0"]')?.click();
      showUnit();
    });
    back._onClose = () => resolve(next ? purchaseLine(next, barcode && !byCode(barcode) ? barcode : null, was) : line);
  });
}

/* ---------- stock (owner only): first count by hand, then sales and purchases move it ----------
   Stock of an item = the sum of its stock_moves (counts, purchases, sales, cancels). An item counts as
   "counted" once the owner has entered a number for it at least once. */
/* ---------- hot drinks: what each cup really costs ----------
   Every hot drink uses its own material (coffee, Nescafe, hot chocolate, herbs...) bought by the kilo or pack,
   plus sugar and one paper cup. Cost per cup = material price / cups per unit + sugar share + paper cup.
   "Cups per unit" starts as an estimate (coffee: 50 a kilo) and is checked against reality every time
   the material is counted: cups sold up to that count / units actually used. */
const CUPS_PER_KG = 50; // Radwan confirmed 2026-12-20: about 50 cups come out of each kilo
const COFFEE_RE = /قهو|(^|\s)بن(\s|$)|coffee/i;
const CUP_RE = /كاس|cup/i;
const SUGAR_RE = /سكر|sugar/i;
const supplies = () => S.products.filter(p => p.status === 'supply');
const newest = list => list.sort((a, b) => (b.last_bought_at || '').localeCompare(a.last_bought_at || ''))[0] || null;
const CUP_SKU = 'HF-CUP'; // the same on every phone, so two phones can never make two of it
async function ensureSugar() {
  await reload();
  if (!sugarItem()) { await db.putMany([{ store: 'products', value: { sku: 'HF-SUGAR', name: 'سكر', category: 'other', department: 'goods', price_fils: null, barcode: null, status: 'supply', by_weight: true, units_per_pack: null, parent_sku: null, updatedAt: nowISO() } }, logEvent('product_add', { sku: 'HF-SUGAR', before: null, after: { name: 'سكر' } })]); await reload(); }
  return sugarItem();
}
async function ensureCup() {
  await reload();
  if (!cupItem()) { await db.putMany([{ store: 'products', value: { sku: CUP_SKU, name: 'كاسات كرتون', category: 'other', department: 'goods', price_fils: null, barcode: null, status: 'supply', units_per_pack: null, parent_sku: null, updatedAt: nowISO() } }, logEvent('product_add', { sku: CUP_SKU, before: null, after: { name: 'كاسات كرتون' } })]); await reload(); }
  return cupItem();
}
const cupItem = () => supplies().find(p => p.sku === CUP_SKU) || newest(supplies().filter(p => CUP_RE.test(p.name)));
const sugarItem = () => newest(supplies().filter(p => SUGAR_RE.test(p.name) && !CUP_RE.test(p.name)));
const isBean = p => p?.status === 'supply' && COFFEE_RE.test(p.name) && !CUP_RE.test(p.name) && !SUGAR_RE.test(p.name);
const BAG_KG = 0.25; // coffee is bought and counted in closed quarter-kilo bags; the open bag is a buffer and is never counted
const near = (p, d) => (d != null && isBean(p) && Math.abs(d) < 1 ? 0 : d); // less than one bag = the open one
const bagFor = (n, raw) => (Number.isInteger(n) && !/[غجg]/i.test(raw) ? n : +(n / BAG_KG).toFixed(3)); // a whole number is bags; "1.5" is kilos and "1000 g" is grams
const isKiloItem = p => !!p?.by_weight || (p?.status === 'supply' && SUGAR_RE.test(p.name) && !CUP_RE.test(p.name));
const isHotDrink = p => p && p.status !== 'supply' && p.category === 'hot';
const HOT = () => SHOP.hot || {};
function defaultMat(p) {
  if (/قهوة/.test(p.name)) return newest(supplies().filter(isBean));
  const words = p.name.split(/\s+/).filter(w => w.length >= 3);
  return newest(supplies().filter(x => !CUP_RE.test(x.name) && !SUGAR_RE.test(x.name) && !isBean(x) && words.some(w => x.name.includes(w))));
}
const MIX_RE = /هوت|شوكل|شوكول|hot ?choc/i, SWEET_RE = /نسكاف|nesc/i; // SWEET: the sachet has its own sugar
const isMix = p => isHotDrink(p) && !/قهوة/.test(p.name) && (p.drink ? p.drink === 'mix' : MIX_RE.test(p.name) && p.cost_fils == null && !HOT().recipes?.[p.sku]?.mat);
function recipeOf(p) {
  const r = HOT().recipes?.[p.sku] || {};
  const mat = r.mat !== undefined ? (S.products.find(x => x.sku === r.mat) ?? null) : isMix(p) ? null : defaultMat(p);
  const coffee = /قهوة/.test(p.name);
  const said = r.per ?? (coffee ? (SHOP.coffee?.cupsPerKg || CUPS_PER_KG) : mat?.cost_fils != null && !isKiloItem(mat) && mat.cost_fils < p.price_fils ? 1 : null); // a material cheaper than the cup is one sachet; // for coffee: cups in a kilo
  return { mat, said, per: said && isBean(mat) ? said * BAG_KG : said };
}
const cupFils = () => S.cupFils ?? HOT().cupFils ?? SHOP.coffee?.cupFils ?? cupItem()?.cost_fils ?? null;
const sugarPer = () => HOT().sugarPer ?? (sugarItem() ? 100 : null); // about 10 g a cup until the shop writes its own number
function sugarFils() { const s = sugarItem(); return s?.cost_fils != null && sugarPer() ? Math.round(s.cost_fils / sugarPer()) : null; }
// {matFils, cup, sugar, total}; total is null while the drink's own material cost is unknown.
function drinkCost(p) {
  if (isMix(p)) return { matFils: null, cup: null, sugar: null, total: null, mix: true };
  const { mat, per } = recipeOf(p);
  const matFils = mat?.cost_fils != null && per ? Math.round(mat.cost_fils / per) : !/قهوة/.test(p.name) ? p.cost_fils ?? null : null; // no bought sachets linked: the sachet's cost typed on the drink
  const cup = cupFils(), sugar = SWEET_RE.test(p.name) ? null : sugarFils();
  return { matFils, cup, sugar, total: matFils == null ? null : Math.round(matFils + (cup ?? 0) + (sugar ?? 0)) };
}
// Old days were kept as daily totals per section, without items. Their cost is estimated from the
// margin of today's items in that section (cost / price of every item with both); unknown until costs are entered.
function legacyCost(l) {
  const tob = l.department === 'tobacco';
  let c = 0, pr = 0;
  for (const p of S.products) {
    if (p.status === 'supply' || p.price_fils == null || (DEPT_OF(p.category) === 'tobacco') !== tob) continue;
    const k = isHotDrink(p) ? drinkCost(p).total : p.cost_fils;
    if (k != null) { c += k; pr += p.price_fils; }
  }
  return pr ? Math.round(l.qty * l.unitFils * c / pr) : null;
}

// What one sold or gifted line costs and which materials it uses up.
function lineCost(l) {
  const p = S.products.find(x => x.sku === l.sku);
  if (!isHotDrink(p)) return { costFils: p?.cost_fils != null ? Math.round(p.cost_fils * perLine(l)) : null };
  const { mat, per } = recipeOf(p), uses = [];
  if (mat && per) uses.push({ sku: mat.sku, qty: +(l.qty / per).toFixed(4) });
  const sg = !isMix(p) && !SWEET_RE.test(p.name) && sugarItem(); if (sg && sugarPer()) uses.push({ sku: sg.sku, qty: +(l.qty / sugarPer()).toFixed(4) });
  const cp = cupItem(); if (cp) uses.push({ sku: cp.sku, qty: l.qty });
  return { costFils: drinkCost(p).total, uses };
}

// What is on the shelf = the last count + whatever moved after it. So two phones counting the same item, or a sale
// that reaches us late, cannot change a number somebody counted by hand.
const lastCount = moves => moves.reduce((a, m) => (m.reason === 'count' && m.counted != null && (!a || m.at > a.at || (m.at === a.at && m.id > a.id)) ? m : a), null);
function stockOf(moves) {
  const c = lastCount(moves);
  return +moves.reduce((a, m) => a + (!c || m.at > c.at ? m.qty : 0), c ? c.counted : 0).toFixed(3);
}
async function stockLevels() {
  const lv = new Map(), by = new Map();
  for (const m of await db.all('stock_moves')) { if (by.has(m.sku)) by.get(m.sku).push(m); else by.set(m.sku, [m]); }
  for (const [sku, moves] of by) for (const m of moves) {
    const r = lv.get(sku) || { qty: stockOf(moves), counted: false, known: false, lastCountAt: null };
    if (m.reason === 'count') { r.counted = true; if (!r.lastCountAt || m.at > r.lastCountAt) r.lastCountAt = m.at; }
    if (r.counted || (m.kind === 'purchase' && m.qty) || (m.kind === 'opened' && m.qty > 0)) r.known = true; // a number to rely on: a count, or a purchase entered in the system
    lv.set(sku, r);
  }
  return lv;
}
const unitOf = p => (isBean(p) ? 'كيس ربع' : isKiloItem(p) ? 'كيلو' : isLoose(p) ? 'سيجارة' : 'حبة');
// Where each expected number comes from: the last count, then what came in and what went out after it.
// off = what the counts of the last 24 hours corrected (null when it was the item's very first number).
async function stockFlow() {
  const by = new Map(), out = new Map(), day = new Date(Date.now() - 864e5).toISOString();
  for (const m of await db.all('stock_moves')) { if (by.has(m.sku)) by.get(m.sku).push(m); else by.set(m.sku, [m]); }
  for (const [sku, moves] of by) {
    const last = lastCount(moves), x = { last, in: 0, out: 0, fresh: !!last && last.at > day, off: null }; let known = false;
    for (const m of moves.sort((a, b) => a.at.localeCompare(b.at))) {
      if (m.reason === 'count') { if (known && m.at > day) x.off = +((x.off ?? 0) + m.qty).toFixed(3); known = true; continue; }
      if ((m.kind === 'purchase' && m.qty) || (m.kind === 'opened' && m.qty > 0)) known = true;
      if (last && m.at <= last.at) continue;
      if (m.kind === 'purchase' || m.kind === 'opened' && m.qty > 0) x.in += m.qty; else x.out -= m.qty; // a cancelled sale gives back what went out
    }
    x.in = +x.in.toFixed(3); x.out = +x.out.toFixed(3); out.set(sku, x);
  }
  return out;
}
const LOW_STOCK = 3;
// A cost can be typed per piece (0.200) or per box: "4.800/24" = a box of 24 for 4.800.
function parseCost(v) {
  const t = String(v ?? '').trim().replace(/[٠-٩]/g, d => '٠١٢٣٤٥٦٧٨٩'.indexOf(d)).replace(/[÷\\]/g, '/');
  if (!t.includes('/')) return parseJOD(t);
  const [a, b] = t.split('/'); const box = parseJOD(a), n = parseQty(b);
  return box != null && n ? Math.round(box / n) : null;
}

function parseCount(v) {
  let s = String(v ?? '').trim().replace(/[٠-٩]/g, d => '٠١٢٣٤٥٦٧٨٩'.indexOf(d)).replace(/[٫,،]/g, '.');
  const g = s.match(GRAMS_RE); if (g) s = String(+g[1] / 1000);
  if (s === '') return undefined;
  const n = Number(s);
  return Number.isFinite(n) && n >= 0 ? n : null;
}

// The same goods entered as two items ("Lays" and "ليز"): one stays, with its barcode, name and price untouched. The other is
// stopped (not deleted), its stock moves over, and the person says how many there really are. Old sales stay as they were.
// What the joined item knows and the one that stays does not: its barcodes and its cost. Nothing on the one that stays is replaced.
const carry = (a, b) => { let v = { ...b }; for (const c of codesOf(a)) v = withCode(v, c); if (v.cost_fils == null && a.cost_fils != null && !isHotDrink(a)) { v.cost_fils = a.cost_fils; if (a.last_bought_at) v.last_bought_at = a.last_bought_at; } return v; };
async function joinItems(fromSku, toSku, typed = []) {
  await reload();
  const a = S.products.find(p => p.sku === fromSku), b = S.products.find(p => p.sku === toSku), lv = await stockLevels();
  if (!a || !b || a === b) return false;
  const kid = S.products.find(p => p.open_from === a.sku);
  if (isLoose(a) || isLoose(b) || a.status === 'supply' || b.status === 'supply' || !visible(b) || (kid && (lv.get(kid.sku)?.qty || 0) !== 0)) { toast('هالصنفين ما بينفع ندمجهم من هون (فرط أو مواد أو موقوف)', true); return false; }
  const known = sku => (lv.get(sku)?.known ? qtyFmt(lv.get(sku).qty) : 'مش مسجّل'), said = typed.filter(t => t?.trim());
  const v = await promptModal({ title: `دمج: بيضل "${b.name}"`, okText: 'ادمجهم',
    label: `"${a.name}" بيتوقف، و"${b.name}" بيضل بنفس الاسم والباركود والسعر (${b.price_fils != null ? fmt(b.price_fils) : 'بدون سعر'}). بالنظام: ${known(a.sku)} و ${known(b.sku)}${said.length ? `. اللي كتبته: ${said.join(' و ')}` : ''}. كم حبة عندك منه هلأ بالمجموع؟`, value: said.length === 1 ? said[0] : '' });
  if (v === null) return false;
  const n = parseCount(v); if (n == null) { toast('اكتب عدد صحيح', true); return false; }
  if (!(await askPin('دمج صنفين', `<b>${esc(a.name)}</b> رح يتوقف، وعدده بيصير على <b>${esc(b.name)}</b> = ${qtyFmt(n)}`, 'ادمجهم'))) return false;
  const at = nowISO(), later = new Date(Date.parse(at) + 1).toISOString(), id = uuid(), qa = lv.get(a.sku)?.qty || 0, both = lv.get(a.sku)?.known && lv.get(b.sku)?.known;
  const who_ = { shiftId: S.shift?.id ?? null, userId: S.user.id, userName: who() }, mv = (part, sku, qty) => ({ store: 'stock_moves', value: { id: `${id}-${part}`, at, sku, qty, kind: 'merged', refId: id, ...who_ } });
  const was = (lv.get(b.sku)?.qty || 0) + (both ? qa : 0);
  await db.putMany([
    { store: 'products', value: { ...a, status: 'inactive', merged_into: b.sku, updatedAt: at } },
    { store: 'products', value: { ...carry(a, b), updatedAt: at } },
    ...(kid ? [{ store: 'products', value: { ...kid, status: 'inactive', updatedAt: at } }] : []),
    ...(qa ? [mv('a', a.sku, -qa)] : []), ...(qa && both ? [mv('b', b.sku, qa)] : []),
    { store: 'stock_moves', value: { id: `${id}-n`, at: later, sku: b.sku, qty: +(n - was).toFixed(3), reason: 'count', counted: n, ...who_ } },
    logEvent('item_join', { sku: a.sku, name: a.name, into: b.sku, intoName: b.name, counted: n }),
  ]);
  await reload(); toast(`اندمجوا: ${b.name} = ${qtyFmt(n)}`); return true;
}

function adminStock(body, focus, match = false) {
  let sect = '', filter = 'all', lv = new Map(), pendingCode = null, flow = new Map();
  const load = async () => { lv = await stockLevels(); if (match) flow = await stockFlow(); };
  const COUNT = `hufhuf-count-${S.user.id}`, draft = kept(COUNT);
  const counts = new Map(draft?.counts || []);  // sku -> { text, at }: the count typed and when it was typed
  const edits = new Map(draft?.edits || []);    // sku -> { barcode?, more?, price?, cost? } typed text
  const label = () => { const b = body.querySelector('#ssave'), n = new Set([...counts.keys(), ...edits.keys()]).size; if (b && !b.disabled) b.textContent = n ? `حفظ التعديلات (${n})` : 'حفظ التعديلات'; };
  const stash = () => { keep(COUNT, counts.size || edits.size ? { counts: [...counts], edits: [...edits] } : null); label(); };
  const open = new Set();    // rows with details shown
  body.innerHTML = `${match ? `<p class="muted">كل الموجودات: دخان، بضاعة، مشروبات، بن، وكاسات كرتون. المفروض = آخر عدّ + اللي دخل − اللي طلع. اكتب الموجود، والفرق بيطلع لحاله. كل مشروب ساخن بيخصم كاسة كرتون وحدة.</p>
    <div id="mbase"></div><div id="mcup"></div><div id="msum"></div>` : ''}<p class="muted" ${match ? 'hidden' : ''}>لكل صنف: المفروض حسب النظام، واكتب العدد الحقيقي. الفرق بيطلع لحاله. بالآخر اكبس حفظ. ▾ للباركود والسعر.</p>
    <div class="row"><select id="ssec" aria-label="القسم"></select><button id="sx" style="flex:none">📤 إكسل</button></div>
    <div class="row"><input id="sq" type="search" placeholder="ابحث" value="${esc(focus)}" autocomplete="off"><button id="sscan" style="flex:none" aria-label="امسح باركود">📷</button></div>
    <div class="seg" id="sf" style="margin-top:8px"><button data-f="all" aria-pressed="true">الكل</button><button data-f="new">ما انعدّ لسا</button><button data-f="info">ناقصه باركود أو سعر</button><button data-f="low">خلص أو قرب</button>${boss() ? '<button data-f="nocost">بدون كلفة</button>' : ''}${match ? '<button data-f="todo">ضل نعدّه</button><button data-f="diff">فروقات بس</button>' : ''}</div>
    ${counts.size || edits.size ? '<p class="alert" id="sdraft">رجّعنا الجرد اللي ما انحفظ. كمّل واكبس حفظ، أو <button class="btn-ghost" id="sclear">امسحه</button></p>' : ''}
    <p class="alert" id="spend" hidden></p>
    <div id="slist" class="list"></div>
    <div class="warn" id="sbad" hidden></div>
    <button class="btn-primary btn-big" id="ssave" style="position:sticky;bottom:0">حفظ التعديلات</button>`;
  const val = (sku, field, orig) => edits.get(sku)?.[field] ?? orig;
  const hasBarcode = p => Boolean(p.barcode || String(val(p.sku, 'barcode', '')).trim());
  const countable = canCount;
  body.querySelector('#ssec').innerHTML = '<option value="">كل الأقسام</option>' + countSections().map(g => `<option value="${g.id}">${esc(g.name)}</option>`).join('');
  const gap = sku => { const n = parseCount(counts.get(sku)?.text), r = lv.get(sku); return n == null || !r?.known ? '' : diffQty(near(bySkuNow(sku), +(n - r.qty).toFixed(3))); };
  const bySkuNow = sku => S.products.find(x => x.sku === sku);
  const diffQty = d => (d === 0 ? '✓' : `<span class="${tone(d)}">${d > 0 ? '+' : ''}${qtyFmt(d)}</span>`);
  const hasPrice = p => p.status === 'supply' || String(val(p.sku, 'price', p.price_fils != null ? '1' : '')).trim() !== '';
  const gapNum = sku => { const n = parseCount(counts.get(sku)?.text), r = lv.get(sku); return n == null || !r?.known ? null : near(bySkuNow(sku), +(n - r.qty).toFixed(3)); };
  const offBy = sku => gapNum(sku) ?? near(bySkuNow(sku), flow.get(sku)?.off ?? null); // typed now, else what the last day's count found
  const doneNow = sku => parseCount(counts.get(sku)?.text) != null || !!flow.get(sku)?.fresh;
  const flowLine = p => {
    const f0 = flow.get(p.sku); if (!f0) return ''; const x = { ...f0, off: near(p, f0.off) };
    const u = unitOf(p), parts = [x.last ? `آخر عدّ <span class="num">${qtyFmt(x.last.counted)}</span> (${dtm(x.last.at)})` : 'ما انعدّ لسا', x.in && `دخل <span class="num">${qtyFmt(x.in)}</span>`, x.out && `طلع <span class="num">${qtyFmt(x.out)}</span>`];
    const res = !x.fresh ? '' : x.off == null ? ' · أول عدّ' : x.off === 0 ? ' · ✓ مطابق' : ` · <b class="${tone(x.off)}">${x.off > 0 ? 'زيادة' : 'نقص'} ${qtyFmt(Math.abs(x.off))} ${u}</b>`;
    return `<div class="muted" style="font-size:.78rem;padding:0 4px">${parts.filter(Boolean).join(' · ')}${res}</div>`;
  };
  const summary = () => {
    if (!match) return;
    const all = S.products.filter(countable), done = all.filter(p => doneNow(p.sku)), off = done.map(p => [p, offBy(p.sku)]).filter(([, d]) => d);
    const val = s => off.filter(([, d]) => Math.sign(d) === s).reduce((a, [p, d]) => a + Math.abs(d) * (p.cost_fils ?? p.price_fils ?? 0), 0);
    const n = s => off.filter(([, d]) => Math.sign(d) === s).length;
    body.querySelector('#msum').innerHTML = `<div class="item"><b>انعدّ ${done.length} من ${all.length}</b> <span class="muted">(آخر 24 ساعة)</span><br>مطابق ${done.filter(p => offBy(p.sku) === 0).length} · <span class="down">نقص ${n(-1)}${boss() && n(-1) ? ` (${fmt(Math.round(val(-1)))})` : ''}</span> · <span class="up">زيادة ${n(1)}${boss() && n(1) ? ` (${fmt(Math.round(val(1)))})` : ''}</span>${done.length - done.filter(p => offBy(p.sku) != null).length ? ` · أول عدّ ${done.length - done.filter(p => offBy(p.sku) != null).length}` : ''}</div>`;
    body.querySelector('#mcup').innerHTML = cupItem() ? '' : '<p class="alert">كاسات الكرتون مش مضافة بالمخزون، عشان هيك ما بتنخصم. <button type="button" class="btn-primary" id="mkcup">ضيف كاسات الكرتون</button></p>';
  };
  const draw = () => {
    summary();
    const q = body.querySelector('#sq').value.trim().toLowerCase();
    let list = S.products.filter(countable);
    if (q) list = findItems(list, q, p => p.name, p => hasCode(p, q));
    if (sect && !q) list = countSections(list).find(g => g.id === sect)?.items || [];
    if (filter === 'new') list = list.filter(p => !lv.get(p.sku)?.counted);
    if (filter === 'info') list = list.filter(p => !hasBarcode(p) || !hasPrice(p));
    if (filter === 'low') list = list.filter(p => lv.get(p.sku)?.known && lv.get(p.sku).qty <= LOW_STOCK);
    if (filter === 'nocost') list = list.filter(p => p.cost_fils == null);
    if (filter === 'todo') list = list.filter(p => !doneNow(p.sku));
    if (filter === 'diff') list = list.filter(p => offBy(p.sku));
    const pend = body.querySelector('#spend');
    pend.hidden = !pendingCode;
    if (pendingCode) pend.innerHTML = `باركود <b class="num">${esc(pendingCode)}</b> مش مربوط. اكبس "اربطه هون" عند الصنف تبعه. <button class="btn-ghost" id="spx">إلغاء</button>`;
    body.querySelector('#slist').innerHTML = `<p class="muted">${list.length} صنف${counts.size ? ` · انكتب ${counts.size}` : ''}</p>` + (q ? [{ items: list }] : countSections(list)).map(g => (g.name ? `<h3 style="margin:10px 0 0">${esc(g.name)} <span class="muted">(${g.items.length})</span></h3>` : '') + g.items.map(p => {
      const r = lv.get(p.sku), isOpen = open.has(p.sku);
      const now = r?.known ? `<b class="num ${r.qty <= LOW_STOCK ? 'down' : ''}">${qtyFmt(+r.qty.toFixed(3))}</b>${r.counted ? '' : ' (من المشتريات)'}` : 'مش مسجّل';
      const tags = [!hasBarcode(p) && 'بدون باركود', !hasPrice(p) && 'بدون سعر', p.status === 'supply' && 'مواد'].filter(Boolean);
      return `<div class="item" data-row="${p.sku}">
        <div class="row" style="align-items:center">
          <button type="button" class="btn-ghost" data-open="${p.sku}" style="flex:1;text-align:start;padding:4px">
            <b>${esc(p.name)}</b> ${isOpen ? '▴' : '▾'}${tags.map(t => ` <span class="badge">${t}</span>`).join('')}
            <div class="muted" style="font-size:.8rem">المفروض: ${now}${match && r?.known ? ` ${unitOf(p)}` : ''}${codesOf(p).length ? ` · <span class="num">${esc(codesOf(p)[0])}</span>` : ''}${p.price_fils != null && p.status !== 'supply' ? ` · بيع ${fmt(p.price_fils)}` : ''}${boss() ? (p.cost_fils != null ? ` · كلفة ${fmt(p.cost_fils)}` : ' · <span class="down">بدون كلفة</span>') : ''}${isBean(p) ? '<br>عدّ الأكياس المسكّرة بس. المفتوح ما بينعدّ' : ''}</div></button>
          ${pendingCode ? `<button type="button" class="${hasBarcode(p) ? '' : 'btn-primary'}" data-link="${p.sku}" style="flex:none">${hasBarcode(p) ? 'باركود ثاني' : 'اربطه هون'}</button>` : ''}
          <input data-count="${p.sku}" inputmode="decimal" class="num" placeholder="العدد" value="${esc(counts.get(p.sku)?.text)}" style="max-width:80px" autocomplete="off"><span class="num" data-gap="${p.sku}" style="flex:none;min-width:34px;text-align:center">${gap(p.sku)}</span>
        </div>${match ? flowLine(p) : ''}
        ${isOpen ? `<div class="sdet">
          <label>الباركود</label><div class="row">${p.barcode ? `<b class="num" style="flex:1;align-self:center">🔒 ${esc(p.barcode)}</b>` : `<input data-f="barcode" data-sku="${p.sku}" data-scan-target class="num" value="${esc(val(p.sku, 'barcode', ''))}" autocomplete="off">`}<button type="button" data-cam="${p.sku}" style="flex:none">📷</button></div>
          ${[...(p.more_barcodes || []), ...(edits.get(p.sku)?.more || [])].length ? `<p class="muted" style="font-size:.8rem">باركود ثاني: <span class="num">${[...(p.more_barcodes || []), ...(edits.get(p.sku)?.more || [])].map(esc).join('، ')}</span></p>` : ''}
          <div class="row">
            ${p.status === 'supply' ? '' : `<div><label>سعر البيع</label><input data-f="price" data-sku="${p.sku}" inputmode="decimal" class="num" value="${esc(val(p.sku, 'price', p.price_fils != null ? fmt(p.price_fils) : ''))}" autocomplete="off"></div>`}
            <div ${!boss() && p.cost_fils != null ? 'hidden' : ''}><label>التكلفة للحبة (اختياري)</label><input data-f="cost" data-sku="${p.sku}" inputmode="decimal" class="num" value="${esc(val(p.sku, 'cost', boss() && p.cost_fils != null ? fmt(p.cost_fils) : ''))}" placeholder="0.200 أو علبة 4.800/24" autocomplete="off"></div>
          </div></div>` : ''}
      </div>`;
    }).join('')).join('');
  };
  const setEdit = (sku, field, v) => { edits.set(sku, { ...(edits.get(sku) || {}), [field]: v }); stash(); };
  const list = body.querySelector('#slist');
  list.addEventListener('input', e => {
    const c = e.target.closest('[data-count]'); if (c) { if (c.value.trim()) counts.set(c.dataset.count, { text: c.value, at: nowISO() }); else counts.delete(c.dataset.count); stash(); body.querySelector(`[data-gap="${c.dataset.count}"]`).innerHTML = gap(c.dataset.count); summary(); }
    const f = e.target.closest('[data-f][data-sku]'); if (f) setEdit(f.dataset.sku, f.dataset.f, f.value);
  });
  list.addEventListener('keydown', e => { if (e.key === 'Enter' && e.target.dataset?.f === 'barcode') e.preventDefault(); });
  list.addEventListener('click', e => {
    const o = e.target.closest('[data-open]');
    if (o) { const s = o.dataset.open; open.has(s) ? open.delete(s) : open.add(s); draw(); return; }
    const cam = e.target.closest('[data-cam]');
    if (cam) {
      openScanner(code => {
        const p = S.products.find(x => x.sku === cam.dataset.cam);
        if (hasCode(p, code)) { toast('هالباركود مربوط فيه من قبل'); return; }
        if (hasBarcode(p)) { setEdit(p.sku, 'more', [...(edits.get(p.sku)?.more || []), code]); toast('انزاد كباركود ثاني، والأول ضل مثل ما هو'); } else setEdit(p.sku, 'barcode', code);
        draw();
      });
      return;
    }
    const ln = e.target.closest('[data-link]');
    if (ln) { const p = S.products.find(x => x.sku === ln.dataset.link); if (hasBarcode(p)) setEdit(p.sku, 'more', [...(edits.get(p.sku)?.more || []), pendingCode]); else setEdit(p.sku, 'barcode', pendingCode); open.add(ln.dataset.link); pendingCode = null; body.querySelector('#sq').value = ''; draw(); toast('انربط، ما تنسى تكبس حفظ'); }
  });
  body.querySelector('#spend').addEventListener('click', e => { if (e.target.id === 'spx') { pendingCode = null; draw(); } });
  // Scan (camera or a barcode reader): jump to the item that has this barcode, or pick the item to link it to.
  const showAll = q => { filter = 'all'; sect = ''; body.querySelector('#ssec').value = ''; body.querySelectorAll('#sf [data-f]').forEach(x => x.setAttribute('aria-pressed', x.dataset.f === 'all')); body.querySelector('#sq').value = q; };
  const scan = code => {
    const typed = [...edits].find(([, e]) => [e.barcode, ...(e.more || [])].some(c => c && codeKey(c) === codeKey(code)))?.[0];
    const p = typed ? S.products.find(x => x.sku === typed) : byCode(code);
    if (p && !countable(p)) { toast(`${p.name}: ${isHotDrink(p) ? 'بينعدّ من مادته (البن أو العلبة) مش لحاله' : p.price_presets ? 'سعره متغيّر وما بينعدّ هون' : 'موقوف. رجّعه من "الأصناف والأسعار"'}`, true); return; }
    if (p) { pendingCode = null; showAll(p.name); open.add(p.sku); draw(); body.querySelector(`[data-count="${p.sku}"]`)?.focus(); return; }
    pendingCode = code; showAll(''); draw(); toast('ابحث عن الصنف واكبس "اربطه هون"');
  };
  const box = body.closest('.modal-back'); if (box) box._onScan = scan;
  body.querySelector('#ssec').onchange = e => { sect = e.target.value; body.querySelector('#sq').value = ''; draw(); };
  body.querySelector('#sx').onclick = () => exportCount(counts);
  const drawBase = async () => {
    const box = body.querySelector('#mbase'); if (!box) return;
    const b = (await db.all('events')).filter(e => e.type === 'baseline').sort((x, y) => y.at.localeCompare(x.at))[0];
    box.innerHTML = `<div class="item">${b ? `📌 نقطة البداية: <b>${dtm(b.data.at)}</b> · ${b.data.counted} صنف${boss() ? ` · بالكلفة <b class="num">${fmt(b.data.costFils)}</b>` : ''}` : '📌 لسا ما في نقطة بداية'}
      <div class="muted" style="font-size:.85rem">1) نزّل 📤 إكسل  2) عبّوا الأصفر  3) المالك بيرفع الملف</div>${boss() ? '<button type="button" class="btn-primary" id="mbup" style="width:100%;margin-top:6px">📥 ارفع الجرد وثبّته كنقطة بداية</button>' : ''}</div>`;
    box.querySelector('#mbup')?.addEventListener('click', () => openBaseline(async () => { await load(); draw(); drawBase(); }));
  };
  drawBase();
  body.querySelector('#mcup')?.addEventListener('click', async e => {
    if (e.target.id !== 'mkcup') return; e.target.disabled = true;
    await ensureCup(); await load(); showAll('كاسات كرتون'); draw(); toast('انضافت. عدّ الكاسات الموجودة واكتب العدد');
  });
  body.querySelector('#sscan').onclick = () => openScanner(scan);
  body.querySelector('#sclear')?.addEventListener('click', async () => {
    if (!(await askPin('امسح الجرد', 'بدك تمسح الجرد اللي ما انحفظ؟', 'امسح'))) return;
    await db.putMany([logEvent('draft_clear', { what: 'جرد', items: [...counts].map(([sku, c]) => `${nameOf(sku)} = ${c.text}`) })]);
    counts.clear(); edits.clear(); stash(); body.querySelector('#sdraft').remove(); draw();
  });
  body.querySelector('#sq').addEventListener('input', draw);
  body.querySelector('#sf').addEventListener('click', e => {
    const b = e.target.closest('[data-f]'); if (!b) return;
    filter = b.dataset.f; body.querySelectorAll('#sf [data-f]').forEach(x => x.setAttribute('aria-pressed', x === b)); draw();
  });
  let clashes = []; // [{ sku, code, owner }]: items held back because their barcode is on another item
  const nameOf = sku => S.products.find(x => x.sku === sku)?.name ?? sku;
  const facts = sku => { const p = S.products.find(x => x.sku === sku), r = lv.get(sku); return `<b>${esc(p?.name)}</b> <span class="muted">(بيع ${p?.price_fils != null ? fmt(p.price_fils) : '—'} · مخزون ${r?.known ? qtyFmt(r.qty) : 'مش مسجّل'})</span>`; };
  const showHeld = (bad, saved) => {
    const box = body.querySelector('#sbad'); box.hidden = !bad.length && !clashes.length; if (box.hidden) return;
    box.innerHTML = `<p>${saved ? 'الباقي انحفظ ✓. ' : ''}ضل هدول، واللي كتبته فيهم موجود ما راح:</p>${bad.map(b => `<p>${esc(b)}</p>`).join('')}${clashes.map((c, i) => `<div class="item" style="color:var(--ink,#2b1d14)">
      <p style="margin:0 0 6px">الباركود <b class="num">${esc(c.code)}</b> مربوط من قبل:</p>
      <p style="margin:0">اللي عدّيته: ${facts(c.sku)}</p><p style="margin:0 0 8px">الباركود عند: ${facts(c.owner)}</p>
      <div class="row"><button type="button" class="btn-primary" data-join="${i}">نفس الصنف، ادمجهم</button><button type="button" data-drop="${i}">مش نفسه، شيل الباركود</button></div></div>`).join('')}`;
    box.scrollIntoView({ block: 'center' });
  };
  const forget = (sku, ...f) => { const e = { ...(edits.get(sku) || {}) }; for (const k of f) delete e[k]; if (Object.keys(e).length) edits.set(sku, e); else edits.delete(sku); stash(); };
  body.querySelector('#sbad').addEventListener('click', async e => {
    const b = e.target.closest('[data-join],[data-drop]'); if (!b) return;
    const c = clashes[+(b.dataset.join ?? b.dataset.drop)]; if (!c) return;
    if (b.dataset.drop != null) { if (!(await askPin('شيل الباركود', `الباركود <b class="num">${esc(c.code)}</b> بينشال من ${esc(nameOf(c.sku))} (لسا ما انحفظ عليه)`, 'شيله'))) return; forget(c.sku, 'barcode', 'more'); clashes = clashes.filter(x => x !== c); showHeld([], false); draw(); toast('انشال الباركود من هالصنف. اكبس حفظ عشان ينحفظ عدده'); return; }
    if (await joinItems(c.sku, c.owner, [counts.get(c.sku)?.text, counts.get(c.owner)?.text])) {
      counts.delete(c.sku); counts.delete(c.owner); edits.delete(c.sku); stash();
      clashes = clashes.filter(x => x !== c); await load(); showHeld([], false); draw(); if (S.screen === 'pos') renderGrid();
    }
  });
  body.querySelector('#ssave').onclick = async () => {
    const btn = body.querySelector('#ssave'), badBox = body.querySelector('#sbad'); if (btn.disabled) return;
    const stop = html => { btn.disabled = false; label(); badBox.hidden = false; badBox.innerHTML = html; badBox.scrollIntoView({ block: 'center' }); };
    btn.disabled = true; btn.textContent = 'عم نحفظ…'; badBox.hidden = true; // a second tap would add the difference twice
    let counted = 0, changed = 0, held_ = [];
    try {
      await reload();
      const at = nowISO(), ops = [], bad = [], moves = await db.all('stock_moves'), doneEdits = [], doneCounts = []; clashes = [];
      // A count belongs to the open shift; one done right after closing belongs to the shift that was just closed.
      const done = S.shift || (await db.all('shifts')).filter(s => s.closedAt > new Date(Date.now() - 3600e3).toISOString()).sort((a, b) => b.closedAt.localeCompare(a.closedAt))[0], locked = !S.shift && !boss();
      const taken = new Map(S.products.filter(p => !p.merged_into).flatMap(p => codesOf(p).map(c => [codeKey(c), p.sku])));
      for (const [sku, e] of edits) {
        const p = S.products.find(x => x.sku === sku); if (!p) continue;
        let next = { ...p };
        const claim = code => { const k = codeKey(code), who = taken.get(k); if (who && who !== sku) { clashes.push({ sku, code, owner: who }); return false; } taken.set(k, sku); return true; };
        if (e.barcode !== undefined) {
          const code = cleanCode(e.barcode); // an empty box never removes a barcode, and one added meanwhile from another phone stays first
          if (code) { if (!claim(code)) continue; next = withCode(next, code); }
        }
        if (e.more?.length) { if (!e.more.every(claim)) continue; for (const c of e.more) if (!hasCode(next, c)) next.more_barcodes = [...(next.more_barcodes || []), c]; }
        if (e.price !== undefined && p.status !== 'supply') {
          const v = e.price.trim();
          if (v) { const f = parseJOD(v); if (f === null) { bad.push(`${p.name}: سعر البيع "${v}" مش رقم صحيح، مثلاً 0.350`); continue; } next.price_fils = f; if (next.status === 'review_variant_price') next.status = 'confirmed'; }
        }
        if (e.cost !== undefined && (boss() || p.cost_fils == null)) {
          const v = e.cost.trim();
          if (v) { const f = parseCost(v); if (f === null) { bad.push(`${p.name}: التكلفة "${v}" مش صحيحة، مثلاً 0.200 أو 4.800/24`); continue; } next.cost_fils = f; }
        }
        const same = k => JSON.stringify(next[k] ?? null) === JSON.stringify(p[k] ?? null);
        if (!['barcode', 'more_barcodes', 'price_fils', 'cost_fils', 'status'].every(same)) {
          next.updatedAt = at; ops.push({ store: 'products', value: next }); changed++;
          ops.push(logEvent('product_edit', { sku, from: 'stock_count', before: { barcode: p.barcode, more: p.more_barcodes, price_fils: p.price_fils, cost_fils: p.cost_fils ?? null }, after: { barcode: next.barcode, more: next.more_barcodes, price_fils: next.price_fils, cost_fils: next.cost_fils ?? null } }));
        }
        doneEdits.push([sku, e]);
      }
      const held = new Set(clashes.map(c => c.sku)); // which item it really is must be decided first, then its count is saved
      for (const [sku, c] of counts) {
        const n = parseCount(c.text);
        if (n === undefined || held.has(sku)) continue;
        if (/^\s*[\d٠-٩]{1,3}[,،٬٫.][\d٠-٩]{3}\s*$/.test(c.text) && !isKiloItem(S.products.find(x => x.sku === sku))) { bad.push(`${nameOf(sku)}: اكتب العدد "${c.text}" بدون فاصلة، مثلاً 1000`); continue; }
        if (n != null && isBean(bySkuNow(sku)) && !Number.isInteger(n)) { bad.push(`${nameOf(sku)}: عدّ أكياس الربع المسكّرة بس، رقم كامل`); continue; }
        if (n === null) { bad.push(`${nameOf(sku)}: العدد "${c.text}" مش رقم`); continue; }
        // Compared with the stock at the moment it was typed, so cups sold while counting are still taken off.
        const was = stockOf(moves.filter(m => m.sku === sku && m.at <= c.at));
        ops.push({ store: 'stock_moves', value: { id: uuid(), at: c.at, sku, qty: +(n - was).toFixed(3), reason: 'count', counted: n, shiftId: locked ? 'after-close' : done?.id ?? null, userId: S.user.id, userName: who() } });
        counted++; doneCounts.push([sku, c]);
      }
      held_ = bad;
      if (!ops.length && (bad.length || clashes.length)) { btn.disabled = false; label(); showHeld(bad, false); return; }
      if (!ops.length) { btn.disabled = false; label(); toast('ما في إشي جديد للحفظ', true); return; }
      if (counted) ops.push(logEvent('stock_count', { items: ops.filter(o => o.store === 'stock_moves').map(o => ({ sku: o.value.sku, counted: o.value.counted, diff: o.value.qty })) }));
      await db.putMany(ops);
      // Only what was really saved leaves the draft; whatever still needs an answer stays in it.
      for (const [k, v] of doneEdits) if (edits.get(k) === v) edits.delete(k);
      for (const [k, v] of doneCounts) if (counts.get(k) === v) counts.delete(k);
    } catch (e) { stop(esc(`ما انحفظ الجرد. اللي كتبته ما راح: اكبس حفظ كمان مرة (${errText(e)})`)); return; }
    stash(); if (!counts.size && !edits.size) body.querySelector('#sdraft')?.remove();
    btn.disabled = false; label();
    toast(`انحفظ: ${counted} عدّ${counted && !S.shift && !boss() ? ' بالمخزون، وما انحسب على الشفت المسكّر' : ''}${changed ? `، ${changed} صنف تعدّلت معلوماته` : ''}`);
    await reload(); await load(); draw(); showHeld(held_, true);
    if (S.screen === 'pos') renderGrid();
  };
  load().then(draw); label();
}

/* ---------- performance dashboard (owner only) ----------
   Profit per item = what it sold for minus what it cost. Cost comes from the purchase price
   (or the cost the owner typed on the item), as it was at the time of each sale when known. */
const pctFmt = (a, b) => b ? `${Math.round(a * 1000 / b) / 10}%` : '—';
const tone = v => v > 0 ? 'up' : v < 0 ? 'down' : '';

const dayOf = iso => new Date(iso).toLocaleDateString('en-CA', { timeZone: 'Asia/Amman' });

async function adminPerf(body, focus) {
  if (!boss()) return;
  let period = 'month';
  body.innerHTML = `<div class="seg" id="pp"><button data-p="today">اليوم</button><button data-p="week">آخر 7 أيام</button><button data-p="month" aria-pressed="true">هالشهر</button><button data-p="all">الكل</button></div><div id="ppos"></div><div id="pbody"><p class="muted">عم نحسب…</p></div>`;
  if (!focus) positionCard(body.querySelector('#ppos'));
  const [sales, voids, exps, shifts, buys, moves, cols] = await Promise.all([db.all('sales'), db.all('voids'), db.all('expenses'), db.all('shifts'), db.all('purchases'), db.all('stock_moves'), db.all('collections')]);
  const voided = new Set(voids.map(v => v.saleId));
  const bySku = new Map(S.products.map(p => [p.sku, p]));
  const asGoods = new Set(moves.filter(m => m.fromExpense).map(m => m.refId)), inAt = p => moves.filter(m => p && m.sku === p.sku && m.fromExpense).map(m => m.at).sort()[0]; // expenses that are goods now: counted cup by cup, not twice
  const cupIn = inAt(cupItem()), sugarIn = inAt(sugarItem()), late = (l, s) => (cupIn && s.at > cupIn && !l.uses?.some(u => u.sku === cupItem()?.sku) ? cupFils() ?? 0 : 0) + (sugarIn && s.at > sugarIn && !SWEET_RE.test(l.name) && !l.uses?.some(u => u.sku === sugarItem()?.sku) ? sugarFils() ?? 0 : 0);
  const since = () => {
    const d = new Date();
    if (period === 'today') { d.setHours(0, 0, 0, 0); return d.toISOString(); }
    if (period === 'week') { d.setDate(d.getDate() - 7); return d.toISOString(); }
    if (period === 'month') { return new Date(d.getFullYear(), d.getMonth(), 1).toISOString(); }
    return '';
  };
  const draw = () => {
    const from = since();
    const items = new Map(), cats = new Map(), staff = new Map();
    let rev = 0, revKnown = 0, cogs = 0, giftCost = 0, giftList = 0, invoices = 0, assumedRev = 0;
    const days = new Map(), saleRows = [];
    for (const s of sales) {
      if (s.at < from || voided.has(s.id)) continue;
      const dayKey = dayOf(s.at), dd = days.get(dayKey) || { rev: 0, cost: 0, inv: 0, exp: 0 };
      let sRev = 0, sCost = 0;
      const u = staff.get(s.userName) || { name: s.userName, inv: 0, rev: 0, profit: 0, gifts: 0, overrides: 0, voids: 0, short: 0, shifts: 0 };
      if (s.kind !== 'gift' && !s.legacy) { u.inv++; invoices++; }
      for (const l of s.lines) {
        const p = bySku.get(l.sku);
        const hot = isHotDrink(p), redo = hot && (l.costFils == null || l.costFils > 3 * l.listFils || l.uses?.some(u => isBean(bySku.get(u.sku)) && Math.abs(u.qty * CUPS_PER_KG - l.qty) < 0.01)); // saved with a kilo's price or the old recipe
        const realCost = l.legacy ? legacyCost(l) : isMix(p) ? null : hot ? (redo ? drinkCost(p).total : l.costFils + late(l, s)) : l.costFils ?? (p?.cost_fils != null ? p.cost_fils * perLine(l) : null);
        // No cost entered yet: count it at its selling price (no profit) until the real cost is entered.
        const unitCost = realCost ?? (l.gift ? l.listFils : l.unitFils) ?? l.listFils;
        if (realCost == null && !isMix(p)) assumedRev += l.qty * l.unitFils;
        const lineRev = l.qty * l.unitFils;
        const lineCost = unitCost == null ? null : Math.round(l.qty * unitCost);
        const it = items.get(l.sku ?? l.name) || { name: l.units ? p?.name ?? l.name : l.name, cat: l.category, qty: 0, rev: 0, cost: 0, known: true, gifts: 0, est: !!l.legacy };
        it.qty += l.qty * (l.units || 1); it.rev += lineRev;
        if (lineCost == null) it.known = false; else it.cost += lineCost;
        if (realCost == null) it.assumed = true;
        if (l.gift) { it.gifts += l.qty * (l.units || 1); giftList += l.qty * l.listFils; if (lineCost != null) giftCost += lineCost; }
        items.set(l.sku ?? l.name, it);
        rev += lineRev; u.rev += lineRev; sRev += lineRev; sCost += lineCost ?? 0;
        if (lineCost != null) { cogs += lineCost; revKnown += lineRev; u.profit += lineRev - lineCost; }
        if (l.gift) u.gifts += l.qty * l.listFils;
        if (l.overriddenBy) u.overrides++;
        const c = cats.get(l.category) || { rev: 0, cost: 0, revKnown: 0 };
        c.rev += lineRev; if (lineCost != null) { c.cost += lineCost; c.revKnown += lineRev; }
        cats.set(l.category, c);
      }
      staff.set(s.userName, u);
      dd.rev += sRev; dd.cost += sCost; if (!s.legacy && s.kind !== 'gift') dd.inv++; days.set(dayKey, dd);
      saleRows.push({ s, rev: sRev, cost: sCost });
    }
    const saleUser = new Map(sales.map(s => [s.id, s.userName]));
    for (const v of voids) if (v.at >= from) { const u = staff.get(saleUser.get(v.saleId)); if (u) u.voids++; }
    for (const sh of shifts) if (sh.closedAt && sh.closedAt >= from) {
      const u = staff.get(sh.userName) || { name: sh.userName, inv: 0, rev: 0, profit: 0, gifts: 0, overrides: 0, voids: 0, short: 0, shifts: 0 };
      u.shifts++; u.short += sh.diffFils || 0; staff.set(sh.userName, u);
    }
    // Coffee, the honest way: everything bought for the hot bar (beans, milk, sugar, cups...) against
    // every hot cup sold. Waste, free cups and recipe changes are all inside these two numbers.
    let cups = 0, hotRev = 0, hotMat = 0;
    for (const s of sales) if (s.at >= from && !voided.has(s.id)) for (const l of s.lines) if (l.category === 'hot') { cups += l.qty; hotRev += l.qty * l.unitFils; }
    for (const b of buys) if (b.at >= from && !b.voidedAt && !b.legacy) for (const l of b.lines) {
      const p = bySku.get(l.sku);
      if (p?.status === 'supply' && (p.category === 'hot' || p === cupItem() || p === sugarItem())) { hotMat += l.totalFils; }
    }
    for (const e of exps) if (asGoods.has(e.id) && !e.voidedAt && e.at >= from) hotMat += e.amountFils;
    const kiloHTML = coffeeKiloHTML(sales, voided, buys, moves, bySku);
    const coffeeHTML = kiloHTML + (cups || hotMat ? `<h3>☕ كل الساخن (البيع مقابل كل المواد المشتراة)</h3>
      <div class="kv">
        <span>كاسات انباعت</span><span class="num">${qtyFmt(cups)}</span>
        <span>مبيعات الساخن</span><span class="num">${fmt(hotRev)}</span>
        <span>مواد الساخن المشتراة (بن، حليب، سكر، كاسات…)</span><span class="num">${fmt(hotMat)}</span>
        <span><b>ربح الساخن الفعلي</b></span><span class="num ${tone(hotRev - hotMat)}"><b>${fmt(hotRev - hotMat)}</b></span>
        ${cups ? `<span>الكاسة: بتنباع بـ / بتكلّف</span><span class="num">${fmt(Math.round(hotRev / cups))} / ${fmt(Math.round(hotMat / cups))}</span>` : ''}

      </div>
      <p class="muted" style="font-size:.8rem">بيعتمد على تسجيل مشتريات مواد الساخن كـ "مواد للقهوة" بتصنيف ساخن. على فترة قصيرة ممكن يطلع مقلوب لأنك بتشتري قبل ما تبيع؛ على شهر بيصير دقيق.</p>` : '')
      || (focus === 'coffee' ? `<h3 id="coffee">☕ القهوة والساخن</h3><p class="muted">ما في بيع ساخن ولا مشتريات مواد للساخن بهالفترة. جرّب "الكل"، وسجّل البن والحليب والسكر والكاسات من 💸 كمشتريات "مواد للقهوة" بتصنيف ساخن.</p>` : '');
    const expTotal = exps.filter(e => !e.voidedAt && !asGoods.has(e.id) && e.at >= from).reduce((a, e) => a + e.amountFils, 0);
    for (const e of exps) if (!e.voidedAt && !asGoods.has(e.id) && e.at >= from) { const dd = days.get(dayOf(e.at)) || { rev: 0, cost: 0, inv: 0, exp: 0 }; dd.exp += e.amountFils; days.set(dayOf(e.at), dd); }
    let fees = 0; for (const c of cols) if (isTransfer(c) && !c.voidedAt && c.at >= from) { const dd = days.get(dayOf(c.at)) || { rev: 0, cost: 0, inv: 0, exp: 0 }; dd.cost -= feeOf(c); fees += feeOf(c); days.set(dayOf(c.at), dd); } // profit without being sales
    const dayHTML = `<h3>📅 يوم بيوم</h3><table class="ptable"><tr><th>اليوم</th><th>فواتير</th><th>مبيعات</th><th>ربح البيع</th><th>مصاريف</th><th>الصافي</th></tr>
      ${[...days.entries()].sort((a, b) => b[0].localeCompare(a[0])).map(([d, v]) => `<tr><td>${d}</td><td class="num">${v.inv || '—'}</td><td class="num">${fmt(v.rev)}</td>
        <td class="num ${tone(v.rev - v.cost)}">${fmt(v.rev - v.cost)}</td><td class="num">${v.exp ? fmt(v.exp) : '—'}</td><td class="num ${tone(v.rev - v.cost - v.exp)}">${fmt(v.rev - v.cost - v.exp)}</td></tr>`).join('') || '<tr><td colspan="6" class="muted">ما في حركة</td></tr>'}</table>`;
    const saleHTML = `<details><summary><b>🧾 بيعة ببيعة</b> <span class="muted">(${saleRows.length})</span></summary><table class="ptable"><tr><th>الوقت</th><th>الموظف</th><th>شو انباع</th><th>المجموع</th><th>الربح</th></tr>
      ${saleRows.sort((a, b) => b.s.at.localeCompare(a.s.at)).slice(0, 300).map(r => `<tr><td>${r.s.legacy ? dayOf(r.s.at) : dtm(r.s.at)}</td><td>${esc(r.s.userName || '')}</td>
        <td>${r.s.lines.map(l => `${l.qty > 1 ? qtyFmt(l.qty) + '× ' : ''}${esc(l.name)}`).join('، ')}${r.s.kind === 'gift' ? ' <span class="muted">(هدية)</span>' : ''}</td>
        <td class="num">${fmt(r.rev)}</td><td class="num ${tone(r.rev - r.cost)}">${fmt(r.rev - r.cost)}</td></tr>`).join('')}</table></details>`;
    const gross = revKnown - cogs, net = gross + fees - expTotal;
    const unknownRev = rev - revKnown;
    const rows = [...items.values()].sort((a, b) => (b.known ? b.rev - b.cost : -1e12) - (a.known ? a.rev - a.cost : -1e12));
    const losers = rows.filter(r => r.known && r.rev - r.cost < 0);
    const noCost = rows.filter(r => r.assumed);

    const openShifts = shifts.filter(x => !x.closedAt);
    const shiftHTML = openShifts.length ? openShifts.map(x => { const n = sales.filter(s => s.shiftId === x.id && !voided.has(s.id)).reduce((a, s) => a + s.totalFils, 0);
      return `<p class="alert" style="border-color:var(--good)">🟢 شفت مفتوح: <b>${esc(x.userName || '')}</b> من ${dtm(x.openedAt)} · مبيعاته لهلأ <b class="num">${fmt(n)}</b></p>`; }).join('')
      : '<p class="muted">ما في شفت مفتوح واصل للسحابة. إذا حدا فاتح شفت وما بيبين هون، جهازه مش مربوط أو مش متصل: شوف ⚙️ ← ☁️ الأجهزة.</p>';
    body.querySelector('#pbody').innerHTML = (focus === 'coffee' ? coffeeHTML + '<hr>' : '') + shiftHTML + `
      <div class="tiles">
        <div class="tile"><small>المبيعات</small><b class="num">${fmt(rev)}</b><small>${invoices} فاتورة${invoices ? ` · معدل ${fmt(Math.round(rev / invoices))}` : ''}</small></div>
        <div class="tile"><small>الربح من البيع</small><b class="num ${tone(gross)}">${fmt(gross)}</b><small>هامش ${pctFmt(gross, revKnown)}</small></div>
        <div class="tile"><small>المصاريف</small><b class="num">${fmt(expTotal)}</b><small>مي، غاز، إيجار…</small></div>
        <div class="tile ${net >= 0 ? 'good' : 'bad'}"><small>الصافي</small><b class="num">${fmt(net)}</b><small>${net >= 0 ? 'رايح للربح ✓' : 'رايح للخسارة ✗'}</small></div>
      </div>
      ${fees ? `<p class="muted">💱 ربح الحوالات ${signed(fees)} (محسوب بالصافي، ومش محسوب بالمبيعات).</p>` : ''}
      ${assumedRev ? `<p class="alert">⚠️ مبيعات بقيمة <b class="num">${fmt(assumedRev)}</b> أصنافها لسا بدون تكلفة، فانحسبت تكلفتها = سعر البيع (ربحها صفر). دخّل التكلفة من 📦 المخزون أو مع الشراء، والربح بيتصحح لحاله.</p>` : ''}
      ${giftList ? `<p class="muted">هدايا: قيمتها ${fmt(giftList)}، كلّفت ${fmt(giftCost)} (محسوبة بالربح).</p>` : ''}
      ${losers.length ? `<p class="alert" style="border-color:var(--bad)">🔻 أصناف عم تخسر: ${losers.map(r => esc(r.name)).join('، ')}</p>` : ''}

      <h3>حسب القسم</h3>
      <table class="ptable"><tr><th>القسم</th><th>مبيعات</th><th>ربح</th><th>%</th></tr>
        ${[...cats.entries()].sort((a, b) => b[1].rev - a[1].rev).map(([c, v]) => `<tr><td>${c === 'legacy_goods' ? 'بضاعة وقهوة (قبل السستم)' : esc(catName(c))}</td><td class="num">${fmt(v.rev)}</td>
          <td class="num ${tone(v.revKnown - v.cost)}">${fmt(v.revKnown - v.cost)}</td><td class="num ${tone(v.revKnown - v.cost)}">${pctFmt(v.revKnown - v.cost, v.revKnown)}</td></tr>`).join('')}</table>

      ${dayHTML}
      ${saleHTML}
      ${focus === 'coffee' ? '' : coffeeHTML}
      <h3>كل صنف</h3>
      <table class="ptable"><tr><th>الصنف</th><th>بيع</th><th>مبيعات</th><th>ربح</th><th>%</th></tr>
        ${rows.map(r => { const pr = r.rev - r.cost; return `<tr><td>${esc(r.name)}${r.gifts ? ` <span class="muted">(${qtyFmt(r.gifts)} هدية)</span>` : ''}${r.est ? ' <span class="muted">(الربح تقديري)</span>' : r.assumed ? ' <span class="muted">(بدون تكلفة)</span>' : ''}</td>
          <td class="num">${qtyFmt(r.qty)}</td><td class="num">${fmt(r.rev)}</td>
          ${r.known ? `<td class="num ${tone(pr)}">${fmt(pr)}</td><td class="num ${tone(pr)}">${pctFmt(pr, r.rev)}</td>` : '<td colspan="2" class="muted">بدون تكلفة</td>'}</tr>`; }).join('') || '<tr><td colspan="5" class="muted">ما في بيع بهالفترة</td></tr>'}</table>
      ${noCost.length ? `<p class="muted" style="font-size:.8rem">${noCost.length} صنف تكلفته مفترضة = سعر البيع.</p>` : ''}

      <h3>الموظفين</h3>
      <table class="ptable"><tr><th>الاسم</th><th>فواتير</th><th>مبيعات</th><th>ربح</th><th>هدايا</th><th>تعديل سعر</th><th>إلغاء</th><th>فرق الدرج</th></tr>
        ${[...staff.values()].sort((a, b) => b.rev - a.rev).map(u => `<tr><td>${esc(u.name)}</td><td class="num">${u.inv}</td><td class="num">${fmt(u.rev)}</td>
          <td class="num ${tone(u.profit)}">${fmt(u.profit)}</td><td class="num">${fmt(u.gifts)}</td><td class="num">${u.overrides}</td><td class="num">${u.voids}</td>
          <td class="num ${tone(u.short)}">${u.shifts ? fmt(u.short) : '—'}</td></tr>`).join('') || '<tr><td colspan="8" class="muted">ما في بيع بهالفترة</td></tr>'}</table>
      <p class="muted" style="font-size:.8rem">المشتريات ما بتنحسب مصروف لأنها بضاعة بالمخزون؛ تكلفتها بتنحسب لما تنباع. فرق الدرج: موجب = زيادة، سالب = نقص.</p>`;
  };
  body.querySelector('#pp').addEventListener('click', e => {
    const b = e.target.closest('[data-p]'); if (!b) return;
    period = b.dataset.p; body.querySelectorAll('#pp [data-p]').forEach(x => x.setAttribute('aria-pressed', x === b)); draw();
  });
  draw();
  if (focus === 'coffee') body.querySelector('#coffee')?.scrollIntoView({ block: 'start' });
  body.addEventListener('click', async e => {
    const b = e.target.closest('[data-adopt]'); if (!b) return;
    const [kind, sku, val] = b.dataset.adopt.split(':'); const n = +val;
    const hot = { ...HOT(), recipes: { ...(HOT().recipes || {}) } };
    if (kind === 'sugar') hot.sugarPer = n;
    else for (const p of S.products.filter(isHotDrink)) if (recipeOf(p).mat?.sku === sku) hot.recipes[p.sku] = { ...(hot.recipes[p.sku] || {}), mat: sku, per: n };
    const next = { ...SHOP, hot };
    await db.putMany([{ store: 'meta', value: { key: 'shop', value: next } }, logEvent('shop_settings', { before: SHOP, after: next, from: 'hot_assessment' })]);
    SHOP = next; toast(`اعتمدنا ${n}. التكاليف اتعدّلت`); draw();
  });
}

// Hot drinks: cost of each cup now, then the real check for each material up to its latest count.
function coffeeKiloHTML(sales, voided, buys, moves, bySku) {
  const drinks = S.products.filter(p => isHotDrink(p) && p.status !== 'inactive' && p.status !== 'inactive_planned');
  if (!drinks.length) return '';
  const sold = new Map();
  for (const s of sales) if (!voided.has(s.id)) for (const l of s.lines) if (isHotDrink(bySku.get(l.sku))) sold.set(l.sku, (sold.get(l.sku) || 0) + l.qty * perLine(l));
  let h = `<h3 id="coffee">☕ الساخن: شو بتكلّف الكاسة</h3>
    <p class="muted" style="font-size:.8rem">المادة نفسها + السكر (${sugarFils() != null ? fmt(sugarFils()) : 'مش محسوب'}) + الكاسة الكرتون (${cupFils() != null ? fmt(cupFils()) : 'مش محسوبة'}). بتعدّلها من ⚙️ ← المحل.</p>
    <table class="ptable"><tr><th>المشروب</th><th>المادة</th><th>تكلفة الكاسة</th><th>بيع</th><th>ربح الكاسة</th></tr>
    ${drinks.map(p => { const { mat, per } = recipeOf(p), c = drinkCost(p);
      return `<tr><td>${esc(p.name)}</td><td>${mat ? `${esc(mat.name)}${per ? ` <span class="muted">(${per}/${isBean(mat) ? 'كيس ربع' : isKiloItem(mat) ? 'كيلو' : 'وحدة'})</span>` : ' <span class="muted">(كم كاسة؟)</span>'}` : c.mix ? '<span class="muted">خلطة: الكلفة = البيع مؤقتاً</span>' : p.cost_fils != null && c.total != null ? 'كيس' : '<span class="muted">مش مربوطة</span>'}</td>
        <td class="num">${c.total != null ? fmt(c.total) : c.mix ? fmt(p.price_fils) : '—'}</td><td class="num">${fmt(p.price_fils)}</td>
        <td class="num ${c.total != null ? tone(p.price_fils - c.total) : ''}">${c.total != null ? `${fmt(p.price_fils - c.total)} (${pctFmt(p.price_fils - c.total, p.price_fils)})` : c.mix ? fmt(0) : '—'}</td></tr>`; }).join('')}</table>`;
  // materials to check: each drink's own material, the sugar and the paper cups
  const mats = new Map();
  for (const p of drinks) { const { mat, per } = recipeOf(p); if (mat) { const m = mats.get(mat.sku) || { p: mat, drinks: new Set(), per, kind: 'mat' }; m.drinks.add(p.sku); mats.set(mat.sku, m); } }
  const sg = sugarItem(), cp = cupItem();
  if (sg) mats.set(sg.sku, { p: sg, drinks: new Set(drinks.filter(d => !isMix(d) && !SWEET_RE.test(d.name)).map(d => d.sku)), per: sugarPer(), kind: 'sugar' });
  if (cp) mats.set(cp.sku, { p: cp, drinks: new Set(drinks.map(d => d.sku)), per: 1, kind: 'cup' });
  const rows = [];
  for (const m of mats.values()) {
    const counts = moves.filter(mv => mv.sku === m.p.sku && mv.reason === 'count').sort((a, b) => a.at.localeCompare(b.at));
    const end = counts[counts.length - 1];
    const firstBuy = buys.filter(b => !b.voidedAt && !b.legacy && b.lines.some(l => l.sku === m.p.sku)).map(b => b.at).sort()[0];
    const prev = counts.length > 1 ? counts[counts.length - 2] : null;
    // start: the count before the last one (opening stock), else the first purchase made in the system
    const start = prev ? prev.at : firstBuy, opening = prev ? (prev.counted ?? 0) : 0;
    if (!end || !start || end.at <= start) { rows.push({ m, none: true }); continue; }
    let bought = 0, cupsN = 0, rev = 0;
    for (const b of buys) if (!b.voidedAt && !b.legacy && (prev ? b.at > start : b.at >= start) && b.at <= end.at) for (const l of b.lines) if (l.sku === m.p.sku) bought += l.qty;
    for (const s of sales) if (s.at >= start && s.at <= end.at && !voided.has(s.id)) for (const l of s.lines) if (m.drinks.has(l.sku)) { cupsN += l.qty; rev += l.qty * l.unitFils; }
    const used = opening + bought - (end.counted ?? 0), last = end.at;
    rows.push(used > 0 && cupsN ? { m, used, cupsN, rev, real: cupsN / used, last } : { m, none: true });
  }
  const unit = m => (isBean(m.p) ? 'كيس ربع' : isKiloItem(m.p) ? 'كيلو' : 'وحدة');
  h += `<h3>📏 التقييم الفعلي (من الجرد)</h3><table class="ptable"><tr><th>المادة</th><th>انصرف</th><th>كاسات</th><th>فعلياً</th><th>المعتمد</th><th>ربح ال${'وحدة'}</th></tr>
    ${rows.map(r => { const m = r.m;
      if (r.none) return `<tr><td>${esc(m.p.name)}</td><td colspan="5" class="muted">بدها جرد بعد الشراء</td></tr>`;
      const real = m.kind === 'cup' || isBean(m.p) ? +(r.real).toFixed(m.kind === 'cup' ? 2 : 1) : Math.round(r.real);
      const price = m.p.cost_fils ?? 0;
      const profit = m.kind === 'mat' ? Math.round(r.rev / r.used - price - r.real * ((cupFils() ?? 0) + (sugarFils() ?? 0))) : null;
      const off = m.kind === 'cup' ? (r.used > r.cupsN ? `${Math.round((r.used - r.cupsN) * 100 / r.used)}% توالف` : '') : (m.per && Math.abs(real - m.per) >= Math.max(isBean(m.p) ? 1 : 2, m.per * 0.05) ? `<button class="btn-primary" data-adopt="${m.kind}:${m.p.sku}:${isBean(m.p) ? Math.round(real / BAG_KG) : real}">اعتمد ${real}</button>` : (m.per ? '👌' : `<button class="btn-primary" data-adopt="${m.kind}:${m.p.sku}:${isBean(m.p) ? Math.round(real / BAG_KG) : real}">اعتمد ${real}</button>`));
      return `<tr><td>${esc(m.p.name)}</td><td class="num">${qtyFmt(+r.used.toFixed(2))} ${unit(m)}</td><td class="num">${qtyFmt(r.cupsN)}</td>
        <td class="num"><b>${real}</b>/${m.kind === 'cup' ? 'كاسة' : unit(m)}</td><td class="num">${m.per ?? '—'} ${off}</td>
        <td class="num ${profit != null ? tone(profit) : ''}">${profit != null ? fmt(profit) : '—'}</td></tr>`; }).join('') || '<tr><td colspan="6" class="muted">سجّل شراء المواد من 💸</td></tr>'}</table>
    <p class="muted" style="font-size:.8rem">لما يخلص كيس أو علبة (أو أي وقت)، اعمل جرد للمادة من 📦 المخزون واكتب كم باقي (0 إذا خلصت). الأرقام بتصير أدق مع كل جرد.</p>`;
  return h;
}

/* ---------- who sees what ----------
   Owners see everything. Every other account can do all the daily work without an owner PIN, but sees
   no cost, profit or performance, and only the sales and invoices of its own shifts. */
const boss = () => S.user?.role === 'owner';
// The person really holding the phone. The shared account asks for a name when a shift starts.
const who = () => (S.user?.askName && S.person) || S.user?.name || null;
const ownShift = s => Boolean(s && s.userId === S.user?.id && (!S.user.askName || (s.id === S.shift?.id && s.userName === who())));
const seesShift = s => boss() || ownShift(s);
const byMe = r => r.userId === S.user?.id && (!S.user.askName || r.userName === who());
async function ownShiftIds() { return new Set((await db.all('shifts')).filter(ownShift).map(s => s.id)); }

/* ---------- shift archive: open any shift of any day ---------- */
const spanTxt = s => `${dtm(s.openedAt)} ← ${s.closedAt ? dtm(s.closedAt) : 'لسا مفتوح'}`;
async function adminShifts(body) {
  const all = (await db.all('shifts')).filter(seesShift).sort((a, b) => b.openedAt.localeCompare(a.openedAt));
  const names = [...new Set(all.map(s => s.userName))];
  body.innerHTML = `<p class="muted">اكبس على أي شفت لتشوف فواتيره ومشترياته والصندوق والجرد.</p>
    <div class="row"><input type="date" id="hd" aria-label="اليوم">${names.length > 1 ? `<select id="hu"><option value="">كل الأشخاص</option>${names.map(n => `<option>${esc(n)}</option>`).join('')}</select>` : ''}</div>
    <div class="list" id="hl" style="margin-top:8px"><p class="muted">عم نحمّل…</p></div>`;
  const tot = new Map(await Promise.all(all.map(async s => [s.id, s.totals && s.closedAt ? s.totals : await shiftTotals(s)])));
  const draw = () => {
    const d = body.querySelector('#hd').value, u = body.querySelector('#hu')?.value || '';
    const rows = all.filter(s => (!u || s.userName === u) && (!d || (dayOf(s.openedAt) <= d && dayOf(s.closedAt || nowISO()) >= d)));
    body.querySelector('#hl').innerHTML = rows.map(s => `<button class="item" style="text-align:start" data-sh="${s.id}">
      <div class="row"><b>${s.closedAt ? '' : '🟢 '}${esc(s.userName)}</b><span class="num" style="text-align:end">${fmt(tot.get(s.id).total)}</span></div>
      <div class="muted" style="font-size:.8rem">${spanTxt(s)}${s.closedAt ? ` · الدرج: ${diffTxt(s.diffFils)}` : ''}${s.settled ? ' · ✅ تحاسب' : ''}</div></button>`).join('') || '<p class="muted">ما في شفتات بهاد اليوم</p>';
  };
  body.querySelector('#hd').onchange = draw; body.querySelector('#hu')?.addEventListener('change', draw);
  body.querySelector('#hl').addEventListener('click', e => { const b = e.target.closest('[data-sh]'); if (b) shiftDetail(b.dataset.sh, () => adminShifts(body)); });
  draw();
}
const diffTxt = d => (!d ? 'مضبوط ✓' : d > 0 ? `زيادة <b class="num">${fmt(d)}</b>` : `<b class="down">ناقص <span class="num">${fmt(-d)}</span></b>`);

// Every number typed in a count, next to what the system expected. The first count of an item has nothing to compare with.
function countRows(moves, pick) {
  const seen = new Set(), out = [];
  for (const m of [...moves].sort((a, b) => a.at.localeCompare(b.at))) {
    if (m.reason === 'count') {
      if (pick(m)) { const p = S.products.find(x => x.sku === m.sku); out.push({ m, p, name: p?.name ?? m.sku, was: +(m.counted - m.qty).toFixed(3), diff: m.qty, first: !seen.has(m.sku), value: p?.status === 'supply' ? 0 : Math.round(m.qty * (p?.price_fils || 0)) }); }
      seen.add(m.sku);
    } else if ((m.kind === 'purchase' && m.qty) || (m.kind === 'opened' && m.qty > 0)) seen.add(m.sku);
  }
  return out;
}
async function shiftDetail(id, after) {
  const s = await db.get('shifts', id); if (!s || !seesShift(s)) return;
  const [sales, voids, cols, buys, exps, moves] = await Promise.all([db.byIndex('sales', 'shiftId', id), db.byIndex('voids', 'shiftId', id), db.byIndex('collections', 'shiftId', id),
    db.byIndex('purchases', 'shiftId', id), db.byIndex('expenses', 'shiftId', id), db.all('stock_moves')]);
  const packs = await openedPacks(id), can = boss() || !s.closedAt;
  const left = leftAfter(moves), t = await shiftTotals(s), dead = new Map(voids.map(v => [v.saleId, v])), end = s.closedAt || nowISO();
  const counts = countRows(moves, m => (m.shiftId ? m.shiftId === id : m.at >= s.openedAt && m.at <= end));
  const real = counts.filter(c => !c.first && c.diff), miss = real.filter(c => c.diff < 0), missVal = -miss.reduce((a, c) => a + c.value, 0);
  const money = (r, name, v) => `<div class="item ${r.voidedAt ? 'void' : ''}"><div class="row"><b>${esc(name)}</b><span class="num" style="text-align:end">${fmt(v)}</span></div>
    <div class="muted" style="font-size:.8rem">${dtm(r.at)} · ${esc(r.userName)} · ${PAID_NAME[r.paidFrom]}${r.note ? ' · ' + esc(r.note) : ''}</div>${r.lines ? `<div style="font-size:.85rem">${r.lines.map(l => `${qtyFmt(l.qty)}× ${esc(l.name)} <span class="num">${fmt(l.totalFils)}</span>`).join('، ')}</div>${!can || r.voidedAt || r.legacy ? '' : `<button data-edbuy="${r.id}" style="margin-top:6px">✏️ تعديل</button>`}${editedTag(r)}` : `${!can || r.voidedAt || r.legacy ? '' : `<button data-edexp="${r.id}" style="margin-top:6px">✏️ تعديل</button>`}${editedTag(r)}`}</div>`;
  const debts = cols.filter(c => !isTransfer(c)), trs = cols.filter(isTransfer);
  const box = (title, n, html, open) => `<details ${open ? 'open' : ''}><summary><b>${title}</b> <span class="muted">(${n})</span></summary><div class="list">${html || '<p class="muted">ما في</p>'}</div></details>`;
  const back = openModal(`<h2>شفت ${esc(s.userName)} ${closeBtn}</h2><p class="muted">${spanTxt(s)}${s.closedByName && s.closedByName !== s.userName ? ` · سكّره ${esc(s.closedByName)}` : ''}</p>
    <h3>💰 الصندوق</h3>
    <div class="kv"><span>فتح الصندوق وفيه</span><span class="num">${fmt(s.openingFils)}</span>
      <span>المفروض آخر الشفت</span><span class="num">${fmt(s.closedAt ? s.expectedFils ?? t.expectedCash : t.expectedCash)}</span>
      ${s.closedAt ? `<span>انعدّ آخر الشفت</span><span class="num">${fmt(s.countedFils)}</span><span><b>الفرق</b></span><span>${diffTxt(s.diffFils)}</span>` : ''}
      ${miss.length ? `<span><b>نقص البضاعة بسعر البيع</b></span><span class="num down"><b>${fmt(missVal)}</b></span>` : ''}</div>
    ${can ? '' : `<p class="muted">${CLOSED_TXT}</p>`}
    ${boss() ? '<button id="scedit" style="width:100%">✏️ تعديل جرد البداية والنهاية</button>' : ''}
    ${s.edits?.length ? `<p class="muted">${s.edits.map(x => `✏️ ${esc(x.by)} ${dtm(x.at)}: ${x.diff.map(esc).join('، ')}`).join('<br>')}</p>` : ''}
    ${s.note ? `<p class="muted">ملاحظة: ${esc(s.note)}</p>` : ''}
    ${s.settled ? `<p class="alert" style="border-color:var(--good)">✅ تحاسب: ${dtm(s.settled.at)} · ${esc(s.settled.by)}${s.settled.note ? ` · ${esc(s.settled.note)}` : ''}</p>` : boss() && s.closedAt ? '<button class="btn-big" id="settle">✅ تمت المحاسبة على هالشفت</button>' : ''}
    <details><summary><b>📊 ملخص المبيعات</b> <span class="num">${fmt(t.total)}</span></summary>${totalsHTML(s, t)}</details>
    ${box('🧾 فواتير البيع', sales.length, sales.sort((a, b) => b.at.localeCompare(a.at)).map(x => `<div class="item ${dead.has(x.id) ? 'void' : ''}"><div class="row"><b>#${x.no}</b><span class="muted">${tm(x.at)} · ${METHOD_NAME[x.method]}${x.customerName ? ' · ' + esc(x.customerName) : ''}</span><b class="num" style="text-align:end">${fmt(x.totalFils)}</b></div>
      <div class="muted" style="font-size:.85rem">${x.lines.map(l => `${l.qty}× ${esc(l.name)}${dead.has(x.id) ? '' : leftTxt(x, l, left)}`).join('، ')} · ${esc(x.userName)}${editedTag(x)}</div>${dead.has(x.id) ? `<div class="warn">ملغاة: ${esc(dead.get(x.id).reason)} (${esc(dead.get(x.id).userName)})</div>` : !can || x.legacy ? '' : `<button data-edsale="${x.id}" style="margin-top:6px">✏️ تعديل</button>`}</div>`).join(''))}
    ${box('🛒 المشتريات', buys.length, buys.map(r => money(r, r.supplier || 'مشتريات', r.totalFils)).join(''))}
    ${box('💸 المصاريف', exps.length, exps.map(r => money(r, r.kindName, r.amountFils)).join(''))}
    ${trs.length ? box('💱 الحوالات', trs.length, trs.map(x => `<div class="item"><b>${esc(x.customerName)}</b><div style="font-size:.9rem">${x.voidedAt ? `<span class="warn">ملغية (${esc(x.voidedByName)})</span>` : transferTxt(x)}</div><div class="muted" style="font-size:.8rem">${dtm(x.at)} · ${esc(x.userName)}${x.note ? ' · ' + esc(x.note) : ''}${editedTag(x)}</div>${!can || x.voidedAt ? '' : `<button data-edtr="${x.id}" style="margin-top:6px">✏️ تعديل</button>`}</div>`).join('')) : ''}
    ${debts.length ? box('تحصيل ديون', debts.length, debts.map(c => `<div class="item row"><b>${esc(c.customerName)}</b><span class="num" style="text-align:end">${fmt(c.fils)} ${METHOD_NAME[c.method]}</span></div>`).join('')) : ''}
    ${packs.length ? box('🚬 باكيتات انفتحت للفرط', packs.length, packs.map(e => `<div class="item row"><b>${esc(e.data.name)}</b><span class="muted" style="text-align:end">${tm(e.at)} · ${esc(e.userName)}</span></div>`).join('')) : ''}
    ${box('📦 الجرد', counts.length, counts.length ? `<table class="ptable"><tr><th>الصنف</th><th>المفروض</th><th>انعدّ</th><th>الفرق</th><th>قيمته</th></tr>${[...counts].sort((a, b) => a.first - b.first || a.value - b.value).map(c => `<tr><td>${esc(c.name)}</td><td class="num">${c.first ? 'أول جرد' : qtyFmt(c.was)}</td><td class="num">${qtyFmt(c.m.counted)}</td><td class="num ${c.first ? '' : tone(c.diff)}">${c.first ? '—' : qtyFmt(c.diff)}</td><td class="num">${c.first ? '—' : fmt(c.value)}</td></tr>`).join('')}</table>` : '', miss.length > 0)}`, m => {
    const again = () => { closeModal(back); after?.(); shiftDetail(id, after); };
    m.querySelector('#scedit')?.addEventListener('click', () => editShiftCounts(id, again));
    m.addEventListener('click', e => { const a = e.target.closest('[data-edsale]'), b = e.target.closest('[data-edbuy]'); if (a) editInvoice('sale', a.dataset.edsale, again); if (b) editInvoice('buy', b.dataset.edbuy, again);
      const x = e.target.closest('[data-edexp]'), t2 = e.target.closest('[data-edtr]'); if (x) openExpense(again, { id: x.dataset.edexp }); if (t2) openTransfer(again, t2.dataset.edtr); });
    m.querySelector('#settle')?.addEventListener('click', async () => {
      const note = await promptModal({ title: 'تمت المحاسبة', label: 'ملاحظة (اختياري)، مثلاً: دفع 2.000', required: false, okText: 'سجّل' });
      if (note === null) return;
      const at = nowISO(), next = { ...(await db.get('shifts', id)), settled: { at, by: who(), note: note || null }, updatedAt: at };
      await db.putMany([{ store: 'shifts', value: next }, logEvent('shift_settle', { id, name: s.userName, diffFils: s.diffFils, note })]);
      closeModal(back); after?.(); toast('انسجلت المحاسبة');
    });
  });
}

/* ---------- alerts ----------
   Owners: start and end of every shift, with its net sales. All movements: only the owner chosen under Accounts.
   They come from the records the phones already share, so nothing leaves the shop's own cloud. */
const allAlerts = () => boss() && Boolean(S.user.alertsAll);
const SHIFT_EVENTS = ['shift_open', 'shift_close'];
const seenKey = () => `hufhuf-seen-${S.user.id}`;
async function alertFeed() {
  if (!boss()) return [];
  const ev = (await db.all('events')).filter(e => (allAlerts() ? e.type !== 'gift' : SHIFT_EVENTS.includes(e.type)))
    .map(e => ({ id: e.id, at: e.at, by: e.userName, uid: e.userId, title: EVENT_NAME[e.type] ?? e.type, text: eventText(e) }));
  if (allAlerts()) for (const s of await db.all('sales')) if (!s.legacy) ev.push({ id: s.id, at: s.at, by: s.userName, uid: s.userId, title: s.kind === 'gift' ? '🎁 هدية' : `🧾 بيع ${fmt(s.totalFils)}`, text: s.lines.map(l => `${l.qty}× ${esc(l.name)}`).join('، ') });
  return ev.sort((a, b) => b.at.localeCompare(a.at));
}
const plain = h => { const d = document.createElement('div'); d.innerHTML = h; return d.textContent; };
let toldIds = null; // what this phone already knows about, so a record is announced once
async function checkAlerts(quiet = false) {
  if (!boss()) { S.unseen = 0; return; }
  const feed = await alertFeed(), seen = kept(seenKey());
  if (!seen) keep(seenKey(), nowISO());
  S.unseen = feed.filter(a => a.at > (seen || nowISO()) && a.uid !== S.user.id).length;
  const fresh = toldIds ? feed.filter(a => !toldIds.has(a.id) && a.uid !== S.user.id) : [];
  toldIds = new Set(feed.map(a => a.id));
  if (!quiet && fresh.length) {
    const a = fresh[0], more = fresh.length > 1 ? ` (+${fresh.length - 1})` : '';
    toast(`🔔 ${a.title}: ${a.by || ''} ${plain(a.text)}${more}`.slice(0, 140));
    if (globalThis.Notification?.permission === 'granted') {
      const reg = await navigator.serviceWorker?.getRegistration?.();
      for (const x of fresh.slice(0, 5)) reg?.showNotification(`${x.title} · ${x.by || ''}`, { body: plain(x.text), icon: 'icon.svg', tag: x.id }).catch(() => {});
    }
  }
  renderStrip();
}
async function adminAlerts(body) {
  const feed = await alertFeed(), seen = kept(seenKey()) || '', N = globalThis.Notification;
  keep(seenKey(), nowISO()); S.unseen = 0; renderStrip();
  body.innerHTML = `<p class="muted">${allAlerts() ? 'كل الحركات من كل الحسابات.' : 'بداية ونهاية كل شفت مع صافي المبيعات.'} بتوصل والتطبيق مفتوح، وإذا كان مسكّر بتلاقيها هون لما تفتحه.</p>
    ${N && N.permission === 'default' ? '<button class="btn-primary btn-big" id="perm">🔔 فعّل الإشعارات على هالتلفون</button>' : N?.permission === 'denied' ? '<p class="alert">الإشعارات مسكّرة لهالتطبيق من إعدادات التلفون.</p>' : ''}
    <div class="list">${feed.slice(0, 200).map(a => `<div class="item" ${a.at > seen && a.uid !== S.user.id ? 'style="border-color:var(--good)"' : ''}><div class="row"><b>${a.title}</b><span class="muted" style="text-align:end;font-size:.8rem">${dtm(a.at)}</span></div>
      <div style="font-size:.88rem"><b>${esc(a.by || '—')}</b>${a.text ? ' · ' + a.text : ''}</div></div>`).join('') || '<p class="muted">لسا ما في تنبيهات</p>'}</div>`;
  body.querySelector('#perm')?.addEventListener('click', async () => { await N.requestPermission(); adminAlerts(body); });
}

/* ---------- task board: what is missing or looks wrong, worked out from the data itself ----------
   Nobody ticks a task off: it disappears by itself once the number is entered. */
async function findTasks() {
  const [lv, sales, voids, shifts, moves] = await Promise.all([stockLevels(), db.all('sales'), db.all('voids'), db.all('shifts'), db.all('stock_moves')]);
  const dead = new Set(voids.map(v => v.saleId)), sold = new Map(), out = [], ago = h => new Date(Date.now() - h * 3600e3).toISOString();
  for (const s of sales) if (!dead.has(s.id)) for (const l of s.lines) if (l.sku) sold.set(l.sku, (sold.get(l.sku) || 0) + l.qty * perLine(l));
  const hot = (a, b) => (sold.get(b.sku) || 0) - (sold.get(a.sku) || 0);
  const real = p => !p.price_presets && !isService(p) && !(p.category === 'tobacco_loose' && !p.open_from);
  const goods = S.products.filter(p => visible(p) && !p.price_presets), stocked = S.products.filter(p => (visible(p) || p.status === 'supply') && real(p) && !isHotDrink(p));
  const item = f => p => ({ sku: p.sku, name: p.name, info: f?.(p) || '' });
  const add = (icon, title, how, rows, go) => { if (rows.length) out.push({ icon, title, how, rows, go }); };
  add('🔴', 'مخزونها بالسالب', 'انباع منها أكثر من المسجّل: ناقص فاتورة شراء أو جرد', stocked.filter(p => (lv.get(p.sku)?.qty ?? 0) < 0 && lv.get(p.sku)?.known).map(item(p => qtyFmt(+lv.get(p.sku).qty.toFixed(3)))), 'stock');
  const lack = p => { const hot1 = isHotDrink(p), own = hot1 && recipeOf(p).mat; return [
    visible(p) && p.price_fils == null && 'السعر',
    (hot1 ? !(own && /قهوة/.test(p.name)) && !isMix(p) && drinkCost(p).total == null && sold.has(p.sku) : p.cost_fils == null && (sold.has(p.sku) || lv.get(p.sku)?.known)) && (hot1 ? 'كلفة الكيس (أو اختار خلطة)' : 'الكلفة'),
    !hot1 && sold.has(p.sku) && !lv.get(p.sku)?.known && 'العدد',
    !hot1 && p.status !== 'supply' && !isLoose(p) && !p.no_barcode && !codesOf(p).length && 'الباركود'].filter(Boolean); };
  const gaps = S.products.filter(p => (visible(p) || p.status === 'supply') && real(p)).map(p => [p, lack(p)]).filter(x => x[1].length).sort((a, b) => hot(a[0], b[0]));
  add('🟠', 'أصناف ناقصها معلومات', 'كل صنف مرة وحدة: افتحه، عبّي اللي مكتوب جنبه، واكبس حفظ. اللي بينباع أكثر بالأول', gaps.map(([p, x]) => ({ sku: p.sku, name: p.name, info: 'ناقص: ' + x.join('، '), count: x.length === 1 && x[0] === 'العدد' })), 'product');
  const day = ago(24), lastTob = moves.filter(m => m.reason === 'count' && S.products.find(p => p.sku === m.sku)?.category === 'tobacco').map(m => m.at).sort().pop();
  if (!lastTob || lastTob < day) add('🟠', 'جرد الدخان', 'المفروض كل يوم مع آخر الشفت', [{ name: lastTob ? `آخر جرد ${dtm(lastTob)}` : 'لسا ما انعمل', info: '' }], 'stock');
  add('🟠', 'فروقات جرد كبيرة (آخر 3 أيام)', 'عدّوها كمان مرة قبل ما تعتمدوها', countRows(moves, m => m.at > ago(72) && (boss() || byMe(m))).filter((c, i, all) => !all.slice(i + 1).some(x => x.m.sku === c.m.sku)).filter(c => !c.first && Math.abs(c.diff) >= 5).map(c => ({ sku: c.m.sku, name: c.name, info: `المفروض ${qtyFmt(c.was)}، انعدّ ${qtyFmt(c.m.counted)}` })), 'stock');
  add('🔴', 'شفت مفتوح من زمان', 'سكّروه وعدّوا الدرج', shifts.filter(s => !s.closedAt && s.openedAt < ago(16) && seesShift(s)).map(s => ({ name: s.userName, info: dtm(s.openedAt) })), 'shifts');
  add('🟡', 'أسعار بدها تأكيد', 'افتح الصنف، شوف السعر، واكبس حفظ. أي حدا فيكم بيقدر', S.products.filter(p => p.status === 'review_variant_price' && p.price_fils != null).map(item(p => (p.price_fils != null ? fmt(p.price_fils) : ''))), 'product');
  if (boss()) {
    add('🔴', 'سعر البيع أقل من الكلفة أو مثلها', 'راجع الكلفة أو السعر', goods.filter(p => !isHotDrink(p) && p.cost_fils > 0 && p.price_fils != null && p.price_fils <= p.cost_fils).map(item(p => `كلفة ${fmt(p.cost_fils)} · بيع ${fmt(p.price_fils)}`)), 'product');
    add('🔴', 'فرط: سعر السيجارتين أقل من الكلفة', 'كل بيعة سيجارتين من هالنوع خسارة. غيّر السعر من الصنف', goods.filter(p => isLoose(p) && p.pair_fils && p.cost_fils && p.pair_fils <= p.cost_fils * 2).map(item(p => `كلفة الثنتين ${fmt(p.cost_fils * 2)} · بيع ${fmt(p.pair_fils)}`)), 'product');
    add('🔴', 'شفتات فيها نقص بالدرج', 'افتح الشفت واكبس "تمت المحاسبة" لما تخلص', shifts.filter(s => s.closedAt && s.diffFils < 0 && !s.settled).sort((a, b) => b.closedAt.localeCompare(a.closedAt)).map(s => ({ shift: s.id, name: `${s.userName} · ${dtm(s.openedAt)}`, info: fmt(s.diffFils) })), 'shift');
    const set = [!S.users.some(u => u.active && u.alertsAll) && 'اختار مين بيوصله كل الحركات', !S.users.some(u => u.active && u.askName) && 'اختار الحساب المشترك اللي بيكتب اسمه ببداية الشفت'].filter(Boolean);
    add('🟠', 'إعداد الحسابات', 'من شاشة الحسابات، مرة وحدة', set.map(name => ({ name, info: '' })), 'users');
  }
  return out;
}
// Looked up in the shop's own data on 2026-12-28: [entered again as, the item it is, a word of the first name]
const TWINS = [['HF-0208', 'HF-0134', 'Dunhill'], ['HF-0159', 'HF-0064', 'Bubbly'], ['HF-0217', 'HF-0120', 'Dount'], ['HF-0230', 'HF-0097', 'ليز'], ['HF-0231', 'HF-0094', 'ليز'], ['HF-0201', 'HF-0024', 'العميد'], ['HF-0185', 'HF-0028', 'كرك'],
  ['HF-0175', 'HF-0031', 'يانسون'], ['HF-0176', 'HF-0033', 'زنجبيل'], ['HF-0178', 'HF-0032', 'بابونج'], ['HF-0179', 'HF-0034', 'زنجبيل'], ['HF-0181', 'HF-0035', 'كمون'], ['HF-0184', 'HF-0183', 'نسكاف']];
const LOST = [['HF-0102', '6251040000053', 'Cheezers'], ['HF-0104', '6253503863502', 'بوشار'], ['HF-0108', '6291003087202', 'ماجيستو'], ['HF-0119', '6253002404527', 'دونات']]; // typed 18-20 Dec, lost before barcodes were locked
const EXTRA = [['HF-0047', '762571500012', 'Freeze'], ['HF-0045', '6281058102081', 'Code Red'], ['HF-0018', '000040733357', 'Kent'], ['HF-0050', '5053990101573', 'Pringles'], ['HF-0083', '6224001600173', 'Rollana'], ['HF-0092', '6281036008244', 'Doritos'], ['HF-0093', '6281036008220', 'Doritos'], ['HF-0193', '6253807040289', 'كيفا']];
function linkPlan() {
  const get = (sku, w) => { const p = S.products.find(x => x.sku === sku); return p && visible(p) && !p.apart && (!w || p.name.includes(w)) ? p : null; };
  return { pairs: TWINS.map(([a, b, w]) => [get(a, w), get(b)]).filter(([a, b]) => a && b && a.price_fils != null && b.price_fils != null),
    codes: LOST.map(([s, c, w]) => [get(s, w), c]).filter(([p, c]) => p && !p.barcode && !p.no_barcode && !byCode(c)),
    extra: EXTRA.map(([s, c, w]) => [get(s, w), c]).filter(([p, c]) => p && !p.codes_ok && !byCode(c)) };
}
function linkCard(box, after) {
  const { pairs, codes, extra } = linkPlan(), pick = new Map(), more = new Set(); if (!pairs.length && !codes.length && !extra.length) { box.innerHTML = ''; return; }
  const about = p => [fmt(p.price_fils), codesOf(p).length ? 'عليه باركود' : 'بدون باركود', p.cost_fils != null && !isHotDrink(p) && `كلفة ${fmt(p.cost_fils)}`].filter(Boolean).join(' · ');
  box.innerHTML = `<details class="item" open><summary>🔗 <b>معلومات لقيناها وجاهزة تنشبك</b> <span class="badge num">${pairs.length + codes.length + extra.length}</span></summary>
    ${pairs.length ? '<p class="muted" style="font-size:.85rem">نفس الصنف مسجّل مرتين. بيضل واحد، وبيوصله الباركود والكلفة والعدد من الثاني. التسجيل القديم بيضل بالسجل. إذا واحد منهم مش صح، اختار "مختلفين".</p>' : ''}
    ${pairs.map(([a, b], i) => `<div class="item" data-pair="${i}"><b>${esc(b.name)}</b> <span class="muted">(${about(b)})</span><br>+ ${esc(a.name)} <span class="muted">(${about(a)})</span>
      <div class="seg" style="margin-top:6px">${[...new Set([a.price_fils, b.price_fils])].map(v => `<button type="button" data-v="${v}">${a.price_fils === b.price_fils ? 'نفس الصنف' : `نفس الصنف بـ ${fmt(v)}`}</button>`).join('')}<button type="button" data-v="no">مختلفين</button></div></div>`).join('')}
    ${codes.map(([p, c]) => `<div class="item">${esc(p.name)}: بيرجع باركوده <b class="num">${c}</b></div>`).join('')}
    ${extra.length ? `<p class="muted" style="font-size:.85rem">باركودات انكتبت من قبل ومش موجودة هلأ. إذا نفس الباركود اللي عالحبة، علّم عليه وبينضاف كباركود ثاني:</p>${extra.map(([p, c], i) => `<label class="item" style="display:flex;gap:8px;align-items:center"><input type="checkbox" data-x="${i}" style="width:auto"> <span>${esc(p.name)}: <b class="num">${c}</b></span></label>`).join('')}<button type="button" id="xno" style="width:100%">ولا واحد من الباقي، لا تسألني كمان</button>` : ''}
    <button type="button" class="btn-primary btn-big" id="lnk" style="margin-top:8px;width:100%">اشبكهم</button></details>`;
  const show = () => box.querySelectorAll('[data-pair]').forEach(d => d.querySelectorAll('[data-v]').forEach(b => b.setAttribute('aria-pressed', String(pick.get(+d.dataset.pair) === b.dataset.v))));
  pairs.forEach(([a, b], i) => { if (a.price_fils === b.price_fils) pick.set(i, String(b.price_fils)); }); show(); // two prices: only the owner knows which one is right
  box.onclick = async e => {
    const v = e.target.closest('[data-v]'); if (v) { pick.set(+v.closest('[data-pair]').dataset.pair, v.dataset.v); show(); return; }
    const x = e.target.closest('[data-x]'); if (x) { if (x.checked) more.add(+x.dataset.x); else more.delete(+x.dataset.x); return; }
    if (e.target.closest('#xno')) { await db.putMany(extra.filter((_, i) => !more.has(i)).map(([p]) => ({ store: 'products', value: { ...S.products.find(y => y.sku === p.sku), codes_ok: true, updatedAt: nowISO() } }))); await reload(); linkCard(box, after); return; }
    const btn = e.target.closest('#lnk'); if (!btn || btn.disabled) return;
    const add = extra.filter((_, i) => more.has(i));
    const go = pairs.map((p, i) => [...p, pick.get(i)]).filter(x => x[2]), wait = pairs.length - go.length, join = go.filter(x => x[2] !== 'no');
    if (!go.length && !codes.length && !add.length) { toast('اختار أول شو بدك تشبك', true); return; }
    if (!(await askPin('شبك المعلومات', `${join.length ? `${join.length} صنف مكرر بينضم للأصلي` : ''}${codes.length + add.length ? `${join.length ? '، و' : ''}${codes.length + add.length} باركود بيرجع` : ''}${wait ? `<br>${wait} بيستنوا لتختار سعرهم` : ''}`, 'اشبكهم'))) return;
    btn.disabled = true; await reload();
    const at = nowISO(), id = uuid(), moves = await db.all('stock_moves'), lv = await stockLevels(), ops = [], now = new Map(S.products.map(p => [p.sku, p]));
    const who_ = { shiftId: S.shift?.id ?? null, userId: S.user.id, userName: who() }, mv = (sku, qty, from) => ops.push({ store: 'stock_moves', value: { id: `${id}-${from}-${sku}`, at, sku, qty: +qty.toFixed(3), kind: 'merged', refId: id, ...who_ } });
    for (const [a0, b0, v] of go) {
      const a = now.get(a0.sku), b = now.get(b0.sku); if (!a || !b || !visible(a) || !visible(b)) continue;
      if (v === 'no') { ops.push({ store: 'products', value: { ...a, apart: true, updatedAt: at } }); continue; }
      const mine = moves.filter(m => m.sku === a.sku), last = lastCount(moves.filter(m => m.sku === b.sku)), own = lastCount(mine), brew = isHotDrink(a) && recipeOf(a).mat;
      // the last count of either one is the shelf as it was; only what moved after it joins
      const qty = brew ? 0 : last && !(own && own.at > last.at) ? mine.filter(m => m.at > last.at && m.reason !== 'count').reduce((t, m) => t + m.qty, 0) : lv.get(a.sku)?.known ? stockOf(mine) : 0, all = stockOf(mine);
      if (all) mv(a.sku, -all, 'a'); if (qty) mv(b.sku, qty, a.sku);
      const next = { ...carry(a, b), price_fils: Number(v), updatedAt: at }; now.set(b.sku, next);
      ops.push({ store: 'products', value: { ...a, status: 'inactive', merged_into: b.sku, updatedAt: at } }, { store: 'products', value: next }, logEvent('item_join', { sku: a.sku, name: a.name, into: b.sku, intoName: b.name, counted: +((lv.get(b.sku)?.qty || 0) + qty).toFixed(3) }));
      if (next.price_fils !== b.price_fils) ops.push(logEvent('product_edit', { sku: b.sku, before: { name: b.name, price_fils: b.price_fils }, after: { name: b.name, price_fils: next.price_fils } }));
    }
    for (const [p0, c] of codes) { const p = now.get(p0.sku); if (p && !p.barcode && !byCode(c)) ops.push({ store: 'products', value: { ...p, barcode: c, updatedAt: at } }, logEvent('barcode_link', { sku: p.sku, barcode: c })); }
    for (const [p0, c] of add) { const p = now.get(p0.sku); if (p && visible(p) && !byCode(c)) { const v = withCode(p, c); now.set(p.sku, v); ops.push({ store: 'products', value: { ...v, updatedAt: at } }, logEvent('barcode_link', { sku: p.sku, barcode: c, extra: true })); } }
    try { await db.putMany(ops); } catch (err) { btn.disabled = false; toast(`ما انحفظ إشي. جرّب كمان مرة (${errText(err)})`, true); return; }
    await reload(); if (S.screen === 'pos') renderGrid(); toast('انشبكت المعلومات'); after();
  };
}
async function adminTasks(body) {
  body.innerHTML = '<p class="muted">عم نفحص…</p>';
  await linkExpenses().catch(() => {});
  const tasks = await findTasks(); S.tasks = tasks.length; renderStrip();
  body.innerHTML = `<div id="tlink"></div><p class="muted">اللي ناقص أو شكله غلط. المهمة بتختفي لحالها لما تتصلّح. 🔴 مهم، 🟠 ناقص، 🟡 للتأكيد.</p>
    <div class="list">${tasks.map((t, i) => `<details class="item" data-task="${i}"><summary>${t.icon} <b>${t.title}</b> <span class="badge num">${t.rows.length}</span></summary>
      <p class="muted" style="font-size:.85rem">${t.how}</p>${t.rows.slice(0, 150).map((r, j) => `<button type="button" class="btn-ghost row" data-r="${j}" style="width:100%;text-align:start"><span>${esc(r.name)}</span><span class="num muted" style="flex:none">${esc(r.info)}</span></button>`).join('')}</details>`).join('') || '<p class="alert" style="border-color:var(--good)">✅ كل شي مزبوط، ما في إشي ناقص.</p>'}</div>`;
  if (boss()) linkCard(body.querySelector('#tlink'), () => adminTasks(body));
  body.lastElementChild.addEventListener('click', e => {
    const b = e.target.closest('[data-r]'); if (!b) return;
    const t = tasks[+b.closest('[data-task]').dataset.task], r = t.rows[+b.dataset.r], again = () => adminTasks(body);
    if (r.count) openAdmin('stock', r.name);
    else if (t.go === 'product') editProduct(S.products.find(p => p.sku === r.sku), again);
    else if (t.go === 'shift') shiftDetail(r.shift, again);
    else if (t.go) openAdmin(t.go, t.go === 'stock' && r.sku ? r.name : undefined);
  });
}
// The row under the top bar: tasks for everyone, alerts for owners.
function renderStrip() {
  const el = $('#strip'); if (!el || !S.user) return;
  el.innerHTML = `<button data-act="tasks">📋 المهام${S.tasks ? ` <b class="num">${S.tasks}</b>` : ''}</button><button data-act="transfer">💱 حوالة</button><button data-act="count">📦 الجرد</button><button data-act="shifts">🗓️ الشفتات</button>${boss() ? `<button data-act="alerts">🔔 تنبيهات${S.unseen ? ` <b class="num">${S.unseen}</b>` : ''}</button>` : ''}`;
}
let boardTimer = null;
function refreshBoard() { // after every change; waits a moment so selling is never slowed down
  clearTimeout(boardTimer);
  boardTimer = setTimeout(async () => { if (S.screen !== 'pos') return; try { await linkExpenses(); await realCupCost(); S.tasks = (await findTasks()).length; renderStrip(); } catch { /* next time */ } }, 1200);
}

/* ---------- where the business stands: what it owns now against the money put in ---------- */
async function positionCard(box) {
  const lv = await stockLevels(), live = await boxNow(), pos = { ...SHOP.position, ...(live.total != null ? { cashFils: live.total } : {}) };
  let stock = 0, noCost = 0, unknown = 0;
  for (const p of S.products) {
    const r = lv.get(p.sku); if (isHotDrink(p) || p.price_presets || !(visible(p) || p.status === 'supply')) continue;
    if (!r?.known) { unknown++; continue; }
    if (r.qty > 0) { if (p.cost_fils == null) noCost++; else stock += r.qty * p.cost_fils; }
  }
  stock = Math.round(stock);
  const debts = (await Promise.all(S.customers.map(c => customerBalance(c.id)))).reduce((a, b) => a + b, 0);
  const has = pos.capitalFils != null && pos.cashFils != null, net = has ? pos.cashFils + stock + debts - (pos.duesFils || 0) - pos.capitalFils : null;
  box.innerHTML = `<details class="item" ${has ? '' : 'open'}><summary><b>💼 وضع هُفهف</b> ${has ? unknown || noCost ? '<span class="muted">مش نهائي: بده جرد كامل</span>' : `<b class="num ${tone(net)}">${net >= 0 ? 'ربح' : 'خسارة'} ${fmt(Math.abs(net))}</b>` : '<span class="muted">عبّي رقمين وبينحسب</span>'}</summary>
    <form><div class="row"><div><label>اللي اندفع من جيوبكم (دينار)</label><input name="cap" inputmode="decimal" class="num" value="${pos.capitalFils != null ? fmt(pos.capitalFils) : ''}" autocomplete="off"></div>
      ${live.total != null ? '' : `<div><label>الكاش والكليك معكم هلأ</label><input name="cash" inputmode="decimal" class="num" value="${pos.cashFils != null ? fmt(pos.cashFils) : ''}" autocomplete="off"></div>`}</div>
      <label>عليكم وما اندفع (إيجار، مورّد)</label><input name="dues" inputmode="decimal" class="num" value="${pos.duesFils ? fmt(pos.duesFils) : ''}" autocomplete="off">
      <button class="btn-primary btn-big" style="margin-top:8px">احسب</button></form>
    <div class="kv" style="margin-top:8px">${live.total != null ? `<span>كاش</span><span class="num">${fmt(live.cash)}</span><span>بالبنك (كليك)</span><span class="num">${fmt(live.bank)}</span>` : `<span>كاش وكليك</span><span class="num">${pos.cashFils != null ? fmt(pos.cashFils) : '—'}</span>`}<span>بضاعة بالمخزون (بالكلفة)</span><span class="num">${fmt(stock)}</span>
      ${debts ? `<span>ديون إلكم</span><span class="num">${fmt(debts)}</span>` : ''}${pos.duesFils ? `<span>عليكم</span><span class="num">-${fmt(pos.duesFils)}</span>` : ''}<span>اللي اندفع من جيوبكم</span><span class="num">${pos.capitalFils != null ? '-' + fmt(pos.capitalFils) : '—'}</span></div>
    ${has && (unknown || noCost) ? `<p>الحساب بالموجود حالياً: <b class="num">${fmt(net)}</b></p>` : ''}
    ${pos.at && live.total == null ? `<p class="muted" style="font-size:.8rem">الكاش مكتوب ${dtm(pos.at)}. حدّثه قبل ما تعتمد على الرقم.</p>` : ''}
    ${unknown || noCost ? `<p class="alert">الرقم أقل من الحقيقة: ${[unknown && `${unknown} صنف عدده مش مسجّل`, noCost && `${noCost} صنف بدون كلفة`].filter(Boolean).join('، و')}.</p>` : ''}</details>`;
  box.querySelector('form').addEventListener('submit', async e => {
    const f = e.target, v = k => (f[k].value.trim() === '' ? null : parseJOD(f[k].value)), cap = v('cap'), cash = live.total != null ? live.total : v('cash'), dues = v('dues');
    if (cap === null || cash === null) { toast('اكتب المبلغين بالدينار', true); return; }
    const next = { ...SHOP, position: { capitalFils: cap, cashFils: cash, duesFils: dues || 0, at: nowISO() } };
    await db.putMany([{ store: 'meta', value: { key: 'shop', value: next } }]); SHOP = next; await positionCard(box); box.querySelector('details').open = true;
  });
}

/* ---------- count sheet as an Excel file: always today's items, sections and expected numbers ---------- */
const SHEET = ['رقم الصنف', 'الباركود', 'باركود ثاني', 'الصنف', 'القسم', 'الوحدة', 'سعر التكلفة', 'سعر البيع', 'الموجود', 'المفروض', 'الفرق', 'قيمة الموجود بالكلفة', 'آخر عدّ', 'وقته', 'دخل بعده', 'طلع بعده', 'فرق آخر 24 ساعة', 'ملاحظات', 'أصل الباركود', 'أصل الاسم', 'أصل القسم', 'أصل التكلفة', 'أصل البيع'];
const jod = f => (f != null ? f / 1000 : null);
// Every item with everything known about it. Yellow cells are for the shop to fill; the hidden columns at the end keep what was
// there when the sheet was made, so only what somebody really changed is written back.
async function exportCount(counts) {
  await reload();
  const lv = await stockLevels(), fl = await stockFlow(), own = boss(); // a cost already entered is for the owner only
  const rows = [['ورقة جرد هُفهف', null, null, dtm(nowISO()), who(), ...Array(13).fill(null), nowISO()],
    [`عبّوا الخانات الصفرا بس. خانة فاضية = ما بيتغيّر إشي. الباركود اللي مش موجود فاضي عشان تعبّوه. البن: أكياس الربع المسكّرة بس. صنف جديد: بآخر الورقة بدون رقم.${own ? '' : ' الكلفة المسجّلة ما بتطلع بهالحساب.'}`], SHEET], bold = new Set([0, 2]);
  const put = (p, catLabel) => {
    const r = lv.get(p.sku), x = fl.get(p.sku), n = rows.length + 1, can = canCount(p), typed = can ? parseCount(counts?.get(p.sku)?.text) : null, must = can && r?.known ? +r.qty.toFixed(3) : null, cost = own ? jod(p.cost_fils) : null, price = p.status === 'supply' ? null : jod(p.price_fils);
    const d = must != null && typed != null ? near(p, +(typed - must).toFixed(3)) : '', diff = isBean(p) ? `IF(ABS(I${n}-J${n})<1,0,I${n}-J${n})` : `I${n}-J${n}`;
    const note = [isHotDrink(p) && !can && 'بينعدّ من مادته', p.price_presets && 'سعره متغيّر', isBean(p) && 'أكياس ربع مسكّرة بس', ['inactive', 'inactive_planned'].includes(p.status) && 'موقوف', p.cost_fils == null && !isHotDrink(p) && 'بدون كلفة', p.price_fils == null && p.status !== 'supply' && !p.price_presets && 'بدون سعر', !p.barcode && p.status !== 'supply' && !isHotDrink(p) && 'بدون باركود', price != null && cost != null && cost > price && 'الكلفة أعلى من البيع'].filter(Boolean).join('، ');
    rows.push([p.sku, p.barcode || null, (p.more_barcodes || []).join(' / ') || null, p.name, catLabel, unitOf(p), cost, price, typed ?? null, must, { f: `IF(OR(I${n}="",J${n}=""),"",${diff})`, v: d },
      own ? { f: `IF(OR(I${n}="",G${n}=""),"",I${n}*G${n})`, v: typed != null && cost != null ? +(typed * cost).toFixed(3) : '' } : null,
      x?.last?.counted ?? null, x?.last ? dtm(x.last.at) : null, can ? x?.in || null : null, can ? x?.out || null : null, near(p, x?.off ?? null), note || null, p.barcode || null, p.name, catLabel, cost, price]);
  };
  const off = p => ['inactive', 'inactive_planned'].includes(p.status);
  for (const g of countSections(S.products.filter(p => !off(p)))) { bold.add(rows.length); rows.push([g.name]); for (const p of g.items) put(p, g.name); }
  const last = rows.length;
  if (own) { bold.add(rows.length); rows.push([null, null, null, null, null, null, null, null, null, null, 'المجموع', { f: `SUM(L4:L${last})`, v: +rows.slice(3).reduce((a, r) => a + (r[11]?.v || 0), 0).toFixed(3) }]); }
  bold.add(rows.length); rows.push(['أصناف جديدة (اكتبوا الاسم والقسم والأسعار والعدد)']);
  for (let k = 0; k < 25; k++) rows.push(Array(18).fill(null));
  const stopped = S.products.filter(off); if (stopped.length) { bold.add(rows.length); rows.push(['موقوف (للعلم)']); for (const p of stopped) put(p, catName(p.category)); }
  const name = `hufhuf-jard-${dayOf(nowISO())}.xlsx`, type = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
  const blob = new Blob([writeSheet('الجرد', rows, { widths: [13, 17, 17, 30, 13, 10, 12, 11, 11, 11, 9, 13, 9, 18, 9, 9, 11, 26, 5, 5, 5, 5, 5], bold, head: 3, text: new Set([1, 2]), fill: new Set([1, 2, 3, 4, 6, 7, 8]), hide: new Set([18, 19, 20, 21, 22]) })], { type }), file = new File([blob], name, { type });
  if (IS_IOS && navigator.canShare?.({ files: [file] })) { try { await navigator.share({ files: [file] }); return; } catch (e) { if (e.name === 'AbortError') return; } }
  download(name, blob, type); toast('نزل ملف الجرد');
}
const isService = p => /^\s*حوال[ةه]/.test(p?.name || '');
const canCount = p => !isService(p) && !['inactive', 'inactive_planned'].includes(p.status) && !p.price_presets && !(isHotDrink(p) && (/قهوة|^كاسة/.test(p.name) || recipeOf(p).mat));
// The filled sheet → what it would change. Nothing is written here.
async function planBaseline(d) {
  await reload();
  const errors = [], notes = [], items = [], fresh = [], seen = new Set(), codes = new Map(S.products.filter(p => !p.merged_into).flatMap(p => codesOf(p).map(c => [codeKey(c), p.sku])));
  const secs = new Map([...pickCats().map(c => [norm(c.name), c.id]), [norm('مواد للقهوة'), 'supply']]);
  const money = (v, cost) => (v == null ? undefined : typeof v === 'number' ? (v >= 0 ? Math.round(v * 1000) : null) : cost ? parseCost(v) : parseJOD(v));
  for (const g of d.rows) {
    const p = g.sku && S.products.find(x => x.sku === g.sku), at = `سطر ${g.r}${g.name ? ` (${g.name})` : ''}`, bad = t => errors.push(`${at}: ${t}`);
    if (g.sku && !p) { if (g.name || g.count != null) bad(`رقم الصنف ${g.sku} مش معروف`); continue; }
    if (!p && !g.name) { if ([g.count, g.cost, g.price, g.barcode].some(v => v != null)) bad('ناقص اسم الصنف'); continue; }
    if (p && seen.has(p.sku)) { bad('مكرر بالورقة'); continue; } if (p) seen.add(p.sku);
    const o = g.o, was = p || {}, next = {}, moved = (v, old) => v != null && v !== (old ?? null);
    const cost = money(g.cost, true), price = money(g.price); if (cost === null) bad('سعر التكلفة مش رقم صحيح'); if (price === null) bad('سعر البيع مش رقم صحيح');
    if (cost != null && moved(cost, money(o.cost)) && cost !== was.cost_fils) next.cost_fils = cost;
    if (price != null && was.status !== 'supply' && !was.price_presets && moved(price, money(o.price)) && price !== was.price_fils) next.price_fils = price;
    if (p && ((g.cost == null && o.cost != null) || (g.price == null && o.price != null) || (!g.barcode && o.barcode))) notes.push(`${at}: في خانة انمسحت، بيضل القديم`);
    const cat = g.cat == null ? undefined : secs.get(norm(g.cat)); if (g.cat != null && !cat && (!p || moved(g.cat, o.cat))) bad(`القسم "${g.cat}" مش موجود`);
    if (p && cat && cat !== 'supply' && moved(g.cat, o.cat) && was.status !== 'supply' && cat !== was.category) { next.category = cat; next.department = DEPT_OF(cat); }
    if (p && g.name && moved(g.name, o.name) && g.name !== was.name) { const t = sameName(g.name); if (t && t.sku !== p.sku) bad(`الاسم موجود عند صنف ثاني`); else next.name = g.name; }
    const add = [];
    for (const c0 of [g.barcode, ...(g.more || [])].filter(Boolean)) {
      const c = cleanCode(c0), k = codeKey(c), owner = codes.get(k); if (p && hasCode(p, c)) continue;
      if (/e\+/i.test(c) || c.length < 3) { bad(`الباركود "${c}" مش واضح. خلي الخانة نص`); continue; }
      if (owner && owner !== (p?.sku ?? at)) { bad(`الباركود ${c} موجود عند ${S.products.find(x => x.sku === owner)?.name ?? owner}`); continue; }
      if (!add.includes(c)) { codes.set(k, p?.sku ?? at); add.push(c); }
    }
    if (add.length && was.barcode) notes.push(`${at}: الباركود الأول بيضل، والجديد بينزاد ثاني`);
    let count; if (g.count != null) {
      count = typeof g.count === 'number' ? g.count : parseCount(g.count);
      if (count == null || count < 0) { bad(`العدد "${g.count}" مش رقم صحيح`); count = undefined; }
      else if (p && !canCount(p)) { bad(isHotDrink(p) ? 'هالمشروب بينعدّ من مادته، فضّي العدد' : 'صنف موقوف أو سعره متغيّر، فضّي العدد'); count = undefined; }
      else if (p && isBean(p) && !Number.isInteger(count)) { bad('أكياس الربع المسكّرة بس، رقم كامل'); count = undefined; }
      else if (p && !isBean(p) && !isKiloItem(p) && !Number.isInteger(count)) bad(`العدد ${count} لازم يكون رقم كامل`);
    }
    const c1 = next.cost_fils ?? was.cost_fils, p1 = next.price_fils ?? was.price_fils; if (c1 != null && p1 != null && was.status !== 'supply' && c1 > p1) notes.push(`${at}: الكلفة ${fmt(c1)} أعلى من البيع ${fmt(p1)}`);
    if (!p) {
      if (sameName(g.name)) { bad('هالاسم موجود عندك من قبل. عبّي سطره الأصلي'); continue; }
      if (!cat) { if (g.cat == null) bad('اكتب القسم'); continue; } if (cat !== 'supply' && price == null) { bad('اكتب سعر البيع'); continue; }
      fresh.push({ name: g.name, cat, price: cat === 'supply' ? null : price, cost: cost ?? null, add, count }); continue;
    }
    items.push({ p, next, add, count });
  }
  const doubles = fresh.map(f => norm(f.name)).filter((n, i, a) => a.indexOf(n) !== i); if (doubles.length) errors.push('في صنف جديد مكتوب مرتين');
  return { errors, notes, items, fresh };
}
function openBaseline(after) {
  const input = document.createElement('input'); input.type = 'file'; input.accept = '.xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'; input.id = 'basefile'; input.hidden = true;
  document.getElementById('basefile')?.remove(); document.body.append(input); // iPhone needs it in the page
  input.onchange = async () => {
    const file = input.files[0]; input.remove(); if (!file) return;
    let d, plan; const buf = await file.arrayBuffer();
    try { d = await readCount(buf); plan = await planBaseline(d); } catch (e) { toast(/[\u0600-\u06FF]/.test(e.message) ? e.message : 'ما قدرت أقرا الملف', true); return; }
    showBaseline(d, plan, [...new Uint8Array(await crypto.subtle.digest('SHA-256', buf))].slice(0, 8).map(b => b.toString(16).padStart(2, '0')).join(''), after);
  };
  input.click();
}
async function showBaseline(d, { errors, notes, items, fresh }, hash, after) {
  const counted = [...items, ...fresh].filter(x => x.count != null), left = S.products.filter(canCount).filter(p => !items.some(x => x.p.sku === p.sku && x.count != null));
  const costOf = x => x.next?.cost_fils ?? (x.p ? x.p.cost_fils : x.cost), cost = counted.reduce((a, x) => a + Math.round(x.count * (costOf(x) ?? 0)), 0), noCost = counted.filter(x => x.count && costOf(x) == null);
  const edited = fresh.length + items.filter(x => Object.keys(x.next).length || x.add.length).length;
  if (!errors.length && !counted.length) { if (!edited) { toast('ما في إشي معبّى بالملف. عبّوا خانة "الموجود"', true); return; } notes.unshift('ما في أعداد بالملف، فالمخزون ما بيتغيّر'); }
  const again = (await db.all('events')).find(e => e.type === 'baseline' && e.data.file === hash), li = (t, a) => (a.length ? `<details style="margin-top:6px"><summary>${t}: <b>${a.length}</b></summary>${a.map(x => `<div class="muted" style="font-size:.85rem">${x}</div>`).join('')}</details>` : '');
  const ch = (k, label) => items.filter(x => k in x.next).map(x => `${esc(x.p.name)}: ${label(x.p[k])} ← <b>${label(x.next[k])}</b>`), m$ = v => (v != null ? fmt(v) : 'فاضي');
  const back = openModal(`<h2>${counted.length || errors.length ? '📌 تثبيت الجرد كنقطة بداية' : '📥 معلومات من ملف'} ${closeBtn}</h2>
    ${errors.length ? `<div class="warn"><p><b>${errors.length} غلط لازم يتصلّح بالملف أول. ما انحفظ إشي:</b></p>${errors.slice(0, 60).map(e => `<p>${esc(e)}</p>`).join('')}</div>` : `
    ${again ? `<p class="alert">هالملف تثبّت من قبل (${dtm(again.at)}).</p>` : ''}
    <div class="item" ${counted.length ? '' : 'hidden'}><b>${counted.length} صنف معدود</b> · ${qtyFmt(+counted.reduce((a, x) => a + x.count, 0).toFixed(3))} وحدة<br>راس المال بالكلفة: <b class="num">${fmt(cost)}</b>${noCost.length ? `<br><span class="down">${noCost.length} صنف بدون كلفة ومش داخل بالرقم</span>` : ''}</div>
    ${li('سعر بيع بيتغيّر', ch('price_fils', m$))}${li('كلفة بتتغيّر', ch('cost_fils', m$))}${li('باركود جديد', [...items, ...fresh].filter(x => x.add.length).map(x => `${esc(x.p?.name ?? x.name)}: <span class="num">${x.add.map(esc).join('، ')}</span>`))}${li('اسم بيتغيّر', ch('name', esc))}${li('قسم بيتغيّر', ch('category', catName))}${li('صنف جديد', fresh.map(f => esc(f.name)))}
    ${li('بدون كلفة', noCost.map(x => esc(x.p?.name ?? x.name)))}${li('ما انعدّ بالملف، بيضل عدده الحالي', counted.length ? left.map(p => esc(p.name)) : [])}${li('انتبه', notes.map(esc))}
    <form id="bf"><div ${counted.length ? '' : 'hidden'}><label>متى خلص العدّ؟ (اللي انباع بعده بينخصم لحاله)</label><div class="row"><input name="bt" type="datetime-local" ${counted.length ? 'required' : ''} style="flex:1"><button type="button" id="bnow" style="flex:none">هلأ</button></div></div>
    <p class="warn" hidden></p><button class="btn-primary btn-big" style="margin-top:12px;width:100%">${counted.length ? 'ثبّت' : 'احفظ المعلومات'}</button></form>`}`, m => {
    const f = m.querySelector('#bf'); if (!f) return;
    const local = t => new Date(t - new Date(t).getTimezoneOffset() * 6e4).toISOString().slice(0, 16);
    m.querySelector('#bnow').onclick = () => { f.bt.value = local(Date.now()); };
    f.addEventListener('submit', async e => {
      e.preventDefault(); const btn = f.querySelector('.btn-primary'), say = t => { const w = f.querySelector('.warn'); w.hidden = false; w.textContent = t; }; if (btn.disabled) return;
      const typed = counted.length ? new Date(f.bt.value).getTime() : Date.now(), t = Math.min(typed + 59999, Date.now()); if (!typed || typed > Date.now() + 6e4) return say('الوقت لازم يكون قبل هلأ');
      if (counted.length && d.at && t < Date.parse(d.at) - 6e4) return say(`الورقة نزلت ${dtm(d.at)}، فالعدّ لازم يكون بعدها`);
      if (!(await (counted.length ? askPin('تثبيت نقطة البداية', `${counted.length} صنف، بالكلفة <b class="num">${fmt(cost)}</b>. الأرقام القديمة بتضل بالسجل.`, 'ثبّت') : askPin('حفظ المعلومات', `${edited} صنف بيتعدّل. المخزون ما بيتغيّر.`, 'احفظ')))) return;
      btn.disabled = true;
      try {
        await reload(); const at = new Date(t).toISOString(), now = nowISO(), moves = await db.all('stock_moves'), id = uuid(), ops = [], used = S.products.map(p => p.sku); let units = 0, newer = 0;
        const count = (sku, n) => { const mine = moves.filter(v => v.sku === sku); if ((lastCount(mine)?.at || '') > at) newer++; units += n; ops.push({ store: 'stock_moves', value: { id: `${id}-${sku}`, at, sku, qty: +(n - stockOf(mine.filter(v => v.at <= at))).toFixed(3), reason: 'count', counted: n, base: id, shiftId: S.shift?.id ?? null, userId: S.user.id, userName: who() } });
          for (const j of mine.filter(v => v.kind === 'merged' && v.at > at)) {
            const other = S.products.filter(p => p.merged_into === sku).map(p => p.sku), since = moves.filter(v => other.includes(v.sku) && v.kind !== 'merged' && v.reason !== 'count' && v.at > at && v.at <= j.at).reduce((a, v) => a + v.qty, 0), fix = +(since - j.qty).toFixed(3);
            if (fix) ops.push({ store: 'stock_moves', value: { id: `${id}-${sku}-${j.id}`, at: j.at, sku, qty: fix, kind: 'merged', refId: id, userId: S.user.id, userName: who() } });
          } };
        for (const x of items) {
          if (Object.keys(x.next).length || x.add.length) {
            const cur = S.products.find(p => p.sku === x.p.sku); let v = { ...cur, ...x.next }; for (const c of x.add) v = withCode(v, c); v.updatedAt = now;
            const pick = p => ({ name: p.name, price_fils: p.price_fils, cost_fils: p.cost_fils ?? null, barcode: p.barcode, more: p.more_barcodes });
            ops.push({ store: 'products', value: v }, logEvent('product_edit', { sku: cur.sku, from: 'baseline', before: pick(cur), after: pick(v) }));
          }
          if (x.count != null) count(x.p.sku, x.count);
        }
        for (const x of fresh) {
          const sku = nextSku(used); used.push(sku); const cat = x.cat === 'supply' ? 'other' : x.cat;
          ops.push({ store: 'products', value: { sku, name: x.name, category: cat, department: DEPT_OF(cat), price_fils: x.price, cost_fils: x.cost, barcode: x.add[0] || null, ...(x.add.length > 1 ? { more_barcodes: x.add.slice(1) } : {}), status: x.cat === 'supply' ? 'supply' : 'confirmed', units_per_pack: null, parent_sku: null, updatedAt: now } }, logEvent('product_add', { sku, from: 'baseline', before: null, after: { name: x.name, price_fils: x.price, barcode: x.add[0] || null } }));
          if (x.count != null) count(sku, x.count);
        }
        if (counted.length) ops.push(logEvent('baseline', { id, file: hash, at, counted: counted.length, units: +units.toFixed(3), costFils: cost, noCost: noCost.length }));
        await db.putMany(ops); await reload(); closeModal(back); after?.(); if (S.screen === 'pos') renderGrid();
        toast(!counted.length ? `انحفظ: ${edited} صنف` : `تثبّت الجرد: ${counted.length} صنف${newer ? `. ${newer} صنف انعدّ بعد هالوقت وبيضل عدده الأحدث` : ''}`);
      } catch (err) { btn.disabled = false; say(`ما انحفظ إشي. جرّب كمان مرة (${errText(err)})`); }
    });
  });
}

/* ---------- the cost book (owner) ----------
   One line per item: what one piece cost the last time, when, from whom, and what it cost before. It is not a copy: the number is the
   item's own cost, so a purchase, a count sheet or a change here updates it everywhere. The history comes from the purchases and the log. */
const inBook = p => !p.merged_into && !/^inactive/.test(p.status) && !isService(p) && !isLoose(p) && p.category !== 'tobacco_loose' && !(isHotDrink(p) && (/قهوة/.test(p.name) || isMix(p) || recipeOf(p).mat));
async function costBook() {
  const [buys, ev] = await Promise.all([db.all('purchases'), db.all('events')]), h = new Map(), add = (sku, x) => { if (h.has(sku)) h.get(sku).push(x); else h.set(sku, [x]); };
  for (const b of buys) if (!b.voidedAt && !b.legacy) for (const l of b.lines) if (l.sku && l.qty > 0 && l.totalFils > 0) add(l.sku, { at: b.at, fils: Math.round(l.totalFils / l.qty), qty: l.qty, supplier: b.supplier, buy: true });
  for (const e of ev) { const a = e.data?.after?.cost_fils; if (a != null && a !== (e.data.before?.cost_fils ?? null)) add(e.data.sku, { at: e.at, fils: a, by: e.userName }); }
  const out = new Map();
  for (const p of S.products) {
    const x = (h.get(p.sku) || []).sort((a, b) => a.at.localeCompare(b.at)), cur = p.cost_fils ?? null, i = x.findLastIndex(y => y.fils === cur);
    let j = i; while (j > 0 && x[j - 1].fils === cur) j--; // since when it has been this number
    out.set(p.sku, { cur, src: x.slice(0, i + 1).findLast(y => y.fils === cur && y.buy) || x[i] || null, buy: x.findLast(y => y.buy) || null, prev: i < 0 ? x.at(-1) || null : x.slice(0, j).at(-1) || null });
  }
  return out;
}
function costNote(r, p) {
  const buy = b => `آخر شراء <b>${dayOf(b.at)}</b> · ${qtyFmt(b.qty)} ${unitOf(p)}${b.supplier ? ` · ${esc(b.supplier)}` : ''}`, parts = [];
  if (r.cur == null) parts.push('<span class="warn">بدون كلفة</span>');
  if (r.buy) parts.push(buy(r.buy) + (r.cur != null && r.buy.fils !== r.cur ? ` بـ <span class="num">${fmt(r.buy.fils)}</span>` : ''));
  else if (r.src) parts.push(`انكتبت ${dayOf(r.src.at)}${r.src.by ? ` · ${esc(r.src.by)}` : ''}`);
  if (r.cur != null && r.prev && r.prev.fils !== r.cur) parts.push(`قبلها <span class="num">${fmt(r.prev.fils)}</span> ${r.cur > r.prev.fils ? '<b class="down">▲ غليت</b>' : '<b class="up">▼ رخصت</b>'}`);
  if (p.price_fils != null && p.status !== 'supply' && !isHotDrink(p)) parts.push(`بيع <span class="num">${fmt(p.price_fils)}</span>${r.cur != null ? ` · ربح <b class="num ${tone(p.price_fils - r.cur)}" dir="ltr">${fmt(p.price_fils - r.cur)}</b>` : ''}`);
  return parts.join(' · ');
}
async function adminCosts(body) {
  if (!boss()) return;
  let book = await costBook(), filter = 'all', q = '';
  const items = () => S.products.filter(inBook), lack = () => items().filter(p => p.cost_fils == null);
  body.innerHTML = `<p class="muted" style="font-size:.85rem">كلفة الحبة الوحدة من آخر مرة. بتتحدّث لحالها مع كل شراء. غيّر أي رقم وبينحفظ لحاله. بتقدر تكتب سعر العلبة / عدد الحبات، مثلاً <b class="num" dir="ltr">9.850/24</b>.</p>
    <div class="row"><input type="search" id="cbq" placeholder="ابحث عن صنف" autocomplete="off"></div>
    <div class="seg" id="cbf" style="margin-top:8px"></div>
    <div class="row"><button type="button" id="cbx">📤 نزّل الملف إكسل</button><button type="button" id="cbi">📥 دخّل كلف من ملف</button></div>
    <div class="list" id="cbl"></div>`;
  const list = body.querySelector('#cbl'), tabs = () => { body.querySelector('#cbf').innerHTML = [['all', `الكل (${items().length})`], ['none', `بدون كلفة (${lack().length})`], ['buy', 'المشتريات الأخيرة']].map(([k, t]) => `<button type="button" data-k="${k}" aria-pressed="${k === filter}">${t}</button>`).join(''); };
  const row = p => `<div class="item" data-row="${p.sku}"><div style="display:flex;gap:10px;align-items:center"><b style="flex:1;min-width:0">${esc(p.name)}</b><span data-ok class="up" hidden>✓ انحفظ</span><input class="num" data-c="${p.sku}" inputmode="text" dir="ltr" autocomplete="off" aria-label="كلفة ${esc(p.name)}" placeholder="الكلفة" value="${p.cost_fils != null ? fmt(p.cost_fils) : ''}" style="width:112px;flex:none;font-size:1.15rem;font-weight:800;text-align:center"></div><div class="muted" data-note style="font-size:.8rem;margin-top:4px">${costNote(book.get(p.sku), p)}</div></div>`;
  const draw = () => {
    let a = filter === 'none' ? lack() : items(); if (q) a = findItems(a, q, p => p.name, p => hasCode(p, q));
    else if (filter === 'buy') a = a.filter(p => book.get(p.sku).buy).sort((x, y) => book.get(y.sku).buy.at.localeCompare(book.get(x.sku).buy.at));
    else a = [...a].sort((x, y) => (x.cost_fils != null) - (y.cost_fils != null));
    tabs(); list.innerHTML = a.map(row).join('') || `<p class="muted">${filter === 'none' && !q ? 'كل الأصناف إلها كلفة ✓' : 'ما لقينا إشي'}</p>`;
  };
  const save = async i => {
    const sku = i.dataset.c, cur = await db.get('products', sku); if (!cur) return;
    const old = cur.cost_fils ?? null, back = () => { i.value = old != null ? fmt(old) : ''; }, v = i.value.trim();
    if (!v) { if (old != null) { back(); toast('الكلفة المحفوظة ما بتنمسح. اكتب الرقم الجديد مكانها', true); } return; }
    const fils = parseCost(v); if (fils === null) { toast(`"${v}" مش رقم صحيح. مثلاً 0.200 أو 4.800/24`, true); i.focus(); return; }
    i.value = fmt(fils); if (fils === old) return;
    try { await db.putMany([{ store: 'products', value: { ...cur, cost_fils: fils, updatedAt: nowISO() } }, logEvent('product_edit', { sku, from: 'costs', before: { cost_fils: old }, after: { cost_fils: fils } })]); }
    catch { toast('ما انحفظ. جرّب كمان مرة', true); return; }
    await reload(); book = await costBook(); if (S.screen === 'pos') renderGrid(); tabs();
    const p = S.products.find(x => x.sku === sku), r = i.closest('[data-row]'), ok = r.querySelector('[data-ok]'); r.querySelector('[data-note]').innerHTML = costNote(book.get(sku), p) + (p.price_fils != null && p.status !== 'supply' && !isHotDrink(p) && fils >= p.price_fils ? ' · <span class="warn">الكلفة مش أقل من البيع، تأكد</span>' : '');
    ok.hidden = false; setTimeout(() => { ok.hidden = true; }, 2500);
  };
  list.addEventListener('change', e => { if (e.target.dataset.c) save(e.target); });
  list.addEventListener('keydown', e => { if (e.key !== 'Enter' || !e.target.dataset.c) return; e.preventDefault(); const all = [...list.querySelectorAll('[data-c]')], n = all[all.indexOf(e.target) + 1]; if (n) n.focus(); else e.target.blur(); });
  body.querySelector('#cbq').addEventListener('input', e => { q = e.target.value.trim(); draw(); });
  body.querySelector('#cbf').addEventListener('click', e => { const b = e.target.closest('[data-k]'); if (b) { filter = b.dataset.k; draw(); } });
  body.querySelector('#cbx').onclick = () => exportCosts();
  body.querySelector('#cbi').onclick = () => openBaseline(async () => { book = await costBook(); draw(); });
  draw();
}
// The same book as an Excel file. Filled in and given back through the button above, only the changed cells are saved.
async function exportCosts() {
  await reload(); const book = await costBook(), bold = new Set([0, 2]);
  const rows = [['مرجع أسعار هُفهف', null, null, dtm(nowISO()), who()], ['غيّروا خانة "سعر التكلفة" بس، وارجعوا دخّلوا الملف من نفس الشاشة. خانة فاضية = ما بيتغيّر إشي.'],
    ['رقم الصنف', 'الباركود', 'باركود ثاني', 'الصنف', 'القسم', 'سعر التكلفة', 'سعر البيع', 'الربح بالحبة', 'آخر شراء', 'كم انشرى', 'المورّد', 'التكلفة اللي قبلها', 'الموجود', 'أصل الباركود', 'أصل الاسم', 'أصل القسم', 'أصل التكلفة', 'أصل البيع']];
  for (const g of countSections(S.products.filter(inBook))) { bold.add(rows.length); rows.push([g.name]);
    for (const p of g.items) { const r = book.get(p.sku), price = p.status === 'supply' ? null : jod(p.price_fils), cost = jod(p.cost_fils), n = rows.length + 1;
      rows.push([p.sku, p.barcode || null, (p.more_barcodes || []).join(' / ') || null, p.name, g.name, cost, price, { f: `IF(OR(F${n}="",G${n}=""),"",G${n}-F${n})`, v: cost != null && price != null && !isHotDrink(p) ? +(price - cost).toFixed(3) : '' }, r.buy ? dayOf(r.buy.at) : null, r.buy ? r.buy.qty : null, r.buy?.supplier || null, r.prev && r.prev.fils !== r.cur ? jod(r.prev.fils) : null, null, p.barcode || null, p.name, g.name, cost, price]); } }
  const name = `hufhuf-asaar-${dayOf(nowISO())}.xlsx`, type = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
  const blob = new Blob([writeSheet('مرجع الأسعار', rows, { widths: [13, 17, 15, 32, 13, 12, 11, 12, 13, 10, 18, 15, 5, 5, 5, 5, 5, 5], bold, head: 3, text: new Set([1, 2]), fill: new Set([5]), hide: new Set([12, 13, 14, 15, 16, 17]) })], { type }), file = new File([blob], name, { type });
  if (IS_IOS && navigator.canShare?.({ files: [file] })) { try { await navigator.share({ files: [file] }); return; } catch (e) { if (e.name === 'AbortError') return; } }
  download(name, blob, type); toast('نزل ملف الأسعار');
}

function countSections(list = S.products.filter(canCount)) {
  const g = pickCats().map(c => ({ id: c.id, name: c.name, items: list.filter(p => p.status !== 'supply' && p.category === c.id) }));
  const known = new Set(g.map(x => x.id)); g.find(x => x.id === 'other').items.push(...list.filter(p => p.status !== 'supply' && !known.has(p.category)));
  g.push({ id: 'supply', name: 'مواد للقهوة', items: list.filter(p => p.status === 'supply') });
  return g.filter(x => x.items.length);
}

/* ---------- who did what (change log) ---------- */
const EVENT_NAME = {
  linked: '🔗 مصروف انضاف للمخزون',
  draft_clear: '🗑️ مسح إدخال قبل الحفظ', baseline: '📌 نقطة بداية للجرد',
  pack_open: '🚬 فتح باكيت للفرط', pack_unopen: 'إلغاء فتح باكيت', shift_open: '🟢 فتح شفت', shift_close: '🔴 سكّر شفت', shift_settle: '✅ محاسبة شفت', user_flag: 'إعداد حساب', purchase_void: 'إلغاء مشتريات', sale_edit: '✏️ تعديل فاتورة بيع', purchase_edit: '✏️ تعديل مشتريات', shift_edit: '✏️ تعديل جرد شفت', expense_void: 'إلغاء مصروف', expense_edit: '✏️ تعديل مصروف', transfer: '💱 حوالة', transfer_edit: '✏️ تعديل حوالة', transfer_void: 'إلغاء حوالة', box_set: '💰 أرقام الكاش والبنك', login: 'دخول', void: '❌ إلغاء فاتورة', gift: '🎁 هدية', price_override: 'تعديل سعر بالبيع',
  credit_sale: 'بيع بالدين', collection: 'تحصيل دين', purchase: '🛒 مشتريات', expense: '🧾 مصروف', stock_count: '📦 جرد',
  product_edit: '✏️ تعديل صنف', product_add: '➕ صنف جديد', barcode_link: '🏷️ ربط باركود', restore_from_log: '♻️ استرجاع من السجل', item_join: '🔗 دمج صنفين',
  legacy_import: '📥 أرقام الأيام الأولى', shop_settings: '⚙️ إعدادات المحل', category_edit: '🗂️ تعديل قسم', category_move: '🗂️ نقل أصناف', user_add: 'حساب جديد', user_pin_change: 'تغيير رقم سري',
  user_rename: 'تغيير اسم', user_role: 'تغيير صلاحية', user_toggle: 'إيقاف/تفعيل حساب', customer_add: 'زبون دين جديد', customer_toggle: 'إيقاف/تفعيل زبون', owner_created: 'إنشاء المالك',
};
function eventText(e) {
  const d = e.data || {}, nm = sku => esc(S.products.find(p => p.sku === sku)?.name ?? sku ?? '');
  const ch = (a, b, k, f = x => x ?? '—') => a && b && k in b && (a[k] ?? null) !== (b[k] ?? null) ? `${f(a[k])} ← ${f(b[k])}` : '';
  const money = v => (v != null ? fmt(v) : '—');
  switch (e.type) {
    case 'product_edit': case 'product_add': return `${nm(d.sku)}${d.from === 'stock_count' ? ' (من الجرد)' : d.from === 'purchase' ? ' (من المشتريات)' : d.from === 'costs' ? ' (من مرجع الأسعار)' : ''}: ${[ch(d.before, d.after, 'barcode') && 'باركود ' + ch(d.before, d.after, 'barcode'), ch(d.before, d.after, 'price_fils', money) && 'سعر ' + ch(d.before, d.after, 'price_fils', money), ch(d.before, d.after, 'cost_fils', money) && 'تكلفة ' + ch(d.before, d.after, 'cost_fils', money)].filter(Boolean).join('، ') || (d.after ? `سعر ${money(d.after.price_fils)}${d.after.barcode ? '، باركود ' + esc(d.after.barcode) : ''}` : '')}`;
    case 'barcode_link': return `${nm(d.sku)}: ${esc(d.barcode)}${d.extra ? ' (باركود ثاني)' : ''}${d.previous ? ` (كان ${esc(d.previous)})` : ''}`;
    case 'item_join': return `${esc(d.name)} ← ${esc(d.intoName)} (العدد ${qtyFmt(d.counted)})`;
    case 'linked': return (d.items || []).map(esc).join('، ');
    case 'draft_clear': return `${esc(d.what)}: ${(d.items || []).map(esc).join('، ')}`;
    case 'baseline': return `${d.counted} صنف · ${qtyFmt(d.units)} وحدة · بالكلفة ${fmt(d.costFils)} · العدّ ${dtm(d.at)}`;
    case 'stock_count': return (d.items || []).map(i => `${nm(i.sku)} = ${qtyFmt(i.counted)}`).join('، ');
    case 'purchase': return `${d.supplier ? esc(d.supplier) + ' ' : ''}${fmt(d.totalFils)} ${PAID_NAME[d.paidFrom] ?? ''}`;
    case 'expense': return `${fmt(d.amountFils)} ${EXPENSE_KINDS.find(k => k[0] === d.kind)?.[1] ?? ''}`;
    case 'void': return `فاتورة ${d.no ?? ''} بقيمة ${fmt(d.totalFils)}: ${esc(d.reason ?? '')}`;
    case 'sale_edit': case 'purchase_edit': return `${d.no ? `فاتورة ${d.no}` : esc(d.supplier || '')} ${(d.diff || []).map(esc).join('، ')} · المجموع ${fmt(d.before)} ← ${fmt(d.after)}`;
    case 'expense_edit': case 'transfer_edit': return (d.diff || []).map(esc).join('، ');
    case 'expense_void': return d.amountFils != null ? `${fmt(d.amountFils)} ${EXPENSE_KINDS.find(k => k[0] === d.kind)?.[1] ?? ''}` : '';
    case 'transfer': case 'transfer_void': return `${d.person ? esc(d.person) + ' · ' : ''}${transferTxt(d)}`;
    case 'box_set': return `كاش برّا الدرج ${fmt(d.safeFils)} · كليك ${fmt(d.bankFils)}`;
    case 'shift_edit': return `شفت ${esc(d.name)}: ${(d.diff || []).map(esc).join('، ')}`;
    case 'gift': return fmt(d.value ?? 0);
    case 'shift_open': return `فكة ${fmt(d.openingFils ?? 0)}`;
    case 'shift_settle': return `شفت ${esc(d.name)}${d.note ? ': ' + esc(d.note) : ''}`;
    case 'pack_open': return `${esc(d.name)}: -1 باكيت، +${PACK_STICKS} سيجارة`;
    case 'pack_unopen': return `${esc(d.name)}: رجع للمخزون`;
    case 'user_flag': return `${esc(d.name)}: ${esc(d.what)}`;
    case 'login': return '';
    case 'shift_close': return `${d.netFils != null ? `شفت ${esc(d.person)} · <b>صافي المبيعات ${fmt(d.netFils)}</b> · ` : ''}المفروض ${fmt(d.expectedFils ?? 0)}، انعدّ ${fmt(d.countedFils ?? 0)}، الفرق ${fmt(d.diffFils ?? 0)}`;
    case 'category_edit': return `${{ add: 'زاد', rename: 'غيّر اسم', remove: 'شال' }[d.what] ?? ''} ${d.before ? `${esc(d.before)} ← ` : ''}${esc(d.name)}`;
    case 'category_move': return (d.items || []).map(i => `${nm(i.sku)}: ${esc(catName(i.from))} ← ${esc(catName(i.to))}`).join('، ');
    case 'restore_from_log': return `${(d.items || []).length} صنف`;
    default: return '';
  }
}
async function adminLog(body) {
  const ev = (await db.all('events')).filter(e => e.type !== 'login').sort((a, b) => b.at.localeCompare(a.at));
  const names = [...new Set(ev.map(e => e.userName).filter(Boolean))];
  body.innerHTML = `<p class="muted" style="font-size:.85rem">كل شي انعمل على المخزون والأسعار والمشتريات والشفتات، من أي جهاز، باسم الحساب اللي عمله.</p>
    <div class="row"><select id="lu"><option value="">كل الحسابات</option>${names.map(n => `<option>${esc(n)}</option>`).join('')}</select>
    <select id="lt"><option value="">كل الأنواع</option>${Object.entries(EVENT_NAME).filter(([k]) => ev.some(e => e.type === k)).map(([k, v]) => `<option value="${k}">${v}</option>`).join('')}</select></div>
    <div id="ll"></div>`;
  const draw = () => {
    const u = body.querySelector('#lu').value, t = body.querySelector('#lt').value;
    const rows = ev.filter(e => (!u || e.userName === u) && (!t || e.type === t)).slice(0, 400);
    body.querySelector('#ll').innerHTML = `<table class="ptable"><tr><th>الوقت</th><th>الحساب</th><th>شو</th><th>التفاصيل</th></tr>${rows.map(e => `<tr><td class="num">${dtm(e.at)}</td><td>${esc(e.userName || '—')}</td><td>${EVENT_NAME[e.type] ?? e.type}</td><td>${eventText(e)}</td></tr>`).join('') || '<tr><td colspan="4" class="muted">ما في شي</td></tr>'}</table>`;
  };
  body.querySelector('#lu').onchange = draw; body.querySelector('#lt').onchange = draw; draw();
}

/* ---------- admin (owner) ---------- */
const OWNER_TABS = ['perf', 'costs', 'alerts', 'log', 'users', 'shop', 'cloud', 'backup'];
function openAdmin(tab = boss() ? 'perf' : 'tasks', focus) {
  const back = openModal(`<h2>⚙️ الإعدادات ${closeBtn}</h2>
    <div class="seg" id="atabs">
      ${[['perf', '📊 الأداء والربح'], ['costs', '📒 مرجع الأسعار'], ['tasks', '📋 المهام'], ['shifts', '🗓️ الشفتات'], ['stock', '📦 الجرد والمخزون'], ['match', '✅ المطابقة'], ['alerts', '🔔 التنبيهات'], ['log', '📜 مين عمل شو'], ['products', 'الأصناف والأسعار'], ['cats', '🗂️ الأقسام'],
        ['customers', 'الدين'], ['users', 'الحسابات'], ['shop', 'المحل'], ['cloud', '☁️ الحفظ السحابي'], ['backup', 'نسخة احتياطية']].filter(([t]) => boss() || !OWNER_TABS.includes(t)).map(([t, n]) => `<button data-t="${t}">${n}</button>`).join('')}
    </div><div id="abody"></div>`, (m, back0) => {
    const show = async t => {
      if (!boss() && OWNER_TABS.includes(t)) t = 'tasks';
      tab = t; back0._onScan = null;
      const body = document.createElement('div'); m.querySelector('#abody').replaceChildren(body);
      m.querySelectorAll('[data-t]').forEach(b => b.setAttribute('aria-pressed', b.dataset.t === t));
      if (t === 'products') adminProducts(body);
      if (t === 'cats') adminCats(body);
      if (t === 'users') adminUsers(body);
      if (t === 'shop') adminShop(body);
      if (t === 'customers') adminCustomers(body);
      if (t === 'backup') adminBackup(body);
      if (t === 'cloud') adminCloud(body);
      if (t === 'tasks') adminTasks(body);
      if (t === 'shifts') adminShifts(body);
      if (t === 'alerts') adminAlerts(body);
      if (t === 'stock') adminStock(body, focus);
      if (t === 'match') adminStock(body, focus, true);
      if (t === 'perf') adminPerf(body, focus); focus = undefined;
      if (t === 'log') adminLog(body);
      if (t === 'costs') adminCosts(body);
    };
    m.querySelector('#atabs').addEventListener('click', e => { const b = e.target.closest('[data-t]'); if (b) show(b.dataset.t); });
    show(tab);
  });
  back._onClose = refreshBoard;
  return back;
}

/* ---------- sections: the shop adds its own and sorts items into them by hand ---------- */
const CAT_IDEAS = ['علكة', 'شوكولاتة', 'تصبيرات'];
async function saveCats(cats, ev, moves = []) {
  const shop = { ...(await db.getMeta('shop', {})), cats }, now = nowISO();
  const ops = [{ store: 'meta', value: { key: 'shop', value: shop } }, logEvent('category_edit', ev)];
  await db.putMany([...ops, ...(await moveOps(moves, now))]);
  await reload(); if (S.screen === 'pos') renderGrid();
}
// Only the section (and the tobacco / goods split that follows it) changes; name, price and barcode stay as they are.
async function moveOps(moves, now) {
  if (!moves.length) return [];
  const fresh = new Map((await db.all('products')).map(p => [p.sku, p])), done = [], ops = [];
  for (const { sku, to } of moves) {
    const p = fresh.get(sku); if (!p || p.category === to) continue;
    ops.push({ store: 'products', value: { ...p, category: to, department: DEPT_OF(to), updatedAt: now } }); done.push({ sku, from: p.category, to });
  }
  return done.length ? [...ops, logEvent('category_move', { items: done })] : [];
}
const sortable = () => S.products.filter(p => p.status !== 'supply');

function adminCats(body) {
  const clash = (name, id) => pickCats().concat({ id: 'all', name: 'الكل' }).find(c => c.id !== id && norm(c.name) === norm(name));
  const add = async name => {
    if (clash(name)) { toast('هالقسم موجود', true); return; }
    const old = (SHOP.cats || []).find(c => c.removed && norm(c.name) === norm(name));
    const cats = old ? SHOP.cats.map(c => (c === old ? { id: c.id, name } : c)) : [...(SHOP.cats || []), { id: `c_${uuid().slice(0, 8)}`, name }];
    await saveCats(cats, { what: 'add', name }); draw(); toast(`انضاف قسم ${name}. اكبس عليه واختار أصنافه`);
  };
  const draw = () => {
    const n = id => sortable().filter(p => p.category === id).length, ideas = CAT_IDEAS.filter(x => !clash(x));
    body.innerHTML = `<p class="muted">اكبس على أي قسم عشان تختار شو الأصناف اللي فيه.</p>
      <form id="cadd" class="row"><input name="cname" placeholder="اسم قسم جديد" maxlength="24" autocomplete="off"><button class="btn-primary" style="flex:none">+ زيد</button></form>
      ${ideas.length ? `<div class="chips" style="margin-top:8px">${ideas.map(x => `<button type="button" class="chip" data-idea="${x}">+ ${x}</button>`).join('')}</div>` : ''}
      <div class="list" id="clist" style="margin-top:10px">${pickCats().map(c => `<button class="item" style="text-align:start" data-c="${c.id}"><div class="row"><b>${esc(c.name)}</b><span class="muted" style="text-align:end">${n(c.id)} صنف</span></div></button>`).join('')}</div>`;
    body.querySelector('#cadd').addEventListener('submit', e => { const v = e.target.cname.value.trim(); if (v) add(v); });
    body.querySelectorAll('[data-idea]').forEach(b => { b.onclick = () => add(b.dataset.idea); });
    body.querySelector('#clist').onclick = e => { const b = e.target.closest('[data-c]'); if (b) sortCat(b.dataset.c, clash, draw); };
  };
  draw();
}

function sortCat(id, clash, after) {
  const own = ownCats().some(c => c.id === id), items = sortable();
  const inside = new Set(items.filter(p => p.category === id).map(p => p.sku)), chosen = new Set(inside);
  const back = openModal(`<h2>🗂️ ${esc(catName(id))} ${closeBtn}</h2>
    ${own ? '<div class="row"><button type="button" id="c-ren">✏️ غيّر الاسم</button><button type="button" id="c-del" class="btn-bad">شيل القسم</button></div>' : ''}
    <p class="muted">${id === 'other' ? 'علّم الأصناف اللي بدك ترجّعها لأخرى.' : 'علّم الأصناف اللي لازم تكون هون. اللي بتشيل عنه العلامة بيرجع لقسم أخرى.'}</p>
    <input id="c-q" type="search" placeholder="ابحث بالعربي أو الإنجليزي" autocomplete="off">
    <div class="list" id="c-items" style="margin-top:8px"></div>
    <button class="btn-primary btn-big" id="c-save" style="position:sticky;bottom:0;margin-top:12px;width:100%"></button>`, m => {
    const moves = () => [...[...chosen].filter(s => !inside.has(s)).map(sku => ({ sku, to: id })), ...[...inside].filter(s => !chosen.has(s)).map(sku => ({ sku, to: 'other' }))];
    const label = () => { const n = moves().length; const b = m.querySelector('#c-save'); b.textContent = n ? `احفظ (${n} تغيير)` : 'ما في تغيير'; b.disabled = !n; };
    const list = () => {
      const q = m.querySelector('#c-q').value.trim(), l = q ? findItems(items, q) : [...items].sort((a, b) => inside.has(b.sku) - inside.has(a.sku) || (a.department === 'tobacco') - (b.department === 'tobacco'));
      m.querySelector('#c-items').innerHTML = l.map(p => `<label class="item" style="display:flex;gap:10px;align-items:center;margin:0;color:inherit">
        <input type="checkbox" data-s="${p.sku}" ${chosen.has(p.sku) ? 'checked' : ''} ${id === 'other' && inside.has(p.sku) ? 'disabled' : ''} style="width:22px;height:22px;min-height:0;flex:none">
        <b style="flex:1">${esc(p.name)}</b><span class="muted" style="font-size:.8rem">${esc(catName(p.category))}</span></label>`).join('') || '<p class="muted">ما في أصناف</p>';
    };
    m.querySelector('#c-q').addEventListener('input', list);
    m.querySelector('#c-items').addEventListener('change', e => { const s = e.target.dataset.s; if (e.target.checked) chosen.add(s); else chosen.delete(s); label(); });
    m.querySelector('#c-save').onclick = async () => {
      const mv = moves(), hits = c => mv.some(x => x.to === c || S.products.find(p => p.sku === x.sku)?.category === c);
      const warn = [hits('hot') && 'قسم <b>ساخن</b>: تكلفة الكاسة وخيارات السكر بتنحسب بس للأصناف اللي فيه.', (hits('tobacco') || hits('tobacco_loose')) && 'قسم <b>دخان/فرط</b>: مبيعات الدخان بتنحسب لحال عن البضاعة، فالنقل بيغيّر وين بتنحسب المبيعات الجاية.'].filter(Boolean);
      if (warn.length && !(await confirmModal('انتبه', warn.join('<br><br>'), 'كمّل النقل'))) return;
      await db.putMany(await moveOps(mv, nowISO())); await reload(); if (S.screen === 'pos') renderGrid();
      closeModal(back); after(); toast(`انتقل ${mv.length} صنف`);
    };
    m.querySelector('#c-ren')?.addEventListener('click', async () => {
      const v = (await promptModal({ title: 'اسم القسم', label: 'الاسم الجديد', value: catName(id) }))?.trim(); if (!v || v === catName(id)) return;
      if (clash(v, id)) { toast('في قسم بنفس الاسم', true); return; }
      await saveCats(SHOP.cats.map(c => (c.id === id ? { ...c, name: v } : c)), { what: 'rename', before: catName(id), name: v }); closeModal(back); after();
    });
    m.querySelector('#c-del')?.addEventListener('click', async () => {
      if (!(await askPin('شيل القسم', `${inside.size ? `${inside.size} صنف رح يرجعوا لقسم أخرى. ` : ''}الأصناف نفسها وأسعارها ما بتنمسح.`, 'شيل القسم'))) return;
      const moving = S.products.filter(p => p.category === id).map(p => ({ sku: p.sku, to: 'other' }));
      await saveCats(SHOP.cats.map(c => (c.id === id ? { ...c, removed: true } : c)), { what: 'remove', name: catName(id) }, moving); closeModal(back); after();
    });
    list(); label();
  });
}

function adminShop(body) {
  body.innerHTML = `<form id="shop">
    <label>اسم المحل (بيطلع فوق وعلى الوصل)</label><input name="sname" value="${esc(SHOP.name)}" required autocomplete="off">
    <label>رقم أو اسم كليك (بيطلع للكاشير وقت الدفع بكليك)</label><input name="cliq" value="${esc(SHOP.cliq)}" autocomplete="off">
    <label>آخر سطر بالوصل</label><input name="footer" value="${esc(SHOP.footer)}" autocomplete="off">
    <h3>☕ تكاليف الساخن</h3>
    <div class="row"><div><label>الكاسة الكرتون (دينار)</label><input name="cup" inputmode="decimal" class="num" value="${S.cupFils == null && (HOT().cupFils ?? SHOP.coffee?.cupFils) != null ? fmt(HOT().cupFils ?? SHOP.coffee?.cupFils) : ''}" ${S.cupFils != null ? 'disabled' : ''} placeholder="${S.cupFils != null ? `${fmt(S.cupFils)} من المشتريات` : 'مثلاً 0.030'}" autocomplete="off"></div>
      <div><label>كيلو السكر بيكفي كم كاسة</label><input name="sugar" inputmode="numeric" class="num" value="${sugarPer() ?? ''}" placeholder="مثلاً 100" autocomplete="off"></div></div>
    <p class="muted" style="font-size:.8rem">كل مشروب: المادة تبعته (من مواد القهوة المشتراة) وكم كاسة بتعمل الوحدة (كيلو البن، أو العلبة). فاضي = لسا مش معروف.</p>
    <table class="ptable"><tr><th>المشروب</th><th>المادة</th><th>كاسة/وحدة</th></tr>
    ${S.products.filter(p => isHotDrink(p) && p.status !== 'inactive').map(p => { const { mat, said: per } = recipeOf(p);
      return `<tr><td>${esc(p.name)}${isMix(p) ? ' <span class="badge">خلطة</span>' : ''}</td><td><select name="mat-${p.sku}"><option value="">—</option>${supplies().filter(x => !CUP_RE.test(x.name) && !SUGAR_RE.test(x.name)).map(x => `<option value="${x.sku}" ${mat?.sku === x.sku ? 'selected' : ''}>${esc(x.name)}</option>`).join('')}</select></td>
        <td><input name="per-${p.sku}" inputmode="numeric" class="num" value="${per ?? ''}" style="max-width:70px" autocomplete="off"></td></tr>`; }).join('')}</table>
    <button class="btn-primary btn-big" style="margin-top:12px;position:sticky;bottom:0">حفظ التعديلات</button></form>`;
  const forget = autoKeep(body.querySelector('#shop'), `hufhuf-shop-${S.user.id}`);
  body.querySelector('#shop').addEventListener('submit', async e => {
    e.preventDefault();
    const f = e.target;
    const num = v => { const t = String(v ?? '').trim().replace(/[٠-٩]/g, d => '٠١٢٣٤٥٦٧٨٩'.indexOf(d)); return t === '' ? null : (Number.isFinite(+t) && +t > 0 ? Math.round(+t) : NaN); };
    const cupV = f.cup.value.trim(), cup = S.cupFils != null ? HOT().cupFils ?? null : cupV ? parseJOD(cupV) : null;
    if (cupV && cup === null) { toast('الكاسة الكرتون: اكتبها بالدينار، مثلاً 0.030', true); return; }
    const sugar = num(f.sugar.value); if (Number.isNaN(sugar)) { toast('كيلو السكر: اكتب عدد كاسات، مثلاً 100', true); return; }
    const recipes = {};
    for (const p of S.products.filter(x => isHotDrink(x) && x.status !== 'inactive')) {
      const per = num(f[`per-${p.sku}`]?.value); if (Number.isNaN(per)) { toast(`${p.name}: عدد الكاسات لازم يكون رقم`, true); return; }
      const was = recipeOf(p), mat = f[`mat-${p.sku}`]?.value || null; // left as shown: keeps following the purchases
      if (mat === (was.mat?.sku ?? null) && per === (was.said ?? null)) { if (HOT().recipes?.[p.sku]) recipes[p.sku] = HOT().recipes[p.sku]; } else recipes[p.sku] = { mat, per };
    }
    const next = { ...SHOP, name: f.sname.value.trim() || 'هُفهف', cliq: f.cliq.value.trim(), footer: f.footer.value.trim(), hot: { ...HOT(), cupFils: cup, sugarPer: sugar, recipes } };
    await db.putMany([{ store: 'meta', value: { key: 'shop', value: next } }, logEvent('shop_settings', { before: SHOP, after: next })]);
    SHOP = next; forget(); adminShop(body);
    if (S.screen === 'pos') { $('.topbar .brand').textContent = SHOP.name; }
    toast('انحفظت إعدادات المحل');
  });
}

// Every barcode, price and cost ever entered is kept in the change log (events), which syncing never overwrites.
// This puts back, for each item, the last value written there.
async function restoreFromLog() {
  await reload(); // compare with the newest copy, not what this screen loaded earlier
  const ev = (await db.all('events')).filter(e => ['product_edit', 'product_add', 'barcode_link'].includes(e.type)).sort((a, b) => a.at.localeCompare(b.at));
  const want = new Map();
  for (const e of ev) {
    const d = e.data || {}; if (!d.sku) continue;
    const w = want.get(d.sku) || {};
    w.more = w.more || new Set();
    if (e.type === 'barcode_link') { if (d.extra) { w.more.add(d.barcode); want.set(d.sku, w); continue; } w.barcode = d.barcode ?? null; }
    else if (d.after) {
      if (d.after.barcode) w.barcode = d.after.barcode;
      for (const k of ['price_fils', 'cost_fils']) if (k in d.after && (d.after[k] ?? null) !== (d.before?.[k] ?? null)) w[k] = d.after[k] ?? null; // only what that edit changed
      for (const c of d.after.more || []) w.more.add(c);
      for (const c of d.before?.more || []) if (!(d.after.more || []).includes(c)) w.more.delete(c);
    }
    w.by = e.userName; want.set(d.sku, w);
  }
  const changes = [];
  for (const [sku, w] of want) {
    const p = S.products.find(x => x.sku === sku); if (!p) continue;
    const diff = {};
    const free = c => { const o = byCode(c); return (!o || o.sku === sku) && !p.bx?.[c]; }; // bx: changed on purpose // now on another item: leave it there
    for (const k of ['price_fils', 'cost_fils']) if (w[k] != null && p[k] == null) diff[k] = w[k];
    if (w.barcode && !hasCode(p, w.barcode) && free(w.barcode)) { if (p.barcode) w.more.add(w.barcode); else diff.barcode = w.barcode; }
    const extra = [...w.more].filter(c => c && !hasCode({ ...p, ...diff }, c) && free(c)); if (extra.length) diff.more_barcodes = [...(p.more_barcodes || []), ...extra];
    if (Object.keys(diff).length) changes.push({ p, diff, by: w.by });
  }
  if (!changes.length) { toast('ما في باركود ولا سعر ناقص بالسجل ✓'); return; }
  const money = v => (v != null ? fmt(v) : '—');
  const list = changes.map(c => `<b>${esc(c.p.name)}</b>: ${[
    'barcode' in c.diff ? `باركود ${esc(c.p.barcode || '—')} ← ${esc(c.diff.barcode || '—')}` : '',
    c.diff.more_barcodes ? `باركود ثاني ${esc(c.diff.more_barcodes.join('، '))}` : '',
    'price_fils' in c.diff ? `سعر ${money(c.p.price_fils)} ← ${money(c.diff.price_fils)}` : '',
    'cost_fils' in c.diff ? `تكلفة ${money(c.p.cost_fils)} ← ${money(c.diff.cost_fils)}` : ''].filter(Boolean).join('، ')} <span class="muted">(${esc(c.by || '')})</span>`).join('<br>');
  if (!(await confirmModal('رجّع من السجل', `${changes.length} صنف رح يتعبّى الناقص فيه بس، والموجود ما بيتغيّر:<br><br>${list}`, 'رجّعهم'))) return;
  const at = nowISO();
  const ops = changes.map(c => ({ store: 'products', value: { ...c.p, ...c.diff, updatedAt: at } }));
  ops.push(logEvent('restore_from_log', { items: changes.map(c => ({ sku: c.p.sku, ...c.diff })) }));
  await db.putMany(ops); await reload(); if (S.screen === 'pos') renderGrid();
  toast(`رجع ${changes.length} صنف ✓`);
}

function adminProducts(body) {
  let filter = 'all';
  body.innerHTML = `<button class="btn-big" id="rlog" ${boss() ? '' : 'hidden'} style="margin-bottom:8px">♻️ رجّع الباركودات والأسعار الناقصة من السجل</button>
    <div class="row"><input id="aq" type="search" placeholder="ابحث" autocomplete="off"><button class="btn-primary" id="newp" style="flex:none">+ صنف</button></div>
    <div class="seg" id="af" style="margin-top:8px">
      <button data-f="all" aria-pressed="true">الكل</button><button data-f="review">سعر بحاجة مراجعة</button>
      <button data-f="nobarcode">بدون باركود</button><button data-f="off">موقوف</button></div>
    <div class="list" id="alist"></div>`;
  const draw = () => {
    const q = body.querySelector('#aq').value.trim().toLowerCase();
    let list = S.products;
    if (filter === 'review') list = list.filter(p => p.status === 'review_variant_price');
    if (filter === 'nobarcode') list = list.filter(p => !p.barcode && !p.price_presets);
    if (filter === 'off') list = list.filter(p => !visible(p));
    if (q) list = findItems(list, q, p => p.name, p => p.sku.toLowerCase() === q);
    body.querySelector('#alist').innerHTML = `<p class="muted">${list.length} صنف</p>` + list.map(p => `
      <button class="item" style="text-align:start" data-sku="${p.sku}">
        <div class="row"><b>${esc(p.name)}</b><span class="num" style="text-align:end">${p.price_fils != null ? fmt(p.price_fils) : 'متغير'}</span></div>
        <div class="muted" style="font-size:.8rem">${p.sku} · ${esc(catName(p.category))} · ${STATUS_NAME[p.status] ?? p.status}${p.barcode ? ` · <span class="num">${esc(p.barcode)}</span>` : ''}</div>
      </button>`).join('');
  };
  body.querySelector('#aq').addEventListener('input', draw);
  body.querySelector('#af').addEventListener('click', e => {
    const b = e.target.closest('[data-f]'); if (!b) return;
    filter = b.dataset.f; body.querySelectorAll('#af [data-f]').forEach(x => x.setAttribute('aria-pressed', x === b)); draw();
  });
  body.querySelector('#alist').addEventListener('click', e => {
    const b = e.target.closest('[data-sku]'); if (b) editProduct(S.products.find(p => p.sku === b.dataset.sku), draw);
  });
  body.querySelector('#newp').onclick = () => editProduct(null, draw);
  body.querySelector('#rlog').onclick = () => restoreFromLog().then(draw);
  draw();
}

function editProduct(p, after) {
  const isNew = !p;
  const back = openModal(`<h2>${isNew ? 'صنف جديد' : esc(p.name)} ${closeBtn}</h2>
    <form id="pf">
      <label>الاسم</label><input name="name" value="${esc(p?.name)}" autocomplete="off"><div data-like></div>
      <label>التصنيف</label><select name="category">${catOptions(p?.category)}</select>
      ${p?.price_presets ? '<p class="muted">سعر متغير: 0.050 / 0.100 / هدية</p>' : `<label>السعر (دينار)</label><input name="price" inputmode="decimal" class="num" value="${p?.price_fils != null ? fmt(p.price_fils) : ''}" autocomplete="off">`}
      ${isLoose(p) ? `<label>سعر السيجارتين مع بعض (دينار)</label><input name="pair" inputmode="decimal" class="num" value="${p.pair_fils ? fmt(p.pair_fils) : ''}" placeholder="فاضي = بدون سعر خاص" autocomplete="off">` : ''}
      ${p && isHotDrink(p) && !/قهوة/.test(p.name) ? `<label>كيف بينعمل؟</label><select name="drink"><option value="sachet">كيس جاهز بينفضّى بالكاسة (كلفته بالضبط)</option><option value="mix" ${isMix(p) ? 'selected' : ''}>خلطة بالمعيار (الكلفة = البيع مؤقتاً)</option></select>` : ''}
      ${!boss() && p?.cost_fils != null ? '' : `<label>${p && isHotDrink(p) ? (/قهوة/.test(p.name) ? 'التكلفة (بتنحسب من البن والكاسة، ما في داعي تكتبها)' : `كلفة الكيس الواحد (الكاسة الكرتون بتنزاد لحالها)${recipeOf(p).mat?.cost_fils != null ? ` · محسوبة من ${esc(recipeOf(p).mat.name)}` : ''}`) : 'التكلفة للحبة (دينار، اختياري)'}</label>`}<input ${!boss() && p?.cost_fils != null ? 'hidden' : ''} name="cost" inputmode="decimal" class="num" value="${boss() && p?.cost_fils != null ? fmt(p.cost_fils) : ''}" placeholder="بتنحسب لحالها من المشتريات" autocomplete="off">
      <label style="display:flex;gap:8px;align-items:center"><input type="checkbox" name="byw" ${p?.by_weight ? 'checked' : ''} style="width:auto"> بينباع بالوزن (السعر والتكلفة للكيلو)</label>
      <label>${p?.barcode ? 'الباركود (محفوظ. الكاميرا بتزيد باركود ثاني)' : 'الباركود (امسحه وهو بهذا الحقل)'}</label>
      <div class="row"><input name="barcode" ${p?.barcode ? 'readonly' : 'data-scan-target'} class="num" value="${esc(p?.barcode)}" autocomplete="off">${p?.barcode ? '<button type="button" id="chg" style="flex:none">🔒 تغيير</button>' : ''}<button type="button" id="cam" style="flex:none">📷</button></div>
      <div id="more"></div><input type="hidden" name="morex">
      <label style="display:flex;gap:8px;align-items:center"><input type="checkbox" name="nobc" ${p?.no_barcode ? 'checked' : ''} style="width:auto"> ما إله باركود</label>
      ${p && boss() ? '<button type="button" id="twin" style="width:100%">🔗 هاد نفس صنف ثاني مسجّل</button>' : ''}
      <label>الحالة</label><select name="status">
        ${['confirmed', 'inactive'].concat(p && !['confirmed', 'review_variant_price', 'inactive'].includes(p.status) ? [p.status] : [])
          .map(s => `<option value="${s}" ${(p?.status ?? 'confirmed') === s ? 'selected' : ''}>${STATUS_NAME[s] ?? s}</option>`).join('')}</select>
      <p class="warn" hidden></p>
      <button class="btn-primary btn-big" style="margin-top:12px;position:sticky;bottom:0">${isNew ? 'حفظ' : 'حفظ التعديلات'}</button>
    </form>`, (m, b0) => {
    const form = m.querySelector('#pf');
    form.barcode.addEventListener('keydown', e => { if (e.key === 'Enter') e.preventDefault(); });
    m.querySelector('#twin')?.addEventListener('click', async () => { const b = await pickProduct(`${p.name}: أي صنف هو؟`); if (b && b.sku !== p.sku && await joinItems(p.sku, b.sku)) { closeModal(b0); after?.(); if (S.screen === 'pos') renderGrid(); } });
    let more = [...(p?.more_barcodes || [])], unlocked = false;
    const fixed = c => !unlocked && codesOf(p || {}).includes(c);
    const drawMore = () => { form.elements.morex.value = JSON.stringify(more); m.querySelector('#more').innerHTML = more.length ? `<p class="muted" style="font-size:.85rem">باركودات ثانية لنفس الصنف:</p><div class="chips">${more.map((c, i) => `${fixed(c) ? `<span class="chip">🔒 <span class="num">${esc(c)}</span></span>` : `<button type="button" class="chip" data-un="${i}"><span class="num">${esc(c)}</span> ✕</button>`}`).join('')}</div>` : ''; };
    const typedNow = () => form.dispatchEvent(new Event('input'));
    drawMore(); const forget = autoKeep(form, `hufhuf-edit-${S.user.id}-${p?.sku || 'new'}`, () => { more = JSON.parse(form.elements.morex.value || '[]'); drawMore(); }); m.querySelector('#more').addEventListener('click', e => { const b = e.target.closest('[data-un]'); if (b) { more.splice(+b.dataset.un, 1); drawMore(); typedNow(); } });
    m.querySelector('#chg')?.addEventListener('click', async () => {
      if (unlocked || !(await askOpener(p))) return;
      unlocked = true; m.querySelector('#chg').remove(); form.barcode.readOnly = false; form.barcode.dataset.scanTarget = ''; form.barcode.select(); drawMore();
      toast('اكتب الباركود الجديد مكان القديم، وبعدها حفظ');
    });
    // A scan never replaces the barcode that is already there: it is added as a second one.
    const scan = code => { if (!form.barcode.value.trim()) form.barcode.value = code; else if (codeKey(form.barcode.value) !== codeKey(code) && !more.some(c => codeKey(c) === codeKey(code))) { more.push(code); drawMore(); toast('انزاد كباركود ثاني، والأول ضل مثل ما هو'); } typedNow(); };
    b0._onScan = scan; m.querySelector('#cam').onclick = () => openScanner(scan);
    if (isNew) form.elements.name.addEventListener('input', () => { m.querySelector('[data-like]').innerHTML = likeHTML(form.elements.name.value); });
    m.addEventListener('click', e => { const b = e.target.closest('[data-use]'); if (b) { closeModal(b0); editProduct(S.products.find(x => x.sku === b.dataset.use), after); } });
    form.addEventListener('submit', async e => {
      e.preventDefault();
      const warn = form.querySelector('.warn'), btn = form.querySelector('.btn-primary.btn-big'); if (btn.disabled) return;
      const say = (t, x) => { warn.hidden = false; warn.innerHTML = esc(t) + (x ? `<br>${useBtn(x, `افتح ${x.name}`)}` : ''); };
      const name = form.elements.name.value.trim(); if (!name) return say('اكتب اسم الصنف');
      if (isNew) { const twin = sameName(name); if (twin) return say('هالاسم موجود عندك.', twin); }
      let price = p?.price_fils ?? null;
      if (!p?.price_presets && !(form.price.value.trim() === '' && (form.elements.status.value === 'supply' || (p && p.price_fils == null)))) { price = parseJOD(form.price.value); if (price === null) return say('السعر مش صحيح، مثلاً 0.350'); }
      let pair; if (form.elements.pair) { const v = form.elements.pair.value.trim(); pair = v ? parseJOD(v) : null; if (v && !pair) return say('سعر السيجارتين مش صحيح، مثلاً 0.250'); }
      let cost = p?.cost_fils ?? null;
      if (!boss() && p?.cost_fils != null) cost = p.cost_fils; // hidden from this account, so left as it is
      else if (form.cost.value.trim()) { cost = parseCost(form.cost.value); if (cost === null) return say('التكلفة مش صحيحة'); } else cost = null;
      const barcode = cleanCode(form.barcode.value) || null;
      for (const c of [barcode, ...more].filter(Boolean)) { const clash = byCode(c, S.products.filter(x => x.sku !== p?.sku)); if (clash) return say(`الباركود ${c} مربوط بـ ${clash.name}.`, isNew ? clash : null); }
      const gone = p ? codesOf(p).filter(c => !hasCode({ barcode, more_barcodes: more }, c)) : [];
      if (p?.barcode && !barcode) return say('الباركود الأول ما بينشطب. اكتب الجديد مكانه، أو رجّع القديم: ' + p.barcode);
      if (gone.length && !unlocked) return say('الباركود المحفوظ ما بيتغيّر إلا بكلمة سر فاتح الشفت: اكبس 🔒 تغيير');
      if (gone.length && !(await confirmModal('تغيير باركود', `الباركود <b class="num">${gone.map(esc).join('، ')}</b> رح يتغيّر عند ${esc(p.name)}${barcode !== p.barcode ? ` ويصير <b class="num">${esc(barcode)}</b>` : ''}. متأكد؟`, 'غيّره', true))) return;
      const wiped = !p ? [] : [p.price_fils != null && price == null && `سعر البيع ${fmt(p.price_fils)}`, p.cost_fils != null && cost == null && `التكلفة ${fmt(p.cost_fils)}`, p.pair_fils && pair === null && `سعر السيجارتين ${fmt(p.pair_fils)}`, form.elements.status.value === 'inactive' && p.status !== 'inactive' && 'الصنف من شاشة البيع (إيقاف)'].filter(Boolean);
      if (wiped.length && !(await askPin('حذف معلومة', `من <b>${esc(p.name)}</b> رح ينشال: ${wiped.map(esc).join('، ')}`, 'احذف'))) return;
      btn.disabled = true;
      try {
        const category = form.category.value, sku = p?.sku ?? nextSku();
        const typed = { name, category, department: DEPT_OF(category), price_fils: price, cost_fils: cost, barcode, more_barcodes: more.length ? more : undefined, status: form.elements.status.value, by_weight: form.byw.checked || undefined, no_barcode: form.nobc.checked || undefined, ...(form.elements.drink && (p.drink || form.elements.drink.value !== (isMix(p) ? 'mix' : 'sachet')) ? { drink: form.elements.drink.value } : {}), ...(pair !== undefined ? { pair_fils: pair } : {}) };
        // Only what was changed here is written over the newest copy, so a price typed on another phone meanwhile stays.
        const now = p ? (await db.get('products', p.sku)) || p : { units_per_pack: null, parent_sku: null, sku }, updated = { ...now };
        for (const k in typed) if (!p || JSON.stringify(typed[k] ?? null) !== JSON.stringify(p[k] ?? null)) updated[k] = typed[k];
        updated.updatedAt = nowISO();
        await db.putMany([{ store: 'products', value: gone.length ? { ...updated, codeChange: true } : updated }, logEvent(isNew ? 'product_add' : 'product_edit', { sku, before: p ? { name: now.name, price_fils: now.price_fils, cost_fils: now.cost_fils ?? null, barcode: now.barcode, more: now.more_barcodes, status: now.status } : null, after: { name: updated.name, price_fils: updated.price_fils, cost_fils: updated.cost_fils ?? null, barcode: updated.barcode, more: updated.more_barcodes, status: updated.status } })]);
      } catch (e) { btn.disabled = false; return say(`ما انحفظ. اكبس حفظ كمان مرة (${errText(e)})`); }
      await reload();
      forget(); closeModal(back); after?.(); if (S.screen === 'pos') renderGrid();
      toast(isNew ? 'انحفظ' : 'انحفظت التعديلات');
    });
  });
}
// Next free number, plus two random letters: two phones adding an item at the same moment must not get the same code.
function nextSku(used = S.products.map(p => p.sku)) {
  const n = Math.max(0, ...used.map(k => parseInt(k.replace(/\D/g, ''), 10) || 0)) + 1;
  const [a, b] = crypto.getRandomValues(new Uint8Array(2));
  return `HF-${String(n).padStart(4, '0')}-${String.fromCharCode(65 + a % 26, 65 + b % 26)}`;
}

const ROLE_NAME = { owner: 'مالك (صلاحية كاملة)', cashier: 'كاشير' };
const activeOwners = () => S.users.filter(u => u.role === 'owner' && u.active);

function adminUsers(body) {
  const me = S.user;
  const sorted = [...S.users].sort((a, b) => (b.id === me.id) - (a.id === me.id) || (a.role === 'owner' ? -1 : 1));
  body.innerHTML = `<p class="muted">كل حساب إله اسم ورقم سري وصلاحية. الكاشير بيعمل كل الشغل، بس ما بيشوف الكلفة ولا الأرباح ولا شفتات غيره. حساب مش لازم: اكبس إيقاف، ومعلوماته القديمة بتضل.</p>
    <div class="list">${sorted.map(u => {
      const lastOwner = u.role === 'owner' && u.active && activeOwners().length === 1;
      return `<div class="item">
      <div class="row"><b>${esc(u.name)}${u.id === me.id ? ' <span class="badge">حسابي</span>' : ''}</b>
        <span class="muted">${ROLE_NAME[u.role]}${u.active ? '' : ' · موقوف'}${u.alertsAll ? ' · 🔔 كل الحركات' : ''}${u.askName ? ' · مشترك' : ''}</span></div>
      <div class="row" style="margin-top:8px;flex-wrap:wrap">
        <button data-rename="${u.id}">تغيير الاسم</button>
        <button data-pin="${u.id}">تغيير الرقم السري</button>
        ${u.role === 'owner' ? `<button data-all="${u.id}" aria-pressed="${Boolean(u.alertsAll)}">🔔 كل الحركات${u.alertsAll ? ' ✓' : ''}</button>` : `<button data-ask="${u.id}" aria-pressed="${Boolean(u.askName)}">✍️ حساب مشترك: بيكتب اسمه${u.askName ? ' ✓' : ''}</button>`}
        <button data-role="${u.id}" ${lastOwner ? 'disabled title="لازم يضل مالك واحد على الأقل"' : ''}>${u.role === 'owner' ? 'خليه كاشير' : 'خليه مالك'}</button>
        ${u.id !== me.id ? `<button data-toggle="${u.id}" ${lastOwner ? 'disabled' : ''}>${u.active ? 'إيقاف' : 'تفعيل'}</button>` : ''}
      </div></div>`;
    }).join('')}</div>
    <h3>حساب جديد</h3>
    <form id="nu"><label>الاسم</label><input name="uname" required autocomplete="off">
      <label>الصلاحية</label><select name="role"><option value="cashier">كاشير</option><option value="owner">مالك (صلاحية كاملة)</option></select>
      <label>رقم سري (4 أرقام أو أكثر)</label><input name="pin" type="password" inputmode="numeric" pattern="[0-9]{4,8}" required>
      <button class="btn-primary btn-big" style="margin-top:10px">إضافة</button></form>`;
  body.querySelector('#nu').addEventListener('submit', async e => {
    e.preventDefault();
    const salt = uuid();
    const f = e.target;
    const u = { id: uuid(), name: f.uname.value.trim(), role: f.role.value, salt, pinHash: await hashPin(salt, f.pin.value), active: true, createdAt: nowISO() };
    await db.putMany([{ store: 'users', value: u }, logEvent('user_add', { name: u.name, role: u.role })]);
    await reload(); adminUsers(body); toast('انضاف');
  });
  body.querySelector('.list').addEventListener('click', async e => {
    const al = e.target.closest('[data-all]'), ask = e.target.closest('[data-ask]');
    if (al || ask) {
      const u = S.users.find(x => x.id === (al || ask).dataset[al ? 'all' : 'ask']), k = al ? 'alertsAll' : 'askName', on = !u[k], at = nowISO();
      // All movements go to one owner only: choosing one takes it from the other.
      const ops = [{ store: 'users', value: { ...u, [k]: on, updatedAt: at } }, ...(al && on ? S.users.filter(x => x.id !== u.id && x.alertsAll).map(x => ({ store: 'users', value: { ...x, alertsAll: false, updatedAt: at } })) : [])];
      await db.putMany([...ops, logEvent('user_flag', { name: u.name, what: `${al ? 'تنبيهات كل الحركات' : 'حساب مشترك'}: ${on ? 'نعم' : 'لا'}` })]);
      await reload(); S.user = S.users.find(x => x.id === S.user.id) || S.user; toldIds = null; checkAlerts(true); adminUsers(body); toast('انحفظ'); return;
    }
    const rn = e.target.closest('[data-rename]');
    if (rn) {
      const u = S.users.find(x => x.id === rn.dataset.rename);
      const name = await promptModal({ title: 'تغيير الاسم', label: `الاسم الحالي: ${u.name}`, value: u.name });
      if (!name || name === u.name) return;
      const updated = { ...u, name, updatedAt: nowISO() };
      const writes = [{ store: 'users', value: updated }, logEvent('user_rename', { from: u.name, to: name })];
      // Past invoices keep the name they were made under; only the open shift follows the new name.
      if (S.shift?.userId === u.id && !u.askName) { S.shift = { ...S.shift, userName: name }; writes.push({ store: 'shifts', value: S.shift }); }
      await db.putMany(writes);
      if (S.user?.id === u.id) S.user = updated;
      await reload(); adminUsers(body); toast('تغيّر الاسم');
      return;
    }
    const rl = e.target.closest('[data-role]');
    if (rl) {
      const u = S.users.find(x => x.id === rl.dataset.role);
      const role = u.role === 'owner' ? 'cashier' : 'owner';
      if (u.role === 'owner' && activeOwners().length === 1) { toast('لازم يضل مالك واحد على الأقل', true); return; }
      const msg = role === 'owner' ? `${esc(u.name)} رح يصير إله صلاحية كاملة: أسعار، حسابات، دين، نسخ احتياطية.` : `${esc(u.name)} رح يصير كاشير وما بيشوف الكلفة ولا الأرباح.`;
      if (!(await confirmModal('تغيير الصلاحية', msg, 'تأكيد'))) return;
      const updated = { ...u, role, ...(role === 'owner' ? { askName: false } : { alertsAll: false }), updatedAt: nowISO() };
      await db.putMany([{ store: 'users', value: updated }, logEvent('user_role', { name: u.name, role })]);
      if (S.user?.id === u.id) S.user = updated;
      await reload(); adminUsers(body); toast('تغيّرت الصلاحية');
      return;
    }
    const tg = e.target.closest('[data-toggle]');
    if (tg) {
      const u = S.users.find(x => x.id === tg.dataset.toggle);
      if (u.role === 'owner' && u.active && activeOwners().length === 1) { toast('لازم يضل مالك واحد على الأقل', true); return; }
      if (u.active && !(await askPin('إيقاف حساب', `<b>${esc(u.name)}</b> ما رح يقدر يدخل. معلوماته القديمة بتضل.`, 'إيقاف'))) return;
      await db.putMany([{ store: 'users', value: { ...u, active: !u.active, updatedAt: nowISO() } }, logEvent('user_toggle', { name: u.name, active: !u.active })]);
      await reload(); adminUsers(body); return;
    }
    const pb = e.target.closest('[data-pin]');
    if (pb) {
      const u = S.users.find(x => x.id === pb.dataset.pin);
      const pin = await promptModal({ title: `رقم سري جديد لـ ${u.name}`, label: '4 إلى 8 أرقام' });
      if (!pin) return;
      if (!/^[0-9]{4,8}$/.test(pin)) { toast('الرقم لازم يكون 4 إلى 8 أرقام', true); return; }
      const salt = uuid();
      await db.putMany([{ store: 'users', value: { ...u, salt, pinHash: await hashPin(salt, pin), updatedAt: nowISO() } }, logEvent('user_pin_change', { name: u.name })]);
      await reload(); toast('تغيّر الرقم');
    }
  });
}

async function adminCustomers(body) {
  const rows = await Promise.all(S.customers.map(async c => ({ c, bal: await customerBalance(c.id) })));
  body.innerHTML = `<p class="muted">الأشخاص المسموحلهم بالدين. الأرصدة القديمة من قبل التشغيل مش مضافة.</p>
    <div class="list">${rows.length ? rows.map(({ c, bal }) => `<div class="item"><div class="row">
      <b>${esc(c.name)}</b><span>عليه <b class="num">${fmt(bal)}</b></span><span class="muted">السقف ${c.limitFils != null ? `<span class="num">${fmt(c.limitFils)}</span>` : 'بدون'}</span>
      <button data-col="${c.id}" ${bal > 0 ? '' : 'disabled'}>تحصيل</button>
      <button data-tog="${c.id}">${c.active ? 'إيقاف' : 'تفعيل'}</button></div></div>`).join('') : '<p class="muted">ما في حدا لسا</p>'}</div>
    <h3>شخص جديد</h3>
    <form id="nc"><label>الاسم</label><input name="name" required autocomplete="off">
      <label>الهاتف (اختياري)</label><input name="phone" type="tel" class="num" autocomplete="off">
      <label>سقف الدين بالدينار (فاضي = بدون سقف)</label><input name="limit" inputmode="decimal" class="num" autocomplete="off">
      <button class="btn-primary btn-big" style="margin-top:10px">إضافة</button></form>`;
  body.querySelector('#nc').addEventListener('submit', async e => {
    e.preventDefault();
    const lim = e.target.limit.value.trim();
    const limitFils = lim === '' ? null : parseJOD(lim);
    if (lim !== '' && limitFils === null) { toast('السقف مش صحيح', true); return; }
    const c = { id: uuid(), name: e.target.name.value.trim(), phone: e.target.phone.value.trim() || null, limitFils, active: true, createdAt: nowISO() };
    await db.putMany([{ store: 'customers', value: c }, logEvent('customer_add', { name: c.name, limitFils })]);
    await reload(); adminCustomers(body);
  });
  body.querySelector('.list').addEventListener('click', async e => {
    const tg = e.target.closest('[data-tog]');
    if (tg) {
      const c = S.customers.find(x => x.id === tg.dataset.tog);
      if (c.active && !(await askPin('إيقاف زبون', `<b>${esc(c.name)}</b> بيتوقف، ودينه وحركاته بتضل.`, 'إيقاف'))) return;
      await db.putMany([{ store: 'customers', value: { ...c, active: !c.active } }, logEvent('customer_toggle', { name: c.name, active: !c.active })]);
      await reload(); adminCustomers(body); return;
    }
    const cb = e.target.closest('[data-col]');
    if (!cb) return;
    if (!(await needShift())) return;
    const c = S.customers.find(x => x.id === cb.dataset.col);
    const bal = await customerBalance(c.id);
    const fils = await promptModal({ title: `تحصيل من ${c.name}`, label: `عليه ${fmt(bal)} د.أ. كم دفع؟`, kind: 'money', value: fmt(bal) });
    if (fils === null || fils <= 0) return;
    if (fils > bal) { toast('المبلغ أكبر من الدين', true); return; }
    const method = await chooseModal(`تحصيل ${fmt(fils)} د.أ`, [['cash', 'كاش (للدرج)'], ['cliq', 'كليك']]);
    if (!method) return;
    const col = { id: uuid(), shiftId: S.shift.id, customerId: c.id, customerName: c.name, fils, method, at: nowISO(), userId: S.user.id, userName: who() };
    await db.putMany([{ store: 'collections', value: col }, logEvent('collection', { customer: c.name, fils, method })]);
    toast(`انسجل تحصيل ${fmt(fils)} (${METHOD_NAME[method]})`);
    adminCustomers(body);
  });
}

function download(name, text, type) {
  const a = document.createElement('a');
  a.href = URL.createObjectURL(new Blob([text], { type }));
  a.download = name; a.click();
  setTimeout(() => URL.revokeObjectURL(a.href), 1000);
}
/* ---------- cloud (Firebase) ---------- */
// Sign in to the shop's cloud account. fromSetup: a new device bringing the shop's data down.
function cloudSignInModal(fromSetup) {
  return new Promise(resolve => {
    let ok = false;
    const back = openModal(`<h2>☁️ الحساب السحابي ${closeBtn}</h2>
      <form id="cloud-in">
        <label>الإيميل</label><input name="email" type="email" autocomplete="username" required dir="ltr">
        <label>كلمة السر</label><input name="password" type="password" autocomplete="current-password" required dir="ltr">
        <p class="warn" hidden></p>
        <button class="btn-primary btn-big" style="margin-top:12px">دخول</button>
      </form>`, m => {
      m.querySelector('#cloud-in').addEventListener('submit', async e => {
        e.preventDefault();
        const f = e.target, warn = f.querySelector('.warn'), btn = f.querySelector('button');
        btn.disabled = true; warn.hidden = true;
        try {
          await sync.signIn(f.email.value.trim(), f.password.value);
          if (!fromSetup) { await sync.syncNow(); await db.queueEverything(); } // first link: take the cloud's newer copies, then send what is newer here
          btn.textContent = 'عم نحمّل…';
          await sync.syncNow();
          if (sync.state.error && !fromSetup) {
            // Signed in fine; only the first upload broke. It carries on by itself, so this is not a failure.
            ok = true; closeModal(back);
            toast('انربط الحساب ✓ الرفع رح يكمّل لحاله لما يصير النت أقوى');
            return;
          }
          if (sync.state.error) throw new Error(sync.state.error);
          await reload();
          ok = true;
          closeModal(back);
          if (fromSetup) {
            if (S.users.length) { toast('رجعت معلوماتك من السحابة'); renderLogin(); }
            else toast('دخلت، بس ما في معلومات محفوظة بالسحابة لسا', true);
          } else toast('صار الحفظ السحابي شغال');
        } catch (err) {
          warn.hidden = false; warn.textContent = /load failed|failed to fetch/i.test(err.message) ? 'الاتصال انقطع. تأكد من النت وجرّب كمان مرة' : (err.message || 'ما زبط الدخول');
          btn.disabled = false; btn.textContent = 'دخول';
        }
      });
    });
    back._onClose = () => resolve(ok);
  });
}

function adminCloud(outer) {
  outer.innerHTML = '<div id="cl-main"></div><div id="cl-staff"></div>';
  const body = outer.querySelector('#cl-main');
  if (sync.account() && !sync.account().staff) staffLinkSection(outer.querySelector('#cl-staff'));
  const draw = () => {
    if (!body.isConnected) { off(); return; }
    const acc = sync.account(), st = sync.state;
    if (!sync.configured()) { body.innerHTML = '<p class="muted">الحفظ السحابي مش مجهز لسا.</p>'; return; }
    if (!acc) {
      body.innerHTML = `<p>المعلومات محفوظة على هذا الجهاز بس. اربطه بالحساب السحابي عشان تنحفظ على الإنترنت كمان، وترجع لو غيّرت الموبايل.</p>
        <button class="btn-primary btn-big" id="cl-in">☁️ ربط بالحساب السحابي</button>`;
      body.querySelector('#cl-in').onclick = async () => { await cloudSignInModal(false); draw(); };
      return;
    }
    body.innerHTML = `<div class="kv">
        <span>الحساب</span><span dir="ltr">${acc.staff ? 'جهاز موظف (برابط المالك)' : esc(acc.email)}</span>
        <span>آخر حفظ</span><span>${st.lastSync ? dtm(st.lastSync) : '—'}</span>
        <span>بانتظار الرفع</span><span class="num">${st.pending}</span>
      </div>
      ${st.error ? `<p class="warn">${esc(st.error)}</p>` : ''}
      <p class="muted">كل بيعة وتعديل بيتخزن على الجهاز فوراً، وبينرفع للسحابة لحاله لما يكون في نت. على جهاز جديد: شاشة "تجهيز أول مرة" ← "عندي حساب سحابي".</p>
      <button class="btn-primary btn-big" id="cl-now" ${st.busy ? 'disabled' : ''}>${st.busy ? 'عم نحفظ…' : 'احفظ هلأ'}</button>
      <button class="btn-ghost btn-big" id="cl-out">فصل هذا الجهاز عن السحابة</button>`;
    if (!body.parentElement.querySelector('#cl-staff').childElementCount && !acc.staff) staffLinkSection(body.parentElement.querySelector('#cl-staff'));
    body.querySelector('#cl-now').onclick = async () => { const n = await sync.syncNow(); if (n) await onCloudChanges(); };
    body.querySelector('#cl-out').onclick = async () => {
      if (!(await askPin('فصل عن السحابة', 'المعلومات بتضل على الجهاز، بس ما رح تنحفظ بالسحابة لحد ما ترجع تربطه.', 'فصل'))) return;
      sync.signOut();
    };
  };
  const off = sync.onChange(draw);
  draw();
}

// One-time import of the days before the system: daily sales totals, purchase invoices and expenses.
// Fixed ids, so importing twice changes nothing. No stock moves and no shift, so stock and drawer stay as counted.
async function importLegacy(text) {
  let d; try { d = JSON.parse(text); } catch { d = null; }
  if (d?.type !== 'hufhuf-legacy' || !Array.isArray(d.sales)) { toast('هاد مش ملف أرقام الأيام الأولى', true); return; }
  const sum = (a, k) => a.reduce((t, r) => t + (r[k] || 0), 0);
  const ok = await confirmModal('أرقام الأيام الأولى', `من ${d.from} لـ ${d.to}:<br>مبيعات ${fmt(sum(d.sales, 'totalFils'))} (${d.sales.length} يوم/قسم)<br>مشتريات ${fmt(sum(d.purchases, 'totalFils'))} (${d.purchases.length} فاتورة)<br>مصاريف ${fmt(sum(d.expenses, 'amountFils'))}<br><br>بتدخل على الأداء والربح بس، المخزون والدرج ما بيتغيروا.`, 'دخّلهم');
  if (!ok) return;
  const ops = [];
  let bean = newest(supplies().filter(isBean));
  if (!bean && d.purchases.some(b => b.lines.some(l => l.sku === '@bean'))) {
    bean = { sku: nextSku(), name: 'بن العميد', category: 'hot', department: 'goods', price_fils: null, barcode: null, status: 'supply', units_per_pack: null, parent_sku: null, updatedAt: nowISO() };
    S.products.push(bean);
  }
  if (bean) {
    const last = d.purchases.filter(b => b.lines.some(l => l.sku === '@bean')).sort((a, b) => b.at.localeCompare(a.at))[0];
    const line = last?.lines.find(l => l.sku === '@bean');
    if (line && !(bean.last_bought_at > last.at)) { bean.cost_fils = Math.round(line.totalFils / line.qty * BAG_KG); bean.last_bought_at = last.at; }
    bean.updatedAt = nowISO();
    ops.push({ store: 'products', value: bean });
  }
  for (const r of d.sales) ops.push({ store: 'sales', value: r });
  for (const r of d.purchases) ops.push({ store: 'purchases', value: { ...r, lines: r.lines.map(l => (l.sku === '@bean' ? { ...l, sku: bean.sku, name: bean.name } : l)) } });
  for (const r of d.expenses) ops.push({ store: 'expenses', value: r });
  ops.push(logEvent('legacy_import', { from: d.from, to: d.to, sales: d.sales.length, purchases: d.purchases.length, expenses: d.expenses.length }));
  await db.putMany(ops);
  await reload();
  toast('دخلت أرقام الأيام الأولى ✓ شوفها بـ 📊 الأداء ← الكل');
}

function adminBackup(body) {
  body.innerHTML = `<p>البيانات محفوظة على هذا الجهاز. لحد ما نربط السحابة، نزّل نسخة احتياطية كل يوم وخزّنها برا الجهاز.</p>
    <button class="btn-primary btn-big" id="bj">نسخة كاملة (JSON)</button>
    <button class="btn-big" id="bc" style="margin-top:8px">المبيعات (CSV للإكسل)</button>
    <button class="btn-big" id="br" style="margin-top:8px">استرجاع من نسخة (بيمسح الموجود)</button>
    <h3>📥 أرقام الأيام الأولى (قبل السستم)</h3>
    <p class="muted" style="font-size:.85rem">ملف hufhuf-old-days.json: مبيعات كل يوم، فواتير الشراء، والمصاريف من أول يوم دوام. بيدخلوا على مؤشرات الأداء بدون ما يغيّروا المخزون أو الدرج. إذا دخّلته مرتين ما بيتكرر.</p>
    <button class="btn-big" id="bl">📥 دخّل أرقام الأيام الأولى</button><input type="file" id="blf" accept=".json,application/json" hidden>`;
  body.querySelector('#bl').onclick = () => body.querySelector('#blf').click();
  body.querySelector('#blf').onchange = async e => { const file = e.target.files[0]; e.target.value = ''; if (file) importLegacy(await file.text()); };
  body.querySelector('#br').onclick = () => restoreFlow(true);
  const stamp = () => new Date().toISOString().slice(0, 16).replace(/[:T]/g, '-');
  body.querySelector('#bj').onclick = async () => download(`hufhuf-backup-${stamp()}.json`, JSON.stringify(await db.dumpAll(), null, 1), 'application/json');
  body.querySelector('#bc').onclick = async () => {
    const [sales, voids] = await Promise.all([db.all('sales'), db.all('voids')]);
    const voided = new Set(voids.map(v => v.saleId));
    const q = v => `"${String(v ?? '').replace(/"/g, '""')}"`;
    const rows = [['رقم', 'التاريخ', 'الموظف', 'النوع', 'الدفع', 'ملغاة', 'الصنف', 'القسم', 'الكمية', 'سعر الحبة', 'المجموع']];
    for (const s of sales.sort((a, b) => a.at.localeCompare(b.at))) for (const l of s.lines) {
      rows.push([s.no, dtm(s.at), s.userName, s.kind === 'gift' ? 'هدية' : 'بيع', METHOD_NAME[s.method], voided.has(s.id) ? 'نعم' : '', l.name, l.department === 'tobacco' ? 'دخان' : 'بضاعة', l.qty, fmt(l.unitFils), fmt(l.qty * l.unitFils)]);
    }
    download(`hufhuf-sales-${stamp()}.csv`, '﻿' + rows.map(r => r.map(q).join(',')).join('\n'), 'text/csv');
  };
}

// Restore a JSON backup. On a device with data the owner has already passed the PIN (admin).
function restoreFlow(hasData) {
  const input = document.createElement('input');
  input.type = 'file'; input.accept = 'application/json,.json';
  input.onchange = async () => {
    const file = input.files[0]; if (!file) return;
    let dump;
    try { dump = JSON.parse(await file.text()); } catch { toast('الملف مش نسخة احتياطية صحيحة', true); return; }
    if (!db.isBackup(dump)) { toast('الملف مش نسخة احتياطية من هُفهف', true); return; }
    const body = `النسخة فيها ${dump.sales.length} فاتورة، ${dump.users.length} مستخدم، ${dump.products.length} صنف، ${dump.shifts.length} شفت.`
      + (hasData ? '<br><b>كل البيانات الموجودة على هذا الجهاز رح تنمسح وتنستبدل.</b>' : '');
    if (!(await (hasData ? askPin('استرجاع نسخة', body + '<br>أول إشي بتنزل نسخة من الموجود هلأ عشان ما يضيع إشي.', 'استرجاع') : confirmModal('استرجاع نسخة', body, 'استرجاع')))) return;
    if (hasData) download(`hufhuf-before-restore-${dayOf(nowISO())}.json`, JSON.stringify(await db.dumpAll()), 'application/json');
    await restoreDump(dump);
  };
  input.click();
}
async function restoreDump(dump) {
  await db.replaceAll(dump);
  $('#modal-root').innerHTML = '';
  S.cart = []; S.user = null;
  await reload();
  toast('رجعت البيانات');
  if (!S.users.length) renderSetup(); else renderLogin();
}
window.__hufhufRestore = restoreDump; // used by automated tests only

init();
