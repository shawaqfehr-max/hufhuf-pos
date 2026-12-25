// Reads a filled HUFHUF purchase template (.xlsx) on the phone itself: no library, nothing is uploaded anywhere.
// An .xlsx is a zip of XML files; browsers can unpack those on their own.
import { norm } from './search.js';

async function unzip(buf) {
  const v = new DataView(buf), u8 = new Uint8Array(buf);
  let e = buf.byteLength - 22;
  while (e >= 0 && v.getUint32(e, true) !== 0x06054b50) e--;
  if (e < 0) throw new Error('هاد مش ملف إكسل (xlsx)');
  const files = new Map();
  for (let i = 0, p = v.getUint32(e + 16, true); i < v.getUint16(e + 10, true); i++) {
    const nameLen = v.getUint16(p + 28, true);
    files.set(new TextDecoder().decode(u8.subarray(p + 46, p + 46 + nameLen)), { method: v.getUint16(p + 10, true), size: v.getUint32(p + 20, true), at: v.getUint32(p + 42, true) });
    p += 46 + nameLen + v.getUint16(p + 30, true) + v.getUint16(p + 32, true);
  }
  return async path => {
    const f = files.get(path); if (!f) return null;
    const start = f.at + 30 + v.getUint16(f.at + 26, true) + v.getUint16(f.at + 28, true);
    const raw = u8.subarray(start, start + f.size);
    if (f.method === 0) return new TextDecoder().decode(raw);
    if (typeof DecompressionStream === 'undefined') throw new Error('التلفون قديم وما بيقرا ملفات إكسل. حدّث نظام التلفون أو دخّل الملف من كمبيوتر');
    return new Response(new Blob([raw]).stream().pipeThrough(new DecompressionStream('deflate-raw'))).text();
  };
}
const xml = t => new DOMParser().parseFromString(t, 'application/xml');
const tags = (n, name) => [...n.getElementsByTagNameNS('*', name)];
const textOf = n => tags(n, 't').filter(t => t.parentNode.localName !== 'rPh').map(t => t.textContent).join('');
const colOf = ref => [...ref.replace(/\d/g, '')].reduce((a, c) => a * 26 + c.charCodeAt(0) - 64, 0);

// [{ name, rows: Map(rowNumber → Map(column → string | number)) }]
export async function readSheets(buf) {
  const file = await unzip(buf);
  const wb = await file('xl/workbook.xml'), rel = await file('xl/_rels/workbook.xml.rels');
  if (!wb || !rel) throw new Error('هاد مش ملف إكسل (xlsx)');
  const shared = tags(xml(await file('xl/sharedStrings.xml') || '<a/>'), 'si').map(textOf);
  const target = new Map(tags(xml(rel), 'Relationship').map(r => [r.getAttribute('Id'), r.getAttribute('Target')]));
  const out = [];
  for (const s of tags(xml(wb), 'sheet')) {
    const id = [...s.attributes].find(a => a.localName === 'id' && a.name !== 'sheetId')?.value, t = target.get(id) || '';
    const text = await file(t.startsWith('/') ? t.slice(1) : `xl/${t}`); if (!text) continue;
    const rows = new Map(); let r = 0;
    for (const row of tags(xml(text), 'row')) {
      r = Number(row.getAttribute('r')) || r + 1; const cells = new Map(); let c = 0;
      for (const cell of tags(row, 'c')) {
        c = cell.getAttribute('r') ? colOf(cell.getAttribute('r')) : c + 1;
        const type = cell.getAttribute('t'), val = tags(cell, 'v')[0]?.textContent;
        let x = type === 'inlineStr' ? textOf(cell) : type === 's' ? shared[+val] : val;
        if (x == null || String(x).trim() === '' || type === 'e') continue;
        if ((!type || type === 'n') && Number.isFinite(+x)) x = +x; else x = String(x).trim();
        cells.set(c, x);
      }
      if (cells.size) rows.set(r, cells);
    }
    out.push({ name: s.getAttribute('name'), rows });
  }
  return out;
}

const num = x => {
  if (typeof x === 'number') return x;
  const s = norm(x).replace(/[٫,]/g, '.').replace(/[^\d.]/g, '');
  return s && Number.isFinite(+s) ? +s : null;
};
const code = x => (typeof x === 'number' ? x.toFixed(0) : String(x ?? '').replace(/\s/g, '')) || null;
function day(x) { // → 'YYYY-MM-DD'
  if (x == null) return null;
  if (typeof x === 'number') return x > 40000 && x < 80000 ? new Date(Math.round((x - 25569) * 86400000)).toISOString().slice(0, 10) : undefined;
  const p = (norm(x).match(/\d+/g) || []).map(Number); if (p.length < 3) return undefined;
  const [y, m, d] = p[0] > 1900 ? p : [p[2] < 100 ? p[2] + 2000 : p[2], p[1], p[0]];
  const t = new Date(Date.UTC(y, m - 1, d)); return t.getUTCMonth() === m - 1 && t.getUTCDate() === d ? t.toISOString().slice(0, 10) : undefined;
}

const HEAD = { name: 'الصنف', qty: 'العدد', per: 'كم حبة بالعلبة', price: 'سعر العلبة', sell: 'سعر البيع للحبة', cat: 'القسم', code: 'الباركود' };
const META = { supplier: 'المورد', no: 'رقم الفاتوره', date: 'تاريخ الفاتورة', paid: 'المدفوع فعليا', note: 'ملاحظة' };
const same = (cell, label) => typeof cell === 'string' && norm(cell).startsWith(norm(label));

// The filled template → { supplier, no, date, note, totalFils, lines }, or { errors: [...] } naming each bad row.
export async function readPurchase(buf) {
  const sheets = await readSheets(buf);
  sheets.sort((a, b) => (norm(b.name) === norm('المشتريات')) - (norm(a.name) === norm('المشتريات')));
  let rows, headRow, col;
  for (const s of sheets) for (const [r, cells] of s.rows) {
    if (headRow) break;
    const at = {}; for (const k in HEAD) for (const [c, x] of cells) if (at[k] == null && same(x, HEAD[k])) at[k] = c;
    if (at.name && at.qty && at.price) { rows = s.rows; headRow = r; col = at; }
  }
  if (!headRow) return { errors: ['هاد مش قالب المشتريات. استعمل القالب مثل ما هو بدون تغيير العناوين'] };
  const meta = {}, errors = [], lines = [];
  for (const [r, cells] of rows) if (r < headRow) for (const [c, x] of cells) for (const k in META) if (meta[k] == null && same(x, META[k])) meta[k] = cells.get(c + 1);
  const date = day(meta.date); if (date === undefined) errors.push('تاريخ الفاتورة مش مفهوم، مثلاً 25/12/2026');
  for (const [r, cells] of rows) {
    if (r <= headRow) continue;
    const g = k => cells.get(col[k]), label = g('name') == null ? '' : String(g('name'));
    if (!label) { if (['qty', 'price', 'sell', 'code'].some(k => g(k) != null)) errors.push(`سطر ${r}: ناقص اسم الصنف`); continue; }
    const qty = num(g('qty')), price = num(g('price')), per = g('per') == null ? 1 : num(g('per')), sell = g('sell') == null ? null : num(g('sell'));
    const bad = [!(qty > 0) && 'العدد', !(per > 0) && 'كم حبة بالعلبة', !(price > 0) && 'سعر العلبة', g('sell') != null && !(sell > 0) && 'سعر البيع'].filter(Boolean);
    if (bad.length) { errors.push(`سطر ${r} (${label}): ناقص أو غلط: ${bad.join('، ')}`); continue; }
    lines.push({ label, qty: +(qty * per).toFixed(3), totalFils: Math.max(1, Math.round(qty * price * 1000)), sellFils: sell ? Math.round(sell * 1000) : null, barcode: code(g('code')), cat: g('cat') ? String(g('cat')) : null });
  }
  if (!lines.length && !errors.length) errors.push('الملف فاضي: ما في ولا صنف');
  let total = lines.reduce((a, l) => a + l.totalFils, 0);
  if (meta.paid != null && lines.length && !errors.length) {
    const paid = Math.round((num(meta.paid) || 0) * 1000);
    if (paid < total * 0.5 || paid > total * 1.3) errors.push(`المدفوع (${(paid / 1000).toFixed(3)}) بعيد كثير عن مجموع الأصناف (${(total / 1000).toFixed(3)}). تأكد من الأرقام`);
    else if (paid !== total) { // a discount or tax on the whole invoice is shared over the items
      const exact = lines.map(l => l.totalFils * paid / total); lines.forEach((l, i) => { l.totalFils = Math.floor(exact[i]); });
      const order = exact.map((x, i) => [x - Math.floor(x), i]).sort((a, b) => b[0] - a[0]); let left = paid - lines.reduce((a, l) => a + l.totalFils, 0);
      for (const [, i] of order) if (left-- > 0) lines[i].totalFils++;
      if (lines.some(l => l.totalFils <= 0)) errors.push('المدفوع أقل من اللازم'); total = paid;
    }
  }
  if (errors.length) return { errors };
  const str = x => (x == null ? null : typeof x === 'number' ? code(x) : String(x));
  return { supplier: str(meta.supplier), no: str(meta.no), date, note: str(meta.note), totalFils: total, lines };
}
