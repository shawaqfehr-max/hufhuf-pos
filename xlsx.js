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

// The filled count sheet → { at, rows } exactly as typed; the app decides what each cell means.
const COUNT = { sku: 'رقم الصنف', barcode: 'الباركود', more: 'باركود ثاني', name: 'الصنف', cat: 'القسم', cost: 'سعر التكلفة', price: 'سعر البيع', count: 'الموجود', oBarcode: 'أصل الباركود', oName: 'أصل الاسم', oCat: 'أصل القسم', oCost: 'أصل التكلفة', oPrice: 'أصل البيع' };
export async function readCount(buf) {
  for (const s of await readSheets(buf)) for (const [head, cells] of s.rows) {
    const col = {}; for (const k in COUNT) for (const [c, x] of cells) if (typeof x === 'string' && norm(x) === norm(COUNT[k])) col[k] = c;
    if (!col.sku || !col.name || !col.count) continue;
    const missing = Object.keys(COUNT).filter(k => !col[k]); if (missing.length) throw new Error(`ناقص عمود من الورقة: ${missing.map(k => COUNT[k]).join('، ')}. لا تحذفوا أعمدة`);
    const at = [...(s.rows.get(1)?.values() || [])].find(x => /^\d{4}-\d\d-\d\dT/.test(x)) || null, rows = [], str = x => (x == null ? null : String(x).trim());
    for (const [r, c] of s.rows) {
      if (r <= head || (c.size === 1 && c.has(col.sku))) continue;
      const g = k => c.get(col[k]) ?? null;
      const row = { r, sku: str(g('sku')), barcode: code(g('barcode')), more: g('more') == null ? [] : (typeof g('more') === 'number' ? [code(g('more'))] : String(g('more')).split(/[\/،,\s]+/).filter(Boolean)), name: str(g('name')), cat: str(g('cat')), cost: g('cost'), price: g('price'), count: g('count'), o: { barcode: code(g('oBarcode')), name: str(g('oName')), cat: str(g('oCat')), cost: g('oCost'), price: g('oPrice') } };
      if (row.sku || row.name || [row.count, row.cost, row.price, row.barcode].some(v => v != null)) rows.push(row);
    }
    if (!rows.length) throw new Error('الورقة فاضية');
    return { at, rows };
  }
  throw new Error('هاد مش ملف الجرد. نزّله من 📤 إكسل بشاشة المطابقة وعبّيه');
}

/* ---- writing: one right-to-left sheet, for the stock count ---- */
const crcT = Array.from({ length: 256 }, (_, n) => { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; return c >>> 0; });
const crc32 = u => { let c = 0xFFFFFFFF; for (const b of u) c = crcT[(c ^ b) & 255] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; };
function zip(files) { // stored, not compressed: small files, and every phone can make them
  const enc = new TextEncoder(), parts = [], dir = []; let at = 0;
  const le = (...v) => { const b = []; for (const [n, x] of v) for (let i = 0; i < n; i++) b.push(Math.floor(x / 256 ** i) & 255); return new Uint8Array(b); };
  for (const [name, text] of files) {
    const n = enc.encode(name), d = enc.encode(text), c = crc32(d), head = [[2, 20], [2, 0x0800], [2, 0], [2, 0], [2, 0x21], [4, c], [4, d.length], [4, d.length], [2, n.length], [2, 0]];
    parts.push(le([4, 0x04034b50], ...head), n, d); dir.push(le([4, 0x02014b50], [2, 20], ...head, [2, 0], [2, 0], [2, 0], [4, 0], [4, at]), n);
    at += 30 + n.length + d.length;
  }
  const size = dir.reduce((a, x) => a + x.length, 0), all = [...parts, ...dir, le([4, 0x06054b50], [2, 0], [2, 0], [2, files.length], [2, files.length], [4, size], [4, at], [2, 0])];
  const out = new Uint8Array(all.reduce((a, x) => a + x.length, 0)); let p = 0; for (const x of all) { out.set(x, p); p += x.length; }
  return out;
}
const X = s => String(s).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
// rows: arrays of text | number | null | { f: formula, v: its value now }. Text (barcodes too) stays text.
export function writeSheet(name, rows, { widths = [], bold = new Set(), head = 0, text = new Set(), fill = new Set(), hide = new Set() } = {}) {
  const H = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n', M = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main', R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships', P = 'http://schemas.openxmlformats.org/package/2006';
  const cell = (v, c, r, s) => { const ref = String.fromCharCode(65 + c) + (r + 1);
    if (v == null || v === '') return `<c r="${ref}" s="${s}"/>`;
    if (typeof v === 'object') return `<c r="${ref}" s="${s}"${typeof v.v === 'number' ? '' : ' t="str"'}><f>${X(v.f)}</f><v>${X(v.v)}</v></c>`;
    return typeof v === 'number' ? `<c r="${ref}" s="${s}"><v>${v}</v></c>` : `<c r="${ref}" s="${s}" t="inlineStr"><is><t>${X(v)}</t></is></c>`; };
  const sheet = `${H}<worksheet xmlns="${M}"><sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><sheetViews><sheetView rightToLeft="1" workbookViewId="0">${head ? `<pane ySplit="${head}" topLeftCell="A${head + 1}" activePane="bottomLeft" state="frozen"/>` : ''}</sheetView></sheetViews>
<cols>${widths.map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"${hide.has(i) ? ' hidden="1"' : ''}/>`).join('')}</cols><sheetData>${rows.map((row, r) => `<row r="${r + 1}">${row.map((v, c) => cell(v, c, r, bold.has(r) ? 1 : r < head ? 0 : text.has(c) ? 3 : fill.has(c) ? 4 : 2)).join('')}</row>`).join('')}</sheetData><pageSetup paperSize="9" orientation="portrait" fitToWidth="1" fitToHeight="0"/></worksheet>`;
  return zip([
    ['[Content_Types].xml', `${H}<Types xmlns="${P}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>`],
    ['_rels/.rels', `${H}<Relationships xmlns="${P}/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="xl/workbook.xml"/></Relationships>`],
    ['xl/workbook.xml', `${H}<workbook xmlns="${M}" xmlns:r="${R}"><sheets><sheet name="${X(name)}" sheetId="1" r:id="rId1"/></sheets>${head ? `<definedNames><definedName name="_xlnm.Print_Titles" localSheetId="0">'${X(name)}'!$${head}:$${head}</definedName></definedNames>` : ''}</workbook>`],
    ['xl/_rels/workbook.xml.rels', `${H}<Relationships xmlns="${P}/relationships"><Relationship Id="rId1" Type="${R}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${R}/styles" Target="styles.xml"/></Relationships>`],
    ['xl/styles.xml', `${H}<styleSheet xmlns="${M}"><fonts count="2"><font><sz val="11"/><name val="Arial"/></font><font><b/><sz val="11"/><name val="Arial"/></font></fonts><fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFF1E7DA"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFFF9D6"/></patternFill></fill></fills><borders count="2"><border/><border><left style="thin"/><right style="thin"/><top style="thin"/><bottom style="thin"/></border></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="5"><xf xfId="0"/><xf xfId="0" fontId="1" fillId="2" borderId="1" applyFont="1" applyFill="1" applyBorder="1"/><xf xfId="0" borderId="1" applyBorder="1"/><xf xfId="0" numFmtId="49" fillId="3" borderId="1" applyNumberFormat="1" applyFill="1" applyBorder="1"/><xf xfId="0" fillId="3" borderId="1" applyFill="1" applyBorder="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`],
    ['xl/worksheets/sheet1.xml', sheet],
  ]);
}
