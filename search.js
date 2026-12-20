// Search in English or Arabic: "Marlboro", "مالبورو" and "مارلبورو" all find "Marlboro Red".
// Each group lists the ways one word can be written. Item names, prices and barcodes are never changed:
// these words only feed the search box. Any item added later is covered word by word too.
const GROUPS = [
  // tobacco
  ['marlboro', 'مارلبورو', 'مالبورو', 'مارلبرو', 'ملبورو', 'مارل', 'مالبرو'],
  ['winston', 'وينستون', 'ونستون', 'وينستن', 'ونستن'],
  ['ld', 'ال دي', 'إل دي', 'لدي', 'el de'],
  ['l&m', 'lm', 'ال ام', 'إل إم', 'لام', 'ال اند ام'],
  ['loft', 'لوفت'],
  ['gold', 'جولد', 'غولد', 'قولد'],
  ['coast', 'كوست', 'كوست'],
  ['kent', 'كنت', 'كينت'],
  ['advance', 'ادفانس', 'أدفانس'],
  ['parliament', 'بارليمنت', 'برلمان', 'بارلمنت', 'بارلامنت'],
  ['night', 'نايت'],
  ['elegance', 'اليغانس', 'اليجانس', 'إليجانس', 'اليقانس'],
  ['menthol', 'منثول', 'مينثول', 'نعنع'],
  ['compact', 'كومباكت', 'كمباكت'],
  ['one', 'ون', 'وان'],
  ['double', 'دبل', 'دابل'],
  ['mix', 'مكس', 'ميكس'],
  ['ultra', 'الترا', 'ألترا'],
  ['s100', '100', 'اس ١٠٠', 'طويل'],
  ['فرط', 'فرد', 'سيجارة', 'single', 'loose'],
  ['قداحة', 'ولاعة', 'lighter', 'قداحه'],
  // colours
  ['red', 'احمر', 'أحمر', 'رد', 'ريد'],
  ['blue', 'ازرق', 'أزرق', 'بلو'],
  ['white', 'ابيض', 'أبيض', 'وايت'],
  ['silver', 'فضي', 'سيلفر'],
  ['light', 'لايت', 'خفيف'],
  ['black', 'اسود', 'أسود', 'بلاك'],
  // hot drinks
  ['قهوة', 'coffee', 'كوفي', 'قهوه'],
  ['العميد', 'عميد', 'amid', 'alameed', 'ameed'],
  ['صغيرة', 'صغير', 'small', 'سمول'],
  ['كبيرة', 'كبير', 'large', 'big', 'لارج'],
  ['شاي', 'tea', 'تي', 'شاى'],
  ['نسكافيه', 'نسكافي', 'نسكفيه', 'nescafe', 'nescafé'],
  ['كرك', 'karak', 'كرك'],
  ['هوت', 'hot', 'ساخن'],
  ['شوكليت', 'شوكولاتة', 'شوكولاته', 'شوكلت', 'شوكولا', 'chocolate', 'choco', 'شوكو'],
  ['كابتشينو', 'كابوتشينو', 'كابتشينو', 'cappuccino', 'كابتشينوا'],
  ['يانسون', 'ينسون', 'anise', 'anis'],
  ['بابونج', 'بابونيج', 'chamomile', 'camomile'],
  ['زنجبيل', 'ginger', 'جنجر'],
  ['ليمون', 'lemon', 'ليمون'],
  ['كمون', 'cumin'],
  ['good', 'جود', 'قود', 'غود'],
  ['day', 'داي', 'دي'],
  ['كاسة', 'كاس', 'كوب', 'cup'],
  // cold drinks
  ['bm', 'بي ام', 'بيم'],
  ['kiva', 'كيفا', 'كيوا'],
  ['pepsi', 'بيبسي', 'ببسي', 'بيبسى'],
  ['7up', 'سفن اب', 'سفن أب', 'سفناب', 'seven up', '7 up'],
  ['boom', 'بوم'],
  ['luna', 'لونا'],
  ['red blue', 'ريد بلو', 'رد بلو'],
  ['code', 'كود'],
  ['عادي', 'regular', 'original'],
  ['جديد', 'new', 'نيو'],
  ['freeze', 'فريز', 'فريزي'],
  ['ماء', 'مي', 'مية', 'ميه', 'water', 'مويه', 'مياه'],
  ['ml', 'مل'],
  // snacks and sweets
  ['pringles', 'chips', 'شيبس', 'تشيبس', 'برينجلز', 'برنجلز', 'برينغلز', 'برنقلز'],
  ['biskrem', 'بسكريم', 'بيسكريم'],
  ['بكيت', 'باكيت', 'pack', 'باكيت'],
  ['darelo', 'داريلو', 'دارلو'],
  ['kinder', 'كيندر', 'كندر'],
  ['bueno', 'بوينو', 'بونو'],
  ['kitkat', 'كيت كات', 'كتكات', 'كيتكات', 'kit kat'],
  ['fingers', 'اصابع', 'أصابع', 'فينجرز'],
  ['loacker', 'لوكر', 'لواكر', 'لوكير'],
  ['hazelnut', 'بندق', 'هيزلنت'],
  ['snack', 'سناك'],
  ['bar', 'بار'],
  ['sandwich', 'ساندويش', 'ساندوتش', 'سندويش'],
  ['milk', 'حليب', 'ميلك'],
  ['vanilla', 'فانيلا', 'فانيليا'],
  ['milka', 'ميلكا', 'ملكا'],
  ['bounty', 'باونتي', 'بونتي'],
  ['يونكرز', 'يونكر', 'yonkers', 'younkers'],
  ['bubbly', 'بابلي', 'ببلي'],
  ['kat', 'كات'],
  ['tat', 'تات'],
  ['kombo', 'كومبو', 'combo'],
  ['mr', 'مستر', 'مسٹر'],
  ['enjoy', 'انجوي', 'إنجوي'],
  ['mega', 'ميجا', 'ميغا', 'ميقا'],
  ['لبنة', 'labneh', 'لبنه'],
  ['أعشاب', 'اعشاب', 'herbs', 'زعتر'],
  ['ملح', 'salt', 'مالح'],
  ['خل', 'vinegar'],
  ['snips', 'chips', 'شيبس', 'تشيبس', 'سنيبس', 'سنبس'],
  ['حار', 'spicy', 'hot chili', 'حراق'],
  ['حلو', 'sweet'],
  ['honey', 'عسل', 'هني'],
  ['halls', 'هولز', 'هالز'],
  ['كرز', 'cherry', 'تشيري'],
  ['نعنع', 'mint', 'منت'],
  ['extra', 'اكسترا', 'إكسترا', 'علكة', 'علكه', 'gum'],
  ['excellent', 'اكسلنت', 'إكسلنت', 'اكسيلنت'],
  ['بطيخ', 'watermelon', 'بطيخة'],
  ['بابيتا', 'papita', 'بابيته'],
  ['كراميل', 'caramel', 'كرميل'],
  ['جوردينيا', 'جاردينيا', 'gardenia', 'gordenia', 'جردينيا'],
  ['إندومي', 'اندومي', 'indomie', 'اندومى', 'نودلز', 'noodles'],
  ['rollana', 'رولانا', 'رولنا'],
  ['جوز', 'coconut', 'كوكونت'],
  ['هند', 'هند'],
  ['molto', 'مولتو', 'ملتو'],
  ['جيلي', 'jelly', 'جلي'],
  ['بزر', 'بذر', 'seeds', 'بزورات'],
  ['مصري', 'egyptian'],
  ['شمس', 'sunflower', 'دوار'],
  ['puff', 'بف', 'باف'],
  ['rocky', 'روكي'],
  ['doritos', 'chips', 'شيبس', 'تشيبس', 'دوريتوس', 'دوريتس'],
  ['جبنة', 'جبنه', 'cheese', 'تشيز'],
  ['lays', 'chips', 'شيبس', 'تشيبس', 'ليز', 'لايز', 'لييز', "lay's"],
  ['كاتشب', 'كتشب', 'ketchup'],
  ['cantina', 'chips', 'شيبس', 'تشيبس', 'كانتينا', 'كنتينا'],
  ['أسود', 'اسود', 'black'],
  ['cheezers', 'chips', 'شيبس', 'تشيبس', 'تشيزرز', 'شيزرز'],
  ['cheezy', 'تشيزي', 'شيزي'],
  ['بوشار', 'فشار', 'popcorn', 'بوب كورن'],
  ['grandy', 'جراندي', 'غراندي', 'قراندي'],
  ['دريم', 'dream', 'دريم'],
  ['ماجيستو', 'majesto', 'ماجستو'],
  ['بريك', 'break', 'بريك'],
  ['دائرة', 'دايرة', 'مدور', 'round'],
  ['مربع', 'square'],
  ['ريزو', 'rizo', 'riso'],
  ['إصبعين', 'اصبعين', 'two fingers'],
  ['adore', 'ادور', 'أدور'],
  ['كيك', 'cake', 'كيكة'],
  ['توست', 'toast'],
  ['زلوم', 'zaloum', 'zloum'],
  ['دونات', 'donut', 'دونت', 'doughnut'],
  ['فراولة', 'فراوله', 'strawberry'],
  ['hipin', 'هيبين', 'هايبن', 'هيبن'],
  ['twix', 'تويكس', 'توكس'],
  ['snickers', 'سنيكرز', 'سنكرز'],
  ['galaxy', 'جالكسي', 'غالاكسي', 'جلاكسي', 'قالاكسي'],
  ['فلونس', 'flowpack', 'فلونز', 'flones'],
  ['pound', 'باوند'],
  ['alaska', 'الاسكا', 'ألاسكا'],
  ['معمول', 'maamoul', 'mamoul'],
  ['شعيرية', 'شعيريه', 'vermicelli', 'شعرية'],
  ['مكسرات', 'nuts', 'مكسرات'],
  ['ميني', 'mini'],
  ['عطر', 'perfume', 'برفان'],
];

// Arabic letters that are written more than one way are treated as the same letter.
export function norm(s) {
  return String(s ?? '').toLowerCase()
    .replace(/[ً-ْـ]/g, '')     // vowel marks and stretching
    .replace(/[أإآٱ]/g, 'ا').replace(/ة/g, 'ه').replace(/ى/g, 'ي').replace(/ؤ/g, 'و').replace(/ئ/g, 'ي')
    .replace(/[٠-٩]/g, d => '٠١٢٣٤٥٦٧٨٩'.indexOf(d))
    .replace(/[‎‏]/g, '').replace(/\s+/g, ' ').trim();
}
const squash = s => s.replace(/[\s'&.-]/g, '');

const BY_WORD = new Map();
for (const g of GROUPS) {
  const all = g.map(norm);
  for (const w of all) BY_WORD.set(squash(w), [...new Set([...(BY_WORD.get(squash(w)) || []), ...all])]);
}

// Everything one name can be searched by: the name itself plus each word's other spellings.
const cache = new Map();
export function searchText(name) {
  if (cache.has(name)) return cache.get(name);
  const n = norm(name), words = n.split(' ');
  const extra = [];
  for (let i = 0; i < words.length; i++) {
    for (const span of [words[i], words.slice(i, i + 2).join(' ')]) {
      const hit = BY_WORD.get(squash(span)); if (hit) extra.push(...hit);
    }
  }
  const text = [n, ...extra].join(' | ');
  const out = text + ' | ' + squash(text);
  cache.set(name, out);
  return out;
}

// How well a name fits what was typed: 2 = every word is a whole word of it, 1 = every word starts one of its words, 0 = no.
const wordsOf = name => { const t = searchText(name); return t.split(/[\s|]+/).filter(Boolean); };
export function score(name, query) {
  const q = norm(query); if (!q) return 1;
  const ws = wordsOf(name); let exact = true;
  for (const w of q.split(' ')) {
    const sw = squash(w);
    if (ws.some(x => x === w || x === sw)) continue;
    if (ws.some(x => x.startsWith(w) || x.startsWith(sw))) { exact = false; continue; }
    return 0;
  }
  return exact ? 2 : 1;
}
// If some items match the words exactly, only those are shown ("مي" shows water, not "Mix").
export function find(list, query, nameOf = p => p.name, extra = () => false) {
  const sc = list.map(p => [p, extra(p) ? 2 : score(nameOf(p), query)]).filter(x => x[1]);
  const best = sc.some(x => x[1] === 2) ? 2 : 1;
  return sc.filter(x => x[1] >= best).map(x => x[0]);
}
export const matches = (name, query) => score(name, query) > 0;
