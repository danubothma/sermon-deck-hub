// Word notes -> slide plan -> PowerPoint, in the browser. The layout rules are a port of the
// sermon-deck skill's deck.py; test/check.mjs compares the two.

// ---------------------------------------------------------------- zip
const dec = new TextDecoder(), enc = new TextEncoder();
const pipe = async (bytes, stream) =>
  new Uint8Array(await new Response(new Blob([bytes]).stream().pipeThrough(stream)).arrayBuffer());

export async function unzip(buf) {
  const u = new Uint8Array(buf), v = new DataView(u.buffer, u.byteOffset, u.byteLength), out = new Map();
  let e = u.length - 22;
  while (e >= 0 && v.getUint32(e, true) !== 0x06054b50) e--;
  if (e < 0) throw new Error('not a zip file');
  let p = v.getUint32(e + 16, true);
  for (let n = v.getUint16(e + 10, true); n; n--) {
    const method = v.getUint16(p + 10, true), size = v.getUint32(p + 20, true), nl = v.getUint16(p + 28, true);
    const at = v.getUint32(p + 42, true), name = dec.decode(u.subarray(p + 46, p + 46 + nl));
    const start = at + 30 + v.getUint16(at + 26, true) + v.getUint16(at + 28, true), raw = u.subarray(start, start + size);
    if (!name.endsWith('/')) out.set(name, method ? await pipe(raw, new DecompressionStream('deflate-raw')) : raw);
    p += 46 + nl + v.getUint16(p + 30, true) + v.getUint16(p + 32, true);
  }
  return out;
}

const CRC = Uint32Array.from({ length: 256 }, (_, n) => {
  for (let k = 0; k < 8; k++) n = n & 1 ? 0xedb88320 ^ (n >>> 1) : n >>> 1;
  return n;
});
const crc32 = b => { let c = ~0; for (const x of b) c = CRC[(c ^ x) & 255] ^ (c >>> 8); return ~c >>> 0; };

export async function zip(files) {
  const parts = [], dir = [];
  let at = 0;
  for (const [name, data] of files) {
    const nm = enc.encode(name), z = await pipe(data, new CompressionStream('deflate-raw'));
    const h = new DataView(new ArrayBuffer(30)), c = new DataView(new ArrayBuffer(46));
    h.setUint32(0, 0x04034b50, true); c.setUint32(0, 0x02014b50, true); c.setUint16(4, 20, true);
    [[h, 4], [c, 6]].forEach(([d, o]) => {
      d.setUint16(o, 20, true); d.setUint16(o + 2, 0x800, true); d.setUint16(o + 4, 8, true);
      d.setUint16(o + 8, 0x21, true); d.setUint32(o + 10, crc32(data), true); d.setUint32(o + 14, z.length, true);
      d.setUint32(o + 18, data.length, true); d.setUint16(o + 22, nm.length, true);
    });
    c.setUint32(42, at, true);
    parts.push(h, nm, z); dir.push(c, nm);
    at += 30 + nm.length + z.length;
  }
  const size = dir.reduce((n, x) => n + x.byteLength, 0), e = new DataView(new ArrayBuffer(22));
  e.setUint32(0, 0x06054b50, true); e.setUint16(8, files.size, true); e.setUint16(10, files.size, true);
  e.setUint32(12, size, true); e.setUint32(16, at, true);
  return new Blob([...parts, ...dir, e], { type: 'application/vnd.openxmlformats-officedocument.presentationml.presentation' });
}

// ---------------------------------------------------------------- notes (.docx)
const ENT = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };
const unesc = s => s.replace(/&(#x[\da-f]+|#\d+|\w+);/gi, (m, e) =>
  e[0] !== '#' ? ENT[e] ?? m : String.fromCodePoint(e[1].toLowerCase() === 'x' ? parseInt(e.slice(2), 16) : +e.slice(1)));

export function parseXml(s) {
  const root = { n: '', a: {}, c: [] }, st = [root];
  const re = /<(\/?)([\w:.-]+)((?:\s+[\w:.-]+\s*=\s*(?:"[^"]*"|'[^']*'))*)\s*(\/?)>|([^<]+)/g;
  for (let m; (m = re.exec(s));) {
    const top = st[st.length - 1];
    if (m[5] !== undefined) top.c.push(unesc(m[5]));
    else if (m[1]) { if (st.length > 1) st.pop(); }
    else {
      const el = { n: m[2], a: {}, c: [] };
      for (const a of m[3].matchAll(/([\w:.-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)) el.a[a[1]] = unesc(a[2] ?? a[3]);
      top.c.push(el);
      if (!m[4]) st.push(el);
    }
  }
  return root;
}
export const kid = (e, n) => e?.c.find(x => x.n === n);
export function* walk(e, name, stop = []) {
  for (const x of e.c) {
    if (typeof x === 'string' || x.n === 'mc:Fallback' || stop.includes(x.n)) continue;
    if (x.n === name) yield x;
    yield* walk(x, name, stop);
  }
}

const RED = /^[C-F][0-9A-F](?:[0-4][0-9A-F]){2}$/i;
export const textOf = runs => runs.map(r => r[0]).join('').trim();
/** A run on a slide is [text, bold], or [text, bold, size] when a person chose the size: 1.2 is 1.2 times the size in the design. */
export const run = (t, b, size) => size ? [t, b, size] : [t, b];
export const merge = runs => runs.reduce((o, [t, b, size]) => {
  const last = o[o.length - 1];
  if (last && last[1] === b && last[2] === size) last[0] += t; else o.push(run(t, b, size));
  return o;
}, []);
export const trimRuns = runs => {
  const r = merge(runs);
  if (r.length) { r[0][0] = r[0][0].trimStart(); r[r.length - 1][0] = r[r.length - 1][0].trimEnd(); }
  return r.filter(x => x[0]);
};
/** A line of a list starts with its mark: a bullet, a tick, a dash, a number, or '|' for a line that only starts on the left. The mark is part of the words, so it stays with its line when someone types, splits or joins. */
const MARK = /^(?:[•▪✓➢❖◦|*–-]|(?:(?:\d{1,3}|[a-zA-Z]|[ivxIVX]{2,5})[.)])+\d*) /;
export const markOf = runs => (runs ?? []).map(r => r[0]).join('').match(MARK)?.[0] ?? '';
const isNumber = m => /[.)\d] $/.test(m);
/** The words without the hidden mark, to show them somewhere else than on the slide. */
export const shownText = runs => textOf(runs).replace(/^\| ?/, '');
/** The marks of the lines that stand in a list. A heading, a point and scripture have none, and one number on its own is a statement. */
export function marksOf(kind, blocks) {
  const from = { heading: 1, point: Infinity, scripture: Infinity }[kind] ?? 0, M = blocks.map((b, i) => i < from ? '' : markOf(b));
  return M.filter(isNumber).length > 1 ? M : M.map(m => isNumber(m) ? '' : m);
}
export const isSep = t => /^[-–—_ ]{3,}$/.test(t);

const val = (e, n) => kid(e, n)?.a['w:val'];
const roman = n => [[1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'], [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i']]
  .reduce((s, [v, r]) => { while (n >= v) { s += r; n -= v; } return s; }, '');
const letter = n => String.fromCharCode(97 + (n - 1) % 26).repeat(Math.ceil(n / 26));
const COUNT = { decimal: String, decimalZero: n => String(n).padStart(2, '0'), lowerLetter: letter, upperLetter: n => letter(n).toUpperCase(), lowerRoman: roman, upperRoman: n => roman(n).toUpperCase() };

// Word writes its bullets as letters of a symbol font
const BULLET = { '\uf0a7': '▪', '▪': '▪', '■': '▪', '\uf0fc': '✓', '✓': '✓', '✔': '✓', '\uf0d8': '➢', '➢': '➢', '\uf076': '❖', '❖': '❖', o: '◦', '◦': '◦', '○': '◦', '-': '-', '–': '–', '—': '–' };
/** Word keeps automatic numbers out of the text. Gives a function: paragraph -> its number or bullet as Word shows it ('2.', '•'), or ''. */
function numbering(files) {
  const read = n => files.has(n) ? parseXml(dec.decode(files.get(n))) : { c: [] }, xml = read('word/numbering.xml');
  const styles = new Map([...walk(read('word/styles.xml'), 'w:style')].map(s => [s.a['w:styleId'], s]));
  const lists = new Map([...walk(xml, 'w:abstractNum')].map(a => [a.a['w:abstractNumId'], a])), nums = new Map([...walk(xml, 'w:num')].map(n => [n.a['w:numId'], n]));
  const counts = new Map(), used = new Set(), at = (e, l) => e.c.find(x => x.n === 'w:lvl' && +x.a['w:ilvl'] === l);
  return p => {
    const pr = kid(p, 'w:pPr'), own = kid(pr, 'w:numPr'), style = val(pr, 'w:pStyle');
    let id = val(own, 'w:numId'), level = val(own, 'w:ilvl');
    for (let s = styles.get(style), n = 0; s && !(id && level) && n < 20; s = styles.get(val(s, 'w:basedOn')), n++) {
      const q = kid(kid(s, 'w:pPr'), 'w:numPr'); id ??= val(q, 'w:numId'); level ??= val(q, 'w:ilvl');
    }
    const num = nums.get(id), list = val(num, 'w:abstractNumId'), a = lists.get(list);
    if (!a) return '';
    const L = +(level ?? a.c.find(x => style && x.n === 'w:lvl' && val(x, 'w:pStyle') === style)?.a['w:ilvl'] ?? 0);
    const over = l => num.c.find(x => x.n === 'w:lvlOverride' && +x.a['w:ilvl'] === l), def = l => kid(over(l), 'w:lvl') ?? at(a, l);
    const start = l => +(val(over(l), 'w:startOverride') ?? val(def(l), 'w:start') ?? 1);
    if (!counts.has(list)) counts.set(list, []);
    const n = counts.get(list);                          // lists made from the same one count on, unless Word restarts them
    if (!used.has(id)) { used.add(id); num.c.forEach(x => { if (x.n === 'w:lvlOverride' && kid(x, 'w:startOverride')) delete n[x.a['w:ilvl']]; }); }
    n[L] = (n[L] ?? start(L) - 1) + 1; n.length = L + 1;
    const how = val(def(L), 'w:numFmt'), sign = (val(def(L), 'w:lvlText') ?? '').trim();
    if (how === 'bullet') return sign && (BULLET[sign] ?? '•');
    if (!COUNT[how]) return '';
    return sign.replace(/%(\d)/g, (_, k) => (COUNT[val(def(k - 1), 'w:numFmt')] ?? String)(n[k - 1] ?? start(k - 1)));
  };
}

/** {paras: [{i, style, auto, bullet, all: [[text, bold, red, highlighted]]}], red, highlight, h1}; auto: Word made the number. */
export async function readNotes(buf) {
  const files = await unzip(buf), doc = files.get('word/document.xml');
  if (!doc) throw new Error('not a Word document');
  const paras = [], numberOf = numbering(files);
  for (const p of walk(parseXml(dec.decode(doc)), 'w:p')) {
    const all = [], gone = ['w:p', 'w:moveFrom', 'w:del'];          // text that was moved or deleted with Track Changes on
    for (const r of walk(p, 'w:r', gone)) {
      const t = r.c.map(c => c.n === 'w:t' ? c.c.join('') : { 'w:tab': '\t', 'w:br': '\n', 'w:cr': '\n', 'w:noBreakHyphen': '-' }[c.n] ?? '').join('');
      const rp = kid(r, 'w:rPr'), b = kid(rp, 'w:b'), hl = kid(rp, 'w:highlight');
      if (t) all.push([t, !!b && !['0', 'false'].includes(b.a['w:val']), RED.test(kid(rp, 'w:color')?.a['w:val'] ?? ''),
        !!hl && hl.a['w:val'] !== 'none']);
    }
    if (!textOf(all) && p.c.some(x => gone.includes(x.n))) continue;
    const sign = numberOf(p), bullet = /^[^\w(]$/.test(sign) ? sign : '', no = bullet ? '' : sign, first = all.find(r => r[0].trim()), auto = !!no && !!first && !isRef(textOf(all));
    if (auto) all.unshift([no + ' ', ...first.slice(1)]);
    if (first) paras.push({ i: paras.length, style: val(kid(p, 'w:pPr'), 'w:pStyle') ?? '', auto, bullet, all });
  }
  const h1 = paras.find(p => p.style.toLowerCase() === 'heading1'), has = k => paras.some(p => p.all.some(r => r[k] && r[0].trim()));
  return { paras, red: has(2), highlight: has(3), h1: textOf(h1?.all.slice(+h1.auto) ?? []) };
}

/** Mark the paragraphs whose red ('red'), highlighted ('highlight') or either ('both') words go on screen. */
export function mark(notes, how) {
  for (const p of notes.paras) {
    p.runs = trimRuns(p.all.filter(r => (how !== 'highlight' && r[2]) || (how !== 'red' && r[3])).map(([t, b]) => [t, b]));
    p.on = !!textOf(p.runs);
  }
}

// ---------------------------------------------------------------- plan
// A scripture reference. With a verse any name will do (Joh. 3:16b NLV); a chapter alone needs a Bible book (Psalm 23), or "Stap 1" would be one. Same as deck.py.
const NAME = String.raw`[A-ZÀ-Ýa-zà-ÿ]+\.?(?:(?: van| of)? [A-ZÀ-Ýa-zà-ÿ]+\.?)?`, VERSE = String.raw`(?:\d+\s?:\s?)?\d+[a-z]?`, PART = `${VERSE}(?:\\s*[-–]\\s*${VERSE})?`;
const VERSION = String.raw`(?:\s+\(?[A-Z0-9]{2,7}(?: ?\d{2,4})?\)?)?`;
const BOOKS = 'Gen(?:esis)?|E[kx]s?|Eksodus|Exodus|Lev|Levitikus|Leviticus|Num|Numeri|Numbers|Deut|Deuteronomium|Deuteronomy|Jos|Josua|Josh|Joshua|Rig|Rigters|Judg|Judges|Rut|Ruth|Sam|Samuel|Kon|Konings|Kings|Kron|Kronieke|Chron|Chronicles|Esra|Ezra|Neh|Nehemia|Nehemiah|Est|Ester|Esther|Job|Ps|Psalms?|Spr|Spreuke|Prov|Proverbs|Pred|Prediker|Eccl|Ecclesiastes|Hoogl|Hooglied(?: van Salomo)?|Song of (?:Songs|Solomon)|Jes|Jesaja|Isa|Isaiah|Jer|Jeremia|Jeremiah|Klaagl|Klaagliedere|Lam|Lamentations|Eseg|Esegi[eë]l|Ezek|Ezekiel|Dan|Dani[eë]l|Hos|Hosea|Jo[eë]l|Am|Amos|Ob|Obad|Obadja|Obadiah|Jona|Jonah|Mig|Miga|Mic|Micah|Nah|Nahum|Hab|Habakuk|Habakkuk|Sef|Sefanja|Zeph|Zephaniah|Hag|Haggai|Sag|Sagaria|Zech|Zechariah|Mal|Maleagi|Malachi|Matt?|Matth?eus|Matthew|Mt|Mark|Markus|Luk|Lukas|Luke|Joh|Johannes|John|Hand|Handelinge|Acts|Rom|Romeine|Romans|Kor|Korinth?i[eë]rs|Cor|Corinthians|Gal|Galasi[eë]rs|Galatians|Ef|Efesi[eë]rs|Eph|Ephesians|Fil|Filippense|Phil|Philippians|Kol|Kolossense|Col|Colossians|Th?ess?|Th?essalonisense|Thessalonians|Tim|Timoteus|Timothy|Tit|Titus|Filem|Flm|Filemon|Philem|Phlm|Philemon|Heb|Hebre[eë]rs|Hebrews|Jak|Jakobus|Jas|James|Pet|Petrus|Peter|Jud|Judas|Jude|Op|Openb|Openbaring|Rev|Revelation';
const REF = new RegExp(`^\\s*(?:[1-3]\\s?)?(?:${NAME}\\s+\\d+\\s?:\\s?${PART}(?:\\s*[,;]\\s*${PART})*|(?:${BOOKS}|${BOOKS.toUpperCase()})\\.?\\s+\\d+(?:\\s*[-–]\\s*\\d+)?)${VERSION}\\s*$`);
export const LONG = 320;
export const isRef = t => REF.test(t) && t.length <= 40;
// A Bible reference with its verse in the same paragraph: after "sê:", a line break, a dash or a quote mark (SAID), or just a space and a capital (THEN). Same as deck.py.
const BIBLE = `(?:[1-3]\\s?)?(?:${BOOKS}|${BOOKS.toUpperCase()})\\.?\\s+\\d+`, VERSES = `\\s?:\\s?${PART}(?:\\s*[,;]\\s*${PART})*`;
const KNOWN = String.raw`\(?(?:AFR ?\d{2,4}|[A-Z]{2,5}\d{2,4}|NLV|NLT|NIV|ESV|N?KJV|AMPC?|Amp|MSG|Message|TPT|Passion|NASB|CSB|CEV|GNB|NRSV|RSV)\)?`;
const SAID = new RegExp(`^(${BIBLE}(?:${VERSES})?${VERSION})(?:\\s+(?:sê|says|lui|reads))?(?:\\s*:(?!\\s?\\d)\\s*|\\s*\\n\\s*|\\s+[-–—]\\s+|\\s*(?=["“„‘«]))`);
const THEN = new RegExp(`^(${BIBLE}${VERSES}(?![\\da-z])(?:\\s+${KNOWN}(?=\\s|[A-ZÀ-Ý][a-zà-ÿ])|(?!\\s+${KNOWN})))\\s*(?=…|\\.\\.|\\(?\\d+\\)?\\s+[A-ZÀ-Ý]|[A-ZÀ-Ý])`);          // a version can be stuck to the verse: NLVMaar
/** {ref, at}: the reference a text starts with, and where its verse begins (the end of the text if the verse is in the next paragraph); null if there is none. */
export function refOf(t) {
  if (isRef(t)) return { ref: t, at: t.length };
  const m = t.match(SAID) ?? t.match(THEN), verse = m && t.slice(m[0].length);
  if (!m || m[1].length > 40 || verse && !/^["“„‘«]/.test(verse) && verse.split(/\s+/).length < 3) return null;
  return { ref: m[1].replace(/\s*\n\s*/g, ' '), at: m[0].length };
}
const word = t => /[\p{L}\d]/u.test(t);
const allBold = runs => runs.some(r => r[1]) && runs.every(([t, b]) => b || !word(t));          // a plain full stop or space doesn't count
const numbered = t => /^\d+\.\s+\S/.test(t);
export const LIST = /^\s*(\S{1,3})\s*[—–-]\s*(\S.*)$/;

function linesOf(runs) {          // a paragraph with line breaks -> one block per line
  const out = [[]];
  for (const [t, b] of runs) t.split('\n').forEach((x, k) => { if (k) out.push([]); if (x) out[out.length - 1].push([x, b]); });
  return out.map(trimRuns).filter(l => l.length);
}
const cut = (runs, at) => runs.flatMap(([t, ...look]) => { const x = t.slice(at); at = Math.max(0, at - t.length); return x ? [[x, ...look]] : []; });          // the runs from a place in the text on
const after = (runs, at) => trimRuns(cut(runs, at));
const marked = (mark, runs) => merge([[mark + ' ', runs[0][1]], ...runs]);
/** The lines of a paragraph with their marks: Word's bullet, or '|' for three or more short lines typed under each other. */
function listLines(p) {
  const L = linesOf(p.runs), typed = L.length > 2 && L.every(l => textOf(l).length <= 90);
  if (p.item) return L.map((l, k) => marked(k ? '|' : p.bullet, l));          // a line break in a bullet stays under its words
  return p.auto || !typed ? L : L.map((l, k) => !k && /:$/.test(textOf(l)) ? l : marked('|', l));
}
const oneLine = runs => runs.map(([t, b]) => [t.replace(/\s*\n\s*/g, ' '), b]);          // a heading or reference is one paragraph
function refParts(ref, n) {
  const m = ref.trim().match(new RegExp(`^(.*?\\d+)\\s?:\\s?(.+?)(${VERSION})$`)), s = m?.[2].split(',').map(x => x.trim());
  return s?.length === n && !/[:;]/.test(m[2]) ? s.map(x => `${m[1]}:${x}${m[3]}`) : null;
}

/** Marked paragraphs -> slides: {kind, blocks: [runs, ...], src: [paragraph numbers], check?} */
export function classify(paras, series) {
  const out = [], P = paras.map(p => ({ ...p, t: textOf(p.runs), sep: isSep(textOf(p.all)) }));
  P.forEach((p, i) => { p.item = !!p.bullet && [P[i - 1], P[i + 1]].some(q => q?.on && q.bullet); });          // one bullet on its own is not a list
  const head = p => !p.item && (/^heading/i.test(p.style) && p.t.length <= 60 || allBold(p.runs) && p.t.length <= 90);
  // a short line that is all bold stays a heading ("JOHANNES 3:16 - GOD SE LIEFDE"), unless a quote or a line break shows the verse
  for (const p of P) { const r = refOf(p.t); p.ref = r && (r.at >= p.t.length || !head(p) || /["“„‘«\n]/.test(p.t.slice(r.ref.length, r.at + 1))) ? r : null; }
  const plain = p => p && p.on && !p.sep && !p.ref && !head(p) && (p.auto || !numbered(p.t));          // a list Word numbered stays together on one slide
  for (let i = 0; i < P.length;) {
    const p = P[i++];
    if (!p.on || p.sep) continue;
    if (p.ref && p.ref.at < p.t.length) { out.push({ kind: 'scripture', blocks: [[[p.ref.ref, true]], ...linesOf(after(trimRuns(p.runs), p.ref.at))], src: [p.i] }); continue; }
    if (p.ref) {
      p.runs = isRef(p.t) ? oneLine(p.runs) : [[p.ref.ref, true]]; p.t = textOf(p.runs);
      const v = [];
      while (P[i]?.on && !P[i].sep && !P[i].ref && !(v.length && head(P[i])) && (P[i].auto || P[i].item ? v.every(q => q.auto || q.item) : !numbered(P[i].t))) v.push(P[i++]);          // verses can be numbered by Word; numbered lines and bullets after a plain verse are points
      if (!v.length) { out.push({ kind: 'point', blocks: [p.runs], src: [p.i] }); continue; }
      const refs = refParts(p.t, v.length), total = v.reduce((n, q) => n + q.t.length, 0);
      if (refs || total > LONG) v.forEach((q, k) => out.push({
        kind: 'scripture', blocks: [[[refs?.[k] ?? p.t, true]], ...linesOf(q.runs)], src: [p.i, q.i],
        ...(!refs && v.length > 1 && { check: 'Set the verse numbers for this part.' }) }));
      else out.push({ kind: 'scripture', blocks: [p.runs, ...v.flatMap(q => linesOf(q.runs))], src: [p.i, ...v.map(q => q.i)] });
      continue;
    }
    const lines = linesOf(p.runs);
    if (lines.length > 1 && lines.every(l => LIST.test(textOf(l)))) { out.push({ kind: series.list ? 'list' : 'statement', blocks: series.list ? lines : listLines(p), src: [p.i] }); continue; }
    if (head(p)) {
      let j = i; const items = [];
      while (plain(P[j]) && linesOf(P[j].runs).every(l => textOf(l).length <= 90)) items.push(P[j++]);
      const sub = items.flatMap(listLines);
      if (sub.length > 1) { out.push({ kind: 'heading', blocks: [oneLine(p.runs), ...sub], src: [p.i, ...items.map(q => q.i)] }); i = j; continue; }
      const m = !p.auto && !numbered(p.t) && lines.length === 1 && p.t.match(/^(.+?[.?!])\s+(\S.*)$/);
      if (m) out.push({ kind: p.t === p.t.toUpperCase() ? 'point' : 'heading', blocks: [[[m[1], true]], [[m[2], true]]], src: [p.i] });
      else out.push({ kind: 'point', blocks: lines, src: [p.i] });
      continue;
    }
    if (!p.item && p.runs[0][1] && lines.length === 1 && word(textOf(p.runs.slice(1)))) {          // a bold lead-in and the rest
      out.push({ kind: 'heading', blocks: [trimRuns(p.runs.slice(0, 1)), trimRuns(p.runs.slice(1))], src: [p.i] }); continue;
    }
    const blocks = listLines(p), src = [p.i];            // short statements that follow each other share a slide
    let n = p.t.length;
    while (plain(P[i]) && (P[i].item || !P[i].runs[0][1]) && n + P[i].t.length <= LONG && blocks.length < 5) {
      n += P[i].t.length; blocks.push(...listLines(P[i])); src.push(P[i++].i);
    }
    out.push({ kind: 'statement', blocks, src });
  }
  return out;
}

export const norm = s => s.toLowerCase().replaceAll('&', 'en').replace(/[^a-zà-ÿ0-9]+/g, ' ').trim();
export function plan(notes, series) {
  const slides = classify(notes.paras, series), W = series.week_titles;
  if (W) {
    const m = notes.h1.match(/week\s*(\d+)\s*[:\-–]?\s*(.*)$/i), t = norm(m ? m[2] : notes.h1);
    const hit = W.find(n => series.week_texts[n].includes(t));
    slides.unshift({ kind: 'week', tpl: hit ?? W[m ? m[1] - 1 : 0] ?? W[0], blocks: [], src: [], ...(!hit && { check: 'Is this the right week title?' }) });
  }
  return [{ kind: 'cover', blocks: [], src: [] }, ...slides, { kind: 'cover', blocks: [], src: [] }];
}

/** Unmarked numbered lines that leave a gap: 1, 2 and 4 are marked, 3 is not. */
export function gaps(paras) {
  const N = paras.map(p => +(textOf(p.all).match(/^(\d+)\.\s+\S/)?.[1] ?? 0)), out = new Set();
  let last = -1;
  paras.forEach((p, i) => {
    if (!N[i] || !p.on) return;
    if (last >= 0 && N[i] > N[last] + 1) for (let k = last + 1; k < i; k++) if (!paras[k].on && N[k] > N[last] && N[k] < N[i]) out.add(k);
    last = i;
  });
  return out;
}

/** The numbered headings, when none of them is on a slide: the preacher may have forgotten to mark the main points. */
export function missedHeads(paras) {
  const H = paras.filter(p => { const t = textOf(p.all); return /^\d+[.)]\s+\S/.test(t) && t.length <= 90 && (allBold(p.all) || /^heading/i.test(p.style)); });
  return H.length > 1 && !H.some(p => p.on) ? H : [];
}
/** Notes that put almost nothing on the slides. Preachers normally mark 10 to 30 of every 100 lines. */
export const fewMarked = (paras, onSlides) => paras.length >= 20 && onSlides > 0 && onSlides <= 3;

// ---------------------------------------------------------------- fonts
export class Font {
  constructor(buf) {
    const v = this.v = new DataView(buf), T = {};
    for (let i = 0; i < v.getUint16(4); i++) {
      const p = 12 + 16 * i;
      T[String.fromCharCode(...new Uint8Array(buf, p, 4))] = v.getUint32(p + 8);
    }
    this.upem = v.getUint16(T.head + 18); this.numH = v.getUint16(T.hhea + 34); this.hmtx = T.hmtx; this.w = new Map();
    let best = 0, fmt = 0;
    for (let i = 0; i < v.getUint16(T.cmap + 2); i++) {
      const o = T.cmap + v.getUint32(T.cmap + 8 + 8 * i), f = v.getUint16(o);
      if ((f === 4 || f === 12) && (!best || f === 12)) { best = o; fmt = f; }
    }
    this.cm = best; this.fmt = fmt;
  }
  glyph(c) {
    const v = this.v, p = this.cm;
    if (this.fmt === 12) {
      for (let i = 0, q = p + 16; i < v.getUint32(p + 12); i++, q += 12)
        if (c >= v.getUint32(q) && c <= v.getUint32(q + 4)) return v.getUint32(q + 8) + c - v.getUint32(q);
      return 0;
    }
    const x2 = v.getUint16(p + 6);
    for (let i = 0; i < x2; i += 2) {
      if (c > v.getUint16(p + 14 + i)) continue;
      const s = p + 16 + x2 + i, start = v.getUint16(s), d = v.getUint16(s + x2), r = v.getUint16(s + 2 * x2);
      if (c < start) return 0;
      if (!r) return (c + d) & 0xffff;
      const g = v.getUint16(s + 2 * x2 + r + 2 * (c - start));
      return g ? (g + d) & 0xffff : 0;
    }
    return 0;
  }
  advance(ch) {
    if (!this.w.has(ch)) {
      const g = this.glyph(ch.codePointAt(0));
      this.w.set(ch, g ? this.v.getUint16(this.hmtx + 4 * Math.min(g, this.numH - 1)) : this.upem >> 1);
    }
    return this.w.get(ch);
  }
  width(t, size) { let n = 0; for (const c of t) n += this.advance(c); return n * size / this.upem; }
}

// ---------------------------------------------------------------- layout
const PX = 9525, PT = 4 / 3, SAFE = 0.95;
const sum = a => a.reduce((x, y) => x + y, 0), r1 = x => Math.round(x * 10) / 10;

/** Lays slides out on 1920x1080. A run here is [text, 'head'|'body', size, colour, bold]. */
export class Layout {
  constructor(series, fonts) {
    this.s = series; this.f = fonts; this.lead = series.lead ?? 1.4; this.cache = new Map();
    this.spc = { head: series.head_spacing ?? 0, body: series.body_spacing ?? 0 };
  }
  col(c) { return this.s.colours[c] ?? c; }
  width(t, fam, size, bold) {
    return this.f[bold && fam === 'body' ? 'bold' : fam].width(t, size * PT) + this.spc[fam] * size * PT * [...t].length;
  }
  lines(runs, w) {
    const out = [[]]; let cur = 0, pend = 0;
    for (const [t, fam, sz, , b] of runs) for (const part of t.split(/(\s+)/)) {
      if (!part) continue;
      if (!part.trim()) { pend += this.width(' ', fam, sz, b); continue; }
      const ww = this.width(part, fam, sz, b);
      if (cur && cur + pend + ww > w * SAFE) { out.push([part]); cur = ww; }
      else { out[out.length - 1].push(part); cur += pend + ww; }
      pend = 0;
    }
    return out;
  }
  pitch(p) { return p.lead ?? Math.max(...p.runs.map(r => r[2])) * this.lead; }
  paraH(p, w) { return this.lines(p.runs, w - (p.indent ?? 0)).length * this.pitch(p) * PT; }
  widest(ps) { return Math.max(...ps.flatMap(p => p.runs.flatMap(([t, fam, sz, , b]) => t.split(/\s+/).filter(Boolean).map(x => this.width(x, fam, sz, b))))); }
  ok(p, w) {
    w -= p.indent ?? 0;
    if (this.widest([p]) > w * SAFE) return false;
    const ls = this.lines(p.runs, w);
    return !(ls.length > 1 && ls.some(l => l.length === 1 && l[0].length <= 3) && p.runs[0][1] === 'head');
  }
  scaled(p, fit) { const f = p.set ?? fit; return { ...p, runs: p.runs.map(r => [r[0], r[1], r1(r[2] * f), r[3], r[4]]), lead: p.lead && p.lead * f, ...(p.list && { indent: p.indent * f }) }; }
  fit(blocks, [x0, y0, x1, y1], gap) {
    const w = x1 - x0; let f = 1;
    blocks = blocks.map(b => b.map(p => ({ ...p, set: undefined })));          // a size someone chose never changes the other text
    while (f > 0.6) {
      const bl = blocks.map(b => b.map(p => this.scaled(p, f)));
      if (sum(bl.flat().map(p => this.paraH(p, w))) + gap * (bl.length - 1) <= y1 - y0 && bl.flat().every(p => this.ok(p, w))) break;
      f = Math.round((f - 0.02) * 100) / 100;
    }
    return f;
  }
  balanced(ps, w) {
    if (ps.some(p => p.align !== 'ctr')) return w;
    const want = ps.map(p => this.lines(p.runs, w).length), same = x => ps.every((p, i) => this.lines(p.runs, x).length === want[i]);
    if (Math.max(...want) === 1) return w;
    let lo = Math.max(w * 0.4, this.widest(ps) / SAFE), hi = w;
    while (hi - lo > 4) { const mid = (lo + hi) / 2; if (same(mid)) hi = mid; else lo = mid; }
    const bw = Math.min(w, hi + 12);
    const lone = x => ps.some(p => { const ls = this.lines(p.runs, x); return ls.length > 1 && ls.some(l => l.length === 1 && l[0].length <= 3); });
    if (!lone(bw)) return bw;
    for (let x = Math.trunc(bw); x <= Math.trunc(w); x += 8) if (same(x) && !lone(x)) return x;
    return bw;
  }
  noOrphan(ps, w, least = 0.5) {
    const short = (p, ls, wrap) => {
      const [, fam, sz, , b] = p.runs[0], last = ls[ls.length - 1];
      return ls.length > 1 && (last.length === 1 || this.width(last.join(' '), fam, sz, b) < 0.25 * wrap || ls.some(l => l.length === 1 && l[0].length <= 3));
    };
    const base = ps.map(p => this.lines(p.runs, w).length);
    const bad = (x, ks) => ps.some((p, i) => this.lines(p.runs, x).length > base[i] + 1)
      || ks.some(k => ps.some(p => short(p, this.lines(p.runs, x * k / SAFE), x * k)));
    for (const ks of [[0.85, 0.9, 0.95, 1, 1.05, 1.1, 1.15, 1.2], [0.95, 1, 1.05, 1.1], [1, 1.05], [1]]) {
      let x = w;
      while (bad(x, ks) && x > w * least) x -= 4;
      if (!bad(x, ks)) return x;
    }
    return w;
  }
  /** A list is one block in the middle with its lines starting under each other: how far it starts from the left, and its width. */
  aside(ps, w) {
    const indent = Math.max(...ps.map(p => p.indent)), room = w - indent;
    for (const p of ps) p.indent = indent;
    const long = Math.max(...ps.map(p => sum(p.runs.map(([t, fam, sz, , b]) => this.width(t, fam, sz, b)))));
    if (long <= room * SAFE) return [(room - long) / 2, w - (room - long) / 2];
    const text = this.noOrphan(ps, room, 0.8);          // one long line doesn't make the whole list narrow
    return [(room - text) / 2, indent + text];
  }
  place(blocks, [x0, y0, x1, y1], gap, f, valign) {
    const w = x1 - x0, bl = blocks.map(b => b.map(p => this.scaled(p, f)));
    const at = bl.map(b => b[0].list && this.aside(b, w)), ws = bl.map((b, i) => at[i] ? at[i][1] : this.noOrphan(b, this.balanced(b, w))), hs = bl.map((b, i) => sum(b.map(p => this.paraH(p, ws[i]))));
    const total = sum(hs) + gap * (hs.length - 1);
    let y = valign === 'mid' ? y0 + (y1 - y0 - total) / 2 : y0;
    if (bl.flat().some(p => p.set)) y = Math.max(y, y0);          // text someone made too big for its area grows down, not off the top
    const boxes = bl.map((b, i) => {
      const box = { x: at[i] ? x0 + at[i][0] : b.every(p => p.align === 'ctr') ? x0 + (w - ws[i]) / 2 : x0, y, w: ws[i], h: hs[i], paras: b };
      y += hs[i] + gap; return box;
    });
    return { boxes, over: y - gap > 1060 || y - gap - total < 20 || bl.flat().some(p => p.set && this.widest([p]) > w - (p.indent ?? 0)) };
  }

  /** Everything stands in the middle, both ways. Scripture keeps to the top and the design's own side, and the lines of a list start on the left, as in Word (Danu, 31 Dec 2026). */
  spec(sl, alt) {
    const s = this.s, k = s[sl.kind] ? sl.kind : 'statement';
    const bare = q => /^[•▪✓➢❖◦|]/.test(markOf(q)) ? 2 : 0;          // a list line someone turned into another kind of slide
    const P = (q, fam, size, col, bold, align = 'l', lead) => ({ ...(bare(q) && { cut: 2 }), runs: cut(q, bare(q)).map(([t, b]) => [t, fam, size, col, bold && !!b]), align, lead, size, set: q[0]?.[2] });
    const M = marksOf(k, sl.blocks), em = PT * 1.05;
    // \ufe0e: without it PowerPoint on a Mac takes ▪ for an emoji and draws nothing
    const line = (q, i, size, col, lead, tall) => {
      if (!M[i]) return P(q, 'body', size, col, true, 'ctr', lead);
      const m = M[i].trim(), mark = { '|': '', '*': '•', '▪': '▪\ufe0e' }[m] ?? m, words = cut(q, M[i].length);
      const p = P(words.length ? words : [['\u200b', false]], 'body', size, col, true, 'l', tall);          // a new line without words still needs a height
      return { ...p, set: q[0][2], list: true, cut: M[i].length, mark, indent: mark ? Math.max(size * em, this.width(m, 'body', size, p.runs[0][4]) + size * PT * 0.45) : 0 };
    };
    const bunch = (ps, apart) => ps.reduce((o, p) => { const last = o.at(-1); if (last && last[0].list === p.list && (p.list || !apart)) last.push(p); else o.push([p]); return o; }, []);
    if (k === 'point') {
      const d = s.point[alt.point++ % s.point.length];
      return { d, group: k, gap: 0, valign: 'mid', blocks: [sl.blocks.map(q => P(q, 'head', d.size, d.colour, false, 'ctr'))] };
    }
    if (k === 'heading') {
      const d = s.heading[alt.heading++ % s.heading.length], sub = sl.blocks.slice(1);
      const lead = d.sub_size * this.lead + (sub.length > 1 ? d.sub_size * 0.35 : 0);
      return { d, gap: 28, valign: 'mid', blocks: [[P(sl.blocks[0] ?? [], 'head', d.size, d.colour, false, 'ctr')],
        ...bunch(sub.map((q, i) => line(q, i + 1, d.sub_size, d.sub_colour, lead, lead)))] };
    }
    const d = s[k];
    if (k === 'scripture') {
      const v = sl.blocks.slice(1);
      return { d, group: k, gap: d.gap ?? 36, valign: 'top', blocks: [[P(sl.blocks[0] ?? [], 'head', d.ref_size, d.ref_colour, false, d.align)],
        ...(v.length ? [v.map(q => P(q, 'body', d.size, d.colour, true, d.align))] : [])] };
    }
    const ps = sl.blocks.map((q, i) => line(q, i, d.size, d.colour, undefined, d.size * (this.lead + 0.35)));
    return { d, group: 'statement', gap: d.gap || (M.some(Boolean) ? 28 : 0), valign: 'mid', blocks: bunch(ps, d.gap) };
  }
  list(sl) {                      // letters right-aligned, dashes, text left-aligned: three boxes, one line pitch
    const d = this.s.list, [x0, y0, x1, y1] = d.area, set = sl.blocks[0]?.[0]?.[2]; let size = r1(d.size * (set ?? 1)), lw, tw, dw, gap;
    const rows = sl.blocks.map(b => {
      const [, l, rest] = textOf(b).match(LIST), m = rest.match(/^(\S+?[.:!?])\s*(.*)$/);
      return m ? [l, m[1], m[2]] : [l, '', rest];
    });
    for (;; size--) {
      tw = Math.max(...rows.map(([, w, q]) => this.width(w + ' ', 'body', size, true) + this.width(q, 'body', size)));
      lw = Math.max(...rows.map(r => this.width(r[0], 'head', size * 1.6)));
      dw = this.width('—', 'body', size); gap = size * PT * 0.5;
      if (lw + dw + tw + 2 * gap <= (x1 - x0) * SAFE || size <= 32 || set) break;
    }
    const lead = size * 1.6 * this.lead, h = lead * PT * rows.length, y = y0 + (y1 - y0 - h) / 2, dx = x0 + lw + gap, tx = dx + dw + gap;
    const box = (x, w, align, f) => ({ x, y, w, h, paras: rows.map(r => ({ align, lead, size: d.size, runs: f(r) })) });
    return { boxes: [box(x0, lw, 'r', r => [[r[0], 'head', size * 1.6, d.letter_colour, false]]),
      box(dx, dw + 4, 'l', () => [['—', 'body', size, d.colour, false]]),
      box(tx, x1 - tx, 'l', r => [[r[1] + ' ', 'body', size, d.colour, true], [r[2], 'body', size, d.colour, false]].filter(q => q[0].trim()))],
      over: h > y1 - y0 || !!set && lw + dw + tw + 2 * gap > x1 - x0 };
  }

  /** One {tpl, boxes, over} per slide; boxes is null for a template slide used as it is. */
  all(slides) {
    const alt = { point: 0, heading: 0 }, gf = {};
    const memo = (key, f) => { const k = JSON.stringify(key); if (!this.cache.has(k)) this.cache.set(k, f()); return this.cache.get(k); };
    const S = slides.map(sl => {
      if (sl.kind === 'cover' || sl.kind === 'week' || sl.kind === 'tail') return { tpl: sl.kind === 'cover' ? this.s.cover : sl.tpl, boxes: null };
      if (sl.kind === 'list' && this.s.list && sl.blocks.every(b => LIST.test(textOf(b)))) return { tpl: this.s.list.slide, ...this.list(sl) };
      const blocks = sl.blocks.filter(b => textOf(b)), sp = this.spec({ ...sl, blocks }, alt);
      if (!blocks.length) return { tpl: sp.d.slide, boxes: [], over: false };          // no words yet, while someone is typing
      sp.f = memo(['fit', sp.blocks, sp.d.area, sp.gap], () => this.fit(sp.blocks, sp.d.area, sp.gap));
      if (sp.group) gf[sp.group] = Math.min(gf[sp.group] ?? 1, sp.f);
      return sp;
    });
    return S.map(sp => {
      if (!sp.d) return sp;
      const f = gf[sp.group] ?? sp.f;
      return { tpl: sp.d.slide, anchor: sp.valign === 'mid' ? 'ctr' : 't', ...memo(['place', sp.blocks, sp.d.area, sp.gap, f, sp.valign], () => this.place(sp.blocks, sp.d.area, sp.gap, f, sp.valign)) };
    });
  }
}

// ---------------------------------------------------------------- PowerPoint
const xesc = s => s.replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g, '').replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;');

function boxXml(L, id, b, anchor) {
  const R = Math.round, emu = L.s.emu ?? PX, k = emu / PX, attr = f => xesc(f.family).replaceAll('"', '&quot;'), name = { head: attr(L.s.fonts.head), body: attr(L.s.fonts.body) };
  const paras = b.paras.map(p => {
    const no = isNumber(p.mark + ' '), side = p.indent ? ` marL="${R(p.indent * emu)}"${p.mark ? ` indent="-${R(p.indent * emu)}"` : ''}` : '';
    const rs = p.runs.map(([t, fam, sz, col, bold], i) => {
      const spc = L.spc[fam] ? ` spc="${R(L.spc[fam] * sz * k * 100)}"` : '', f = name[fam];
      return `<a:r><a:rPr lang="af-ZA" sz="${R(sz * k * 100)}"${spc}${bold ? ' b="1"' : ''}><a:solidFill><a:srgbClr val="${L.col(col)}"/></a:solidFill>`
        + `<a:latin typeface="${f}"/><a:ea typeface="${f}"/><a:cs typeface="${f}"/><a:sym typeface="${f}"/></a:rPr><a:t>${xesc(no && !i ? `${p.mark}\t${t}` : t)}</a:t></a:r>`;
    }).join('');
    return `<a:p><a:pPr${side} algn="${p.align}"><a:lnSpc><a:spcPts val="${R(L.pitch(p) * k * 100)}"/></a:lnSpc><a:spcBef><a:spcPct val="0"/></a:spcBef>${p.mark && !no ? `<a:buFont typeface="Arial"/><a:buChar char="${p.mark}"/>` : ''}</a:pPr>${rs}</a:p>`;
  }).join('');
  return `<p:sp><p:nvSpPr><p:cNvPr name="TextBox ${id}" id="${id}"/><p:cNvSpPr txBox="true"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm rot="0">`
    + `<a:off x="${R(b.x * emu)}" y="${R(b.y * emu)}"/><a:ext cx="${R(b.w * emu)}" cy="${R(b.h * emu)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>`
    + `<p:txBody><a:bodyPr anchor="${anchor}" rtlCol="false" tIns="0" lIns="0" bIns="0" rIns="0"><a:spAutoFit/></a:bodyPr><a:lstStyle/>${paras}</p:txBody></p:sp>`;
}

/** Takes the sample words off a template slide. A shape with a fill of its own stays, empty. */
export const stripText = x => x.replace(/<p:sp[ >][\s\S]*?<\/p:sp>/g, sp => {
  const own = sp.match(/<p:cNvSpPr[^>]* txBox="(?:true|1)"/) || /<p:ph(?![^>]*type="(?:sldNum|ftr|dt|pic)")/.test(sp);
  const look = (sp.match(/<p:spPr[\s\S]*?<\/p:spPr>/)?.[0] ?? '').replace(/<a:ln[ >][\s\S]*?<\/a:ln>/g, '');
  if (own && !/<a:(?:solid|grad|blip|patt)Fill/.test(look)) return '';
  return own || sp.includes('<a:t>') ? sp.replace(/<a:(r|br|fld)(?:\s[^>]*)?(?:\/>|>[\s\S]*?<\/a:\1>)/g, '') : sp;
});

export async function makePptx(template, layout, slides) {
  const files = await unzip(template), get = n => dec.decode(files.get(n)), put = (n, s) => files.set(n, enc.encode(s));
  const src = {};
  for (const n of [...files.keys()]) {
    const m = n.match(/^ppt\/slides\/(_rels\/)?slide(\d+)\.xml(\.rels)?$/);
    if (m) { (src[m[2]] ??= {})[m[1] ? 'rels' : 'xml'] = get(n); files.delete(n); }
  }
  const S = layout.all([...slides, ...(layout.s.tail ?? []).map(tpl => ({ kind: 'tail', tpl }))]);
  S.forEach((s, i) => {
    let x = src[s.tpl].xml;
    if (s.boxes) {
      x = stripText(x).replace(/<p:timing(?:\s[^>]*)?(?:\/>|>[\s\S]*?<\/p:timing>)/, '');
      const id = Math.max(...[...x.matchAll(/ id="(\d+)"/g)].map(m => +m[1])) + 1;
      x = x.replace('</p:spTree>', () => s.boxes.map((b, k) => boxXml(layout, id + k, b, s.anchor ?? 't')).join('') + '</p:spTree>');
    }
    put(`ppt/slides/slide${i + 1}.xml`, x); put(`ppt/slides/_rels/slide${i + 1}.xml.rels`, src[s.tpl].rels);
  });
  const each = f => S.map((_, i) => f(i + 1)).join(''), P = 'ppt/presentation.xml', R = 'ppt/_rels/presentation.xml.rels', C = '[Content_Types].xml';
  put(P, get(P).replace(/<p:sldIdLst>[\s\S]*?<\/p:sldIdLst>/, `<p:sldIdLst>${each(k => `<p:sldId id="${255 + k}" r:id="rIdS${k}"/>`)}</p:sldIdLst>`));
  put(R, get(R).replace(/<Relationship [^>]*Target="(?:\/ppt\/)?slides\/slide\d+\.xml"[^>]*\/>/g, '').replace('</Relationships>',
    each(k => `<Relationship Id="rIdS${k}" Target="slides/slide${k}.xml" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide"/>`) + '</Relationships>'));
  const types = get(C).replace(/<Override [^>]*PartName="\/ppt\/slides\/slide\d+\.xml"[^>]*\/>/g, '').replace('</Types>',
    each(k => `<Override ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml" PartName="/ppt/slides/slide${k}.xml"/>`) + '</Types>');
  files.delete(C);
  const rels = [...files.keys()].filter(n => n.endsWith('.rels')).map(get).join('');
  for (const n of [...files.keys()]) if (n.startsWith('ppt/media/') && !rels.includes('media/' + n.slice(10) + '"')) files.delete(n);
  return zip(new Map([[C, enc.encode(types)], ...files]));
}
