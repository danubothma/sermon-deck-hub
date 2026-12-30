// A PowerPoint template -> a series the hub can use: reads its fonts, text boxes and colours, guesses what
// each slide is for, and draws its slides. Everything happens in the browser.
import { Font, isRef, kid, norm, parseXml, stripText, unzip, walk, zip } from './engine.js?v=9a04d61b72';

const dec = new TextDecoder(), enc = new TextEncoder();
/** An error whose message is written for the person using the page. */
export class Problem extends Error {}

// ---------------------------------------------------------------- the file
const relsOf = part => part.replace(/([^/]+)$/, '_rels/$1.rels');
const resolve = (part, target) => decodeURIComponent(new URL(target, 'file:///' + part).pathname.slice(1));
function links(files, part) {
  const out = new Map(), f = files.get(relsOf(part));
  if (f) for (const r of walk(parseXml(dec.decode(f)), 'Relationship'))
    if (r.a.TargetMode !== 'External') out.set(r.a.Id, { type: r.a.Type.split('/').pop(), path: resolve(part, r.a.Target) });
  return out;
}

const SLIDE = /^ppt\/slides\/slide(\d+)\.xml$/, P = 'ppt/presentation.xml';

/** Drops what belongs to the old slides only (notes, comments, sections, history), so copies of slides open without a repair. */
function clean(files) {
  const edit = (n, f) => { if (files.has(n)) files.set(n, enc.encode(f(dec.decode(files.get(n))))); };
  const REL = /<Relationship\s[^>]*?(?:\/>|>\s*<\/Relationship>)/g;
  for (const n of [...files.keys()]) if (/^ppt\/(notesSlides|comments|changesInfos)\/|^ppt\/(revisionInfo|commentAuthors|authors)\.xml$/.test(n)) files.delete(n);
  for (const n of [...files.keys()]) {
    if (!SLIDE.test(n)) continue;
    const gone = [];
    for (const [id, l] of links(files, n)) if (l.type === 'slide' || !files.has(l.path)) gone.push(id);
    if (gone.length) edit(relsOf(n), x => x.replace(REL, r => gone.includes(r.match(/\sId="([^"]*)"/)?.[1]) ? '' : r));
    edit(n, x => x.replace(/(<p:sld\b[^>]*?)\sshow="(?:0|false)"/, '$1')
      .replace(/<a:hlink(Click|MouseOver|Hover)(\s[^>]*?)(?:\/>|>[\s\S]*?<\/a:hlink\1>)/g, (h, _, a) => gone.includes(a.match(/r:id="([^"]*)"/)?.[1]) ? '' : h));
  }
  const all = links(files, P);
  edit(relsOf(P), x => x.replace(REL, r => { const l = all.get(r.match(/\sId="([^"]*)"/)?.[1]); return l && !files.has(l.path) ? '' : r; }));
  edit(P, x => x.replace(/<p:ext(?=[^>]*>\s*<p14:sectionLst)[\s\S]*?<\/p:ext>/g, '').replace(/<p:extLst>\s*<\/p:extLst>/g, '').replace(/<p:custShowLst>[\s\S]*?<\/p:custShowLst>/, ''));
  edit('[Content_Types].xml', x => x.replace(/<Override\s[^>]*?PartName="([^"]*)"[^>]*?(?:\/>|>\s*<\/Override>)/g, (o, n) => files.has(decodeURIComponent(n.slice(1))) ? o : ''));
}

/** Embedded font -> plain font file, or null when it is packed (PowerPoint does that when it saves) or has letters missing. */
export function fontFile(b) {
  const v = new DataView(b.buffer, b.byteOffset, b.byteLength), plain = [0x00010000, 0x4f54544f, 0x74727565].includes(v.getUint32(0));
  let out;
  if (plain) out = b.slice();
  else {
    const size = v.getUint32(4, true), flags = v.getUint32(12, true);
    if (flags & 4 || size > b.length) return null;
    out = b.slice(b.length - size);
    if (flags & 0x10000000) out = out.map(x => x ^ 0x50);
  }
  try {
    const f = new Font(out.buffer);
    return [...'abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789.,:'].every(c => f.glyph(c.codePointAt(0))) ? out.buffer : null;
  } catch { return null; }
}

export async function readTemplate(buf) {
  const files = await unzip(buf);
  if (!files.has(P)) throw new Problem('That file is not a PowerPoint presentation.');
  clean(files);
  const pres = parseXml(dec.decode(files.get(P))), size = [...walk(pres, 'p:sldSz')][0].a, cx = +size.cx, rels = links(files, P);
  if (Math.abs(cx / size.cy - 16 / 9) > 0.02) throw new Problem('The slides must be widescreen (16:9). Change the size in PowerPoint under Design, Slide Size, and try again.');
  const order = [...walk(pres, 'p:sldId')].map(s => +rels.get(s.a['r:id'])?.path.match(SLIDE)?.[1]).filter(Boolean);
  if (!order.length) throw new Problem('There are no slides in that file.');
  const T = { files, emu: cx / 1920, order, fonts: {}, parts: new Map(), pics: new Map(), rough: new Set(), tone: {} };
  for (const e of walk(pres, 'p:embeddedFont')) {
    const f = T.fonts[kid(e, 'p:font').a.typeface] = {};
    for (const k of ['regular', 'bold']) { const b = files.get(rels.get(kid(e, 'p:' + k)?.a['r:id'])?.path); if (b) f[k] = fontFile(b); }
  }
  for (const n of order) { const k = `ppt/slides/slide${n}.xml`; files.set(k, enc.encode(widenTitles(T, dec.decode(files.get(k))))); }
  T.texts = Object.fromEntries(order.map(n => [n, boxes(T, n)]));
  return T;
}

/** The template as it goes into every deck. */
export const packTemplate = async T => (await zip(T.files)).arrayBuffer();

/** Canva cuts a one-line title box to its text, and PowerPoint then wraps it. Same fix as deck.py's pad_tight. */
function widenTitles(T, x) {
  return x.replace(/<p:sp>[\s\S]*?<\/p:sp>/g, sp => {
    const file = T.fonts[sp.match(/<a:latin typeface="([^"]+)"/)?.[1].replaceAll('&amp;', '&')]?.regular, sz = +sp.match(/ sz="(\d+)"/)?.[1] / 100;
    const off = sp.match(/<a:off x="(-?\d+)" y="(-?\d+)"\/><a:ext cx="(\d+)" cy="(\d+)"\/>/), t = [...sp.matchAll(/<a:t>([^<]*)<\/a:t>/g)].map(m => m[1]).join('');
    if (!file || !sz || !off || !t || sp.split('<a:p>').length !== 2) return sp;
    const [ox, oy, cx, cy] = off.slice(1).map(Number), pt = 12700;
    const need = (new Font(file).width(t, sz) + (+sp.match(/ spc="(-?\d+)"/)?.[1] || 0) / 100 * t.length) * pt;
    if (need < cx * 0.97 || cy > 1.9 * sz * pt) return sp;
    const wide = Math.round(need * 1.04), al = sp.match(/algn="(\w+)"/)?.[1];
    return sp.replace(off[0], `<a:off x="${al === 'ctr' ? ox - Math.trunc((wide - cx) / 2) : al === 'r' ? ox - wide + cx : ox}" y="${oy}"/><a:ext cx="${wide}" cy="${cy}"/>`);
  });
}

// ---------------------------------------------------------------- shapes
const part = (T, path) => { if (!T.parts.has(path)) T.parts.set(path, { path, xml: parseXml(dec.decode(T.files.get(path))), rels: links(T.files, path) }); return T.parts.get(path); };
const up = (T, p, type) => { const l = [...p.rels.values()].find(r => r.type === type); return l && part(T, l.path); };
/** The slide with its layout, master and theme. */
function chain(T, n) {
  const slide = part(T, `ppt/slides/slide${n}.xml`), layout = up(T, slide, 'slideLayout'), master = up(T, layout, 'slideMaster');
  return { n, slide, layout, master, theme: up(T, master, 'theme') };
}
const mul = ([a, b, c, d, e, f], [g, h, i, j, k, l]) => [a * g + c * h, b * g + d * h, a * i + c * j, b * i + d * j, a * k + c * l + e, b * k + d * l + f];
const spPr = e => kid(e, 'p:spPr') ?? kid(e, 'p:grpSpPr');
const ph = e => [...walk(e.c.find(x => /^p:nv/.test(x.n)) ?? { c: [] }, 'p:ph')][0];
/** A placeholder takes what it doesn't say itself from the same placeholder on the layout and master. */
function family(C, e) {
  const p = ph(e), kind = q => ({ ctrTitle: 'title', subTitle: 'body', obj: 'body' })[q?.a.type ?? 'body'] ?? q.a.type;
  if (!p) return [e];
  const find = (src, same) => [...walk(src.xml, 'p:sp')].find(x => ph(x) && same(ph(x)));
  return [e, find(C.layout, q => q.a.idx === p.a.idx && kind(q) === kind(p)) ?? find(C.layout, q => kind(q) === kind(p)), find(C.master, q => kind(q) === kind(p))].filter(Boolean);
}
/** The slide's shapes from back to front, groups opened: {e, m: shape to slide, w, h, part, fam}. */
function shapes(T, n) {
  const C = chain(T, n), out = [];
  const go = (tree, src, m0, own) => {
    for (const e of tree.c) {
      if (e.n === 'mc:AlternateContent') { go(kid(e, 'mc:Fallback') ?? kid(e, 'mc:Choice'), src, m0, own); continue; }
      if (!own && ph(e)) continue;
      if (e.n === 'p:graphicFrame') T.rough.add(n);          // a table, chart or diagram: not drawn, and its words stay on the slide
      if (!['p:sp', 'p:pic', 'p:cxnSp', 'p:grpSp'].includes(e.n)) continue;
      const fam = own ? family(C, e) : [e], x = fam.map(q => kid(spPr(q), 'a:xfrm')).find(Boolean);
      if (!x || e.c.some(q => /^p:nv/.test(q.n) && kid(q, 'p:cNvPr')?.a.hidden === '1')) continue;
      const o = kid(x, 'a:off').a, s = kid(x, 'a:ext').a, w = +s.cx, h = +s.cy, r = (+x.a.rot || 0) / 60000 * Math.PI / 180;
      const f = k => ['1', 'true'].includes(x.a[k]) ? -1 : 1, fh = f('flipH'), fv = f('flipV');
      let m = mul(m0, [Math.cos(r) * fh, Math.sin(r) * fh, -Math.sin(r) * fv, Math.cos(r) * fv, +o.x + w / 2, +o.y + h / 2]);
      m = mul(m, [1, 0, 0, 1, -w / 2, -h / 2]);
      if (e.n !== 'p:grpSp') { out.push({ e, m, w, h, part: src, fam, C }); continue; }
      const co = kid(x, 'a:chOff')?.a ?? { x: 0, y: 0 }, cs = kid(x, 'a:chExt')?.a ?? s, sx = w / cs.cx || 1, sy = h / cs.cy || 1;
      go(e, src, mul(m, [sx, 0, 0, sy, -co.x * sx, -co.y * sy]), own);
    }
  };
  const top = p => [...walk(p.xml, 'p:spTree')][0], shown = p => !['0', 'false'].includes(p.xml.c.find(x => x.a)?.a.showMasterSp), I = [1, 0, 0, 1, 0, 0];
  if (shown(C.slide)) { if (shown(C.layout)) go(top(C.master), C.master, I, false); go(top(C.layout), C.layout, I, false); }
  go(top(C.slide), C.slide, I, true);
  return out;
}

// ---------------------------------------------------------------- colours and text styles
const hex = c => [0, 2, 4].map(i => parseInt(c.slice(i, i + 2), 16));
function shift([r, g, b], f) {               // change the lightness of a colour
  const mx = Math.max(r, g, b) / 255, mn = Math.min(r, g, b) / 255, l = (mx + mn) / 2, d = mx - mn, s = d ? d / (1 - Math.abs(2 * l - 1)) : 0;
  const R = r / 255, G = g / 255, B = b / 255, h = !d ? 0 : mx === R ? ((G - B) / d + 6) % 6 : mx === G ? (B - R) / d + 2 : (R - G) / d + 4;
  const L = Math.min(1, Math.max(0, f(l))), a = s * Math.min(L, 1 - L), k = n => { const q = (n + h * 2) % 12; return Math.round(255 * (L - a * Math.max(-1, Math.min(q - 3, 9 - q, 1)))); };
  return [k(0), k(8), k(4)];
}
/** A fill or colour element -> [r, g, b, alpha]. */
function colour(C, e) {
  const c = e?.c.find(x => /Clr$/.test(x.n));
  if (!c) return null;
  let v = c.a.lastClr ?? c.a.val;
  if (c.n === 'a:schemeClr') {
    const map = [...walk(C.master.xml, 'p:clrMap')][0]?.a ?? {}, t = [...walk(C.theme.xml, 'a:clrScheme')][0];
    const s = kid(t, 'a:' + (map[v] ?? v))?.c.find(x => x.a); v = s?.a.lastClr ?? s?.a.val ?? '000000';
  } else if (c.n === 'a:prstClr') v = { white: 'FFFFFF', red: 'FF0000', green: '008000', blue: '0000FF', yellow: 'FFFF00', gray: '808080' }[v] ?? '000000';
  let rgb = hex(/^[\da-f]{6}$/i.test(v) ? v : '000000'), alpha = 1;
  for (const m of c.c) {
    const k = m.a?.val / 100000;
    if (m.n === 'a:alpha') alpha = k;
    if (m.n === 'a:lumMod') rgb = shift(rgb, l => l * k);
    if (m.n === 'a:lumOff') rgb = shift(rgb, l => l + k);
    if (m.n === 'a:shade') rgb = rgb.map(x => x * k);
    if (m.n === 'a:tint') rgb = rgb.map(x => 255 - (255 - x) * k);
  }
  return [...rgb.map(Math.round), alpha];
}
const toHex = c => c.slice(0, 3).map(x => x.toString(16).padStart(2, '0')).join('').toUpperCase();

/** A shape's text with every style filled in; sizes are on a 1920-wide slide. */
function textOfShape(T, s) {
  const { C } = s, body = kid(s.e, 'p:txBody');
  if (!body || ![...walk(body, 'a:t')].some(t => t.c.join('').trim())) return null;
  const pt = 9525 / T.emu, kind = ph(s.e)?.a.type, styles = [...walk(C.master.xml, 'p:txStyles')][0];
  const lists = [...s.fam.map(f => kid(kid(f, 'p:txBody'), 'a:lstStyle')), kid(styles, /title/i.test(kind ?? '') ? 'p:titleStyle' : ph(s.e) ? 'p:bodyStyle' : 'p:otherStyle')];
  const props = s.fam.map(f => kid(kid(f, 'p:txBody'), 'a:bodyPr')).filter(Boolean), bp = k => props.find(b => b.a[k] !== undefined)?.a[k];
  const scale = (+kid(props[0], 'a:normAutofit')?.a.fontScale || 100000) / 100000, fonts = [...walk(C.theme.xml, 'a:fontScheme')][0];
  const paras = body.c.filter(p => p.n === 'a:p').map(p => {
    const pp = kid(p, 'a:pPr'), lv = `a:lvl${(+pp?.a.lvl || 0) + 1}pPr`, from = [pp, ...lists.map(l => kid(l, lv))].filter(Boolean);
    const defs = from.map(f => kid(f, 'a:defRPr')).filter(Boolean), gap = kid(from.find(f => kid(f, 'a:lnSpc')), 'a:lnSpc');
    const runs = p.c.filter(r => ['a:r', 'a:br', 'a:fld'].includes(r.n)).map(r => {
      const look = [kid(r, 'a:rPr'), ...defs].filter(Boolean), a = k => look.find(l => l.a[k] !== undefined)?.a[k], sub = k => look.map(l => kid(l, k)).find(Boolean);
      let font = sub('a:latin')?.a.typeface ?? '+mn-lt';
      if (font[0] === '+') font = kid(kid(fonts, font[1] === 'm' && font[2] === 'j' ? 'a:majorFont' : 'a:minorFont'), 'a:latin')?.a.typeface ?? '';
      const t = r.n === 'a:br' ? '\n' : kid(r, 'a:t')?.c.join('') ?? '';
      return { t: a('cap') === 'all' ? t.toUpperCase() : t, font, size: (+a('sz') || 1800) / 100 * pt * scale, bold: ['1', 'true'].includes(a('b')), italic: ['1', 'true'].includes(a('i')),
        spc: (+a('spc') || 0) / 100 * pt, col: colour(C, sub('a:solidFill')) ?? colour(C, { c: [{ n: 'a:schemeClr', a: { val: 'tx1' }, c: [] }] }) };
    });
    const pts = kid(gap, 'a:spcPts')?.a.val, big = Math.max(0, ...runs.map(r => r.size));
    return { runs, align: from.find(f => f.a.algn)?.a.algn ?? 'l', lead: pts ? pts / 100 * pt : 0, pct: (parseFloat(kid(gap, 'a:spcPct')?.a.val) || 100000) / 100000, big };
  });
  const inset = (k, d) => +(bp(k) ?? d) / T.emu;
  return { paras, anchor: bp('anchor') ?? 't', wrap: bp('wrap') !== 'none', inset: [inset('lIns', 91440), inset('tIns', 45720), inset('rIns', 91440), inset('bIns', 45720)] };
}

/** The text boxes of a slide, on 1920x1080, each with the look of most of its letters. */
function boxes(T, n) {
  return shapes(T, n).filter(s => s.part.path.includes('/slides/')).flatMap(s => {
    const x = textOfShape(T, s);
    if (!x) return [];
    const [l, t, r, b] = x.inset, pts = [[0, 0], [s.w, 0], [0, s.h], [s.w, s.h]].map(([p, q]) => [(s.m[0] * p + s.m[2] * q + s.m[4]) / T.emu, (s.m[1] * p + s.m[3] * q + s.m[5]) / T.emu]);
    const main = x.paras.flatMap(p => p.runs.map(r => ({ ...r, align: p.align, lead: p.lead ? p.lead / r.size : p.pct * 1.2 }))).sort((a, b) => b.t.trim().length - a.t.trim().length)[0];
    const xs = pts.map(p => p[0]), ys = pts.map(p => p[1]);
    return [{ x0: Math.min(...xs) + l, y0: Math.min(...ys) + t, x1: Math.max(...xs) - r, y1: Math.max(...ys) - b, text: x.paras.map(p => p.runs.map(r => r.t).join('')).join(' ').trim(), ...main, t: undefined, col: toHex(main.col) }];
  });
}

// ---------------------------------------------------------------- guesses
const count = xs => { const m = new Map(); for (const x of xs) m.set(x, (m.get(x) ?? 0) + 1); return [...m].sort((a, b) => b[1] - a[1])[0]?.[0]; };
/** "Open Sans Bold" is the bold of "Open Sans" when the template has both. */
export const baseFont = (T, f) => { const b = f.replace(/ (?:Bold|Italics?|Bold Italics?)$/, ''); return b !== f && T.fontNames.includes(b) ? b : f; };

/** Which slide to use for what: {name, head, body, use: {cover, point, point2, heading, scripture, statement}, week_titles, tail}. */
export function guess(T, name) {
  const [cover, ...rest] = T.order, X = T.texts;
  T.fontNames = [...new Set([...Object.keys(T.fonts), ...T.order.flatMap(n => X[n].map(b => b.font))])].filter(Boolean);
  if (!T.fontNames.length) T.fontNames = ['Open Sans'];
  const title = norm(X[cover].toSorted((a, b) => b.size - a.size)[0]?.text ?? ''), same = n => X[n].map(b => b.text).join() === X[cover].map(b => b.text).join();
  let week = rest.filter(n => title && !same(n) && X[n].length > 1 && X[n].some(b => norm(b.text) === title));
  if (week.length < 2) week = [];
  const titles = week.flatMap(n => X[n].map(b => norm(b.text)));
  const normal = rest.filter(n => X[n].length && !same(n) && !X[n].every(b => titles.includes(norm(b.text)))), tail = [];
  for (const n of rest.toReversed()) if (X[n].length) break; else tail.unshift(n);
  const pairs = normal.map(n => X[n].toSorted((a, b) => b.size - a.size)).filter(b => b.length > 1 && baseFont(T, b[0].font) !== baseFont(T, b.at(-1).font));
  const any = count((normal.length ? normal : T.order).flatMap(n => X[n].map(b => baseFont(T, b.font)))) ?? T.fontNames[0];
  const G = { name, head: count(pairs.map(b => baseFont(T, b[0].font))) ?? any, body: count(pairs.map(b => baseFont(T, b.at(-1).font))) ?? any, week_titles: week, tail: { slides: tail, on: tail.length > 0 && tail.length < rest.length } };
  const art = n => stripText(dec.decode(T.files.get(`ppt/slides/slide${n}.xml`))).replace(/<p:nv\w+>[\s\S]*?<\/p:nv\w+>/g, '') + JSON.stringify([...links(T.files, `ppt/slides/slide${n}.xml`)]);
  const seen = new Set(), looks = normal.map(n => ({ n, ...look(T, G, n), art: art(n) }));
  const fresh = l => { const k = l.art + l.align; if (seen.has(k)) return false; seen.add(k); return true; };
  const first = f => looks.find(l => f(l));
  const verse = first(l => l.body && X[l.n].some(b => isRef(b.text))) , centred = l => l.align === 'ctr';
  let points = looks.filter(l => l.head && !l.body && fresh(l));
  if (!points.length) points = looks.filter(l => l.head && centred(l) && fresh(l));
  const pair = looks.filter(l => l.head && l.body && l.n !== verse?.n && !points.includes(l)), left = pair.filter(l => !centred(l));
  const point = points[0] ?? looks[0] ?? { n: cover }, heading = pair[0] ?? point, plain = left.filter(l => l !== heading).sort((a, b) => a.art.length - b.art.length)[0], scripture = verse ?? plain ?? heading;          // the least artwork leaves the most room
  const pick = l => ({ slide: l.n, area: look(T, G, l.n).area });
  G.use = { cover: { slide: cover }, point: pick(point), point2: points[1] ? pick(points[1]) : { slide: 0 }, heading: pick(heading), scripture: pick(scripture), statement: pick(heading !== point && centred(heading) ? heading : scripture) };
  return G;
}

/** The look of a slide's text: where it goes, and the size and colour of its heading and body. */
export function look(T, G, n) {
  const B = T.texts[n], by = f => B.filter(b => baseFont(T, b.font) === f).sort((a, b) => b.size - a.size);
  let head = by(G.head)[0], body = by(G.body).filter(b => b !== head)[0];
  if (!head && !body) [head, body] = B.toSorted((a, b) => b.size - a.size);
  const U = [head, body].filter(Boolean);
  if (!U.length) return { area: [160, 160, 1760, 920], align: 'ctr', valign: 'mid' };
  const x0 = Math.min(...U.map(b => b.x0)), x1 = Math.max(...U.map(b => b.x1)), y0 = Math.min(...U.map(b => b.y0)), y1 = Math.max(...U.map(b => b.y1));
  const cx = (x0 + x1) / 2, cy = (y0 + y1) / 2, wide = x1 - x0, ctr = U.some(b => b.align === 'ctr') || Math.abs(cx - 960) < 12 && wide < 1400 && x0 > 400, mid = Math.abs(cy - 540) < 130;
  const half = Math.max(wide / 2, Math.min(cx, 1920 - cx) - 160), tall = Math.max((y1 - y0) / 2, Math.min(cy, 1080 - cy) - 160);
  const area = [...(ctr ? [cx - half, 0, cx + half] : [x0, 0, wide < 800 ? Math.max(x1, 1700) : x1]), 0];
  [area[1], area[3]] = mid ? [cy - tall, cy + tall] : [y0, Math.max(y1, 1000)];
  const lim = [1920, 1080, 1920, 1080], low = [20, 48, 20, 48];
  return { head, body, align: ctr ? 'ctr' : 'l', valign: mid ? 'mid' : 'top', area: area.map((v, i) => Math.round(Math.min(lim[i] - 20, Math.max(low[i], v)))) };
}

/** Black or white for a slide without sample words: whichever reads better on the picture behind the text. */
function ink(T, n, [x0, y0, x1, y1]) {
  const v = (T.tone[n] ?? []).filter((_, i) => { const x = (i % 32 + 0.5) * 60, y = (Math.floor(i / 32) + 0.5) * 60; return x > x0 && x < x1 && y > y0 && y < y1; });
  return v.length && v.reduce((a, b) => a + b, 0) / v.length > 0.179 ? '000000' : 'FFFFFF';
}

/** Setup choices -> the settings the layout engine reads. */
export function toSeries(T, G, slug) {
  const all = T.order.slice(1).map(n => look(T, G, n)), mid = (k, f, d) => { const v = all.map(l => l[k]?.[f]).filter(x => x !== undefined).sort((a, b) => a - b); return v.length ? v[v.length >> 1] : d; };
  const r = (x, n = 1) => Math.round(x * 10 ** n) / 10 ** n, lim = (x, a, b) => Math.min(b, Math.max(a, x));
  const H = mid('head', 'size', 88), B = mid('body', 'size', 48);
  const U = Object.fromEntries(Object.entries(G.use).filter(([k, u]) => k !== 'cover' && u.slide).map(([k, u]) => {
    const l = look(T, G, u.slide), col = (l.head ?? l.body)?.col ?? ink(T, u.slide, u.area);
    return [k, { slide: u.slide, area: u.area, align: l.align, valign: l.valign, hs: r(Math.min(100, l.head?.size ?? H)), hc: l.head?.col ?? col, bs: r(Math.min(56, l.body?.size ?? B)), bc: l.body?.col ?? col }];
  }));
  const { point: p, point2: p2, heading: h, scripture: s, statement: t } = U, spc = (k, d) => r(lim(count(all.filter(l => l[k]).map(l => r(l[k].spc / l[k].size, 3))) ?? d, -0.1, 0.3), 3);
  return {
    slug, name: G.name, emu: T.emu, colours: {}, cover: G.use.cover.slide, lead: r(lim(count(all.flatMap(l => [l.head, l.body]).filter(Boolean).map(b => r(b.lead, 2))) ?? 1.35, 1, 1.8), 2),
    head_spacing: spc('head', 0), body_spacing: spc('body', 0),
    ...(G.week_titles.length && { week_titles: G.week_titles, week_texts: Object.fromEntries(G.week_titles.map(n => [n, T.texts[n].map(b => norm(b.text))])) }),
    ...(G.tail.on && { tail: G.tail.slides }),
    point: [p, p2].filter(Boolean).map(d => ({ slide: d.slide, area: d.area, colour: d.hc, size: d.hs })),
    heading: [{ slide: h.slide, area: h.area, colour: h.hc, size: h.hs, sub_colour: h.bc, sub_size: h.bs, align: h.align, valign: h.valign }],
    scripture: { slide: s.slide, area: s.area, ref_colour: s.hc, ref_size: r(Math.min(s.hs, s.bs * 1.5, 64)), colour: s.bc, size: s.bs, gap: 36, align: s.align },
    list: { slide: s.slide, area: s.area, letter_colour: s.hc, colour: s.bc, size: s.bs },
    statement: { slide: t.slide, area: t.area, colour: t.bc, size: t.bs, align: t.align, gap: 30 },
    fonts: { head: { family: G.head }, body: { family: G.body }, bold: { family: G.body } },
  };
}

// ---------------------------------------------------------------- pictures
const MIME = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', svg: 'image/svg+xml', webp: 'image/webp', bmp: 'image/bmp' };
function image(T, path) {
  if (!T.pics.has(path)) T.pics.set(path, (async () => {
    const type = MIME[path.split('.').pop().toLowerCase()], b = T.files.get(path);
    if (!type || !b) return null;
    const url = URL.createObjectURL(new Blob([b], { type })), img = new Image();
    try { img.src = url; await img.decode(); return img; } catch { return null; } finally { URL.revokeObjectURL(url); }
  })());
  return T.pics.get(path);
}

/** A shape's outline in its own units. False when the shape is one we only draw as a rectangle. */
function outline(g, s) {
  const pr = spPr(s.e), cust = kid(pr, 'a:custGeom'), pre = kid(pr, 'a:prstGeom')?.a.prst ?? 'rect', { w, h } = s;
  g.beginPath();
  if (cust) {
    for (const p of walk(cust, 'a:path')) {
      const sx = w / (+p.a.w || w), sy = h / (+p.a.h || h); let at = [0, 0];
      for (const c of p.c) {
        const q = [...walk(c, 'a:pt')].map(t => [t.a.x * sx, t.a.y * sy]);
        if (q.flat().some(Number.isNaN)) { g.beginPath(); g.rect(0, 0, w, h); return false; }
        if (c.n === 'a:moveTo') g.moveTo(...q[0]);
        else if (c.n === 'a:lnTo') g.lineTo(...q[0]);
        else if (c.n === 'a:cubicBezTo') g.bezierCurveTo(...q.flat());
        else if (c.n === 'a:quadBezTo') g.quadraticCurveTo(...q.flat());
        else if (c.n === 'a:close') g.closePath();
        else if (c.n === 'a:arcTo') {
          const rx = c.a.wR * sx, ry = c.a.hR * sy, a = c.a.stAng / 60000 * Math.PI / 180, b = a + c.a.swAng / 60000 * Math.PI / 180, x = at[0] - rx * Math.cos(a), y = at[1] - ry * Math.sin(a);
          g.ellipse(x, y, rx, ry, 0, a, b, b < a); at = [x + rx * Math.cos(b), y + ry * Math.sin(b)]; continue;
        }
        if (q.length) at = q.at(-1);
      }
    }
    return true;
  }
  if (pre === 'ellipse') g.ellipse(w / 2, h / 2, w / 2, h / 2, 0, 0, 2 * Math.PI);
  else if (pre === 'roundRect') g.roundRect(0, 0, w, h, Math.min(w, h) * (+[...walk(pr, 'a:gd')][0]?.a.fmla.split(' ')[1] || 16667) / 100000);
  else if (/^line$|Connector1$/.test(pre)) { g.moveTo(0, 0); g.lineTo(w, h); }
  else { g.rect(0, 0, w, h); return pre === 'rect'; }
  return true;
}

const css = c => `rgb(${c.slice(0, 3).join(' ')} / ${c[3]})`;
/** Paints the current path with a DrawingML fill. */
async function paint(T, g, C, src, holder, w, h) {
  const f = holder?.c.find(x => ['a:solidFill', 'a:gradFill', 'a:blipFill', 'p:blipFill', 'a:pattFill', 'a:noFill'].includes(x.n));
  if (!f || f.n === 'a:noFill') return !!f;
  if (f.n === 'a:solidFill') { const c = colour(C, f); if (c) { g.fillStyle = css(c); g.fill(); } return true; }
  if (f.n === 'a:pattFill') { const c = colour(C, kid(f, 'a:fgClr')); if (c) { g.fillStyle = css(c); g.fill(); } T.rough.add(C.n); return true; }
  if (f.n === 'a:gradFill') {
    const a = (+kid(f, 'a:lin')?.a.ang || 0) / 60000 * Math.PI / 180, r = (Math.abs(w * Math.cos(a)) + Math.abs(h * Math.sin(a))) / 2, dx = Math.cos(a) * r, dy = Math.sin(a) * r;
    const grad = kid(f, 'a:path') ? g.createRadialGradient(w / 2, h / 2, 0, w / 2, h / 2, Math.hypot(w, h) / 2) : g.createLinearGradient(w / 2 - dx, h / 2 - dy, w / 2 + dx, h / 2 + dy);
    for (const s of walk(f, 'a:gs')) grad.addColorStop(Math.min(1, s.a.pos / 100000), css(colour(C, s) ?? [0, 0, 0, 0]));
    g.fillStyle = grad; g.fill(); return true;
  }
  const blip = kid(f, 'a:blip'), id = [...walk(blip, 'asvg:svgBlip')][0]?.a['r:embed'];
  const img = await image(T, src.rels.get(blip?.a['r:embed'])?.path ?? '') ?? await image(T, src.rels.get(id)?.path ?? '');
  if (!img) { T.rough.add(C.n); return true; }
  const cut = kid(f, 'a:srcRect')?.a ?? {}, to = kid(kid(f, 'a:stretch'), 'a:fillRect')?.a ?? {}, k = (o, s) => (parseFloat(o[s]) || 0) / 100000;
  const W = w * (1 - k(to, 'l') - k(to, 'r')), H = h * (1 - k(to, 't') - k(to, 'b')), cw = W / (1 - k(cut, 'l') - k(cut, 'r')), ch = H / (1 - k(cut, 't') - k(cut, 'b'));
  g.save(); g.clip(); g.globalAlpha *= (parseFloat(kid(blip, 'a:alphaModFix')?.a.amt) || 100000) / 100000;
  g.drawImage(img, w * k(to, 'l') - cw * k(cut, 'l'), h * k(to, 't') - ch * k(cut, 't'), cw, ch);
  g.restore();
  return true;
}

function words(T, g, s) {
  const x = textOfShape(T, s);
  if (!x) return;
  const [l, t, r, b] = x.inset, w = s.w / T.emu - l - r, lines = [];
  g.fontKerning = 'none';
  const set = q => { g.font = `${q.italic ? 'italic ' : ''}${q.bold ? 700 : 400} ${q.size * 4 / 3}px "tpl-${q.font}", "tpl-fallback", sans-serif`; g.letterSpacing = `${q.spc * 4 / 3}px`; };
  for (const p of x.paras) {
    const line = () => ({ p, bits: [], w: 0, pitch: (p.lead || p.pct * p.big * 1.2) * 4 / 3, big: p.big * 4 / 3 });
    let cur = line();
    for (const q of p.runs) for (const bit of q.t.split(/(\n|\s+)/)) {
      if (!bit) continue;
      if (bit === '\n') { lines.push(cur); cur = line(); continue; }
      set(q); const bw = g.measureText(bit).width;
      if (x.wrap && bit.trim() && cur.bits.length && cur.w + bw > w + 1) { lines.push(cur); cur = line(); }
      if (cur.bits.length || bit.trim()) { cur.bits.push([bit, q, bw]); cur.w += bw; }
    }
    lines.push(cur);
  }
  const high = lines.reduce((n, q) => n + q.pitch, 0), room = s.h / T.emu - t - b;
  let y = t + (x.anchor === 'ctr' ? (room - high) / 2 : x.anchor === 'b' ? room - high : 0);
  for (const q of lines) {
    while (q.bits.length && !q.bits.at(-1)[0].trim()) q.w -= q.bits.pop()[2];
    let at = l + (q.p.align === 'ctr' ? (w - q.w) / 2 : q.p.align === 'r' ? w - q.w : 0);
    for (const [bit, look, bw] of q.bits) { set(look); g.fillStyle = css(look.col); g.fillText(bit, at, y + q.pitch * RISE); at += bw; }
    y += q.pitch;
  }
}

const RISE = 0.76;          // where PowerPoint puts the baseline in a line, measured against its own pictures
/** A picture of template slide n, with its own words or without. Adds n to T.rough when a part could only be drawn roughly, and keeps how light a wordless slide is in T.tone. */
export async function drawSlide(T, n, withText) {
  const cv = document.createElement('canvas'), W = cv.width = 1280, H = cv.height = 720, g = cv.getContext('2d'), k = W / 1920 / T.emu, C = chain(T, n);
  g.fillStyle = '#fff'; g.fillRect(0, 0, W, H); g.imageSmoothingQuality = 'high';
  const cx = 1920 * T.emu, cy = 1080 * T.emu, back = [C.slide, C.layout, C.master].map(p => [p, [...walk(p.xml, 'p:bg')][0]]).find(b => b[1]);
  if (back) {
    g.save(); g.scale(k, k); g.beginPath(); g.rect(0, 0, cx, cy);
    const ref = kid(back[1], 'p:bgRef'), c = ref && colour(C, ref);
    if (c) { g.fillStyle = css(c); g.fill(); } else await paint(T, g, C, back[0], kid(back[1], 'p:bgPr'), cx, cy);
    g.restore();
  }
  for (const s of shapes(T, n)) {
    g.save(); g.scale(k, k); g.transform(...s.m);
    if (!outline(g, s)) T.rough.add(n);
    const style = kid(s.e, 'p:style'), pr = spPr(s.e), ref = kid(style, 'a:fillRef');
    const done = s.e.n !== 'p:cxnSp' && await paint(T, g, C, s.part, s.e.n === 'p:pic' ? s.e : pr, s.w, s.h);
    if (!done && s.e.n === 'p:sp' && +ref?.a.idx) { const c = colour(C, ref); if (c) { g.fillStyle = css(c); g.fill(); } }
    const ln = kid(pr, 'a:ln'), lr = kid(style, 'a:lnRef'), lc = ln && kid(ln, 'a:noFill') ? null : colour(C, kid(ln, 'a:solidFill')) ?? (+lr?.a.idx ? colour(C, lr) : null);
    if (lc) { g.strokeStyle = css(lc); g.lineWidth = +ln?.a.w || 9525; g.stroke(); }
    g.restore();
    if (withText || !s.part.path.includes('/slides/')) {
      const flip = Math.sign(s.m[0] * s.m[3] - s.m[1] * s.m[2]) || 1;
      g.save(); g.scale(k, k); g.transform(...s.m); if (flip < 0) { g.translate(s.w, 0); g.scale(-1, 1); }
      g.scale(T.emu, T.emu); words(T, g, s); g.restore();
    }
  }
  if (!T.texts[n].length) {
    const c = document.createElement('canvas'); c.width = 32; c.height = 18;
    const q = c.getContext('2d'); q.drawImage(cv, 0, 0, 32, 18);
    const d = q.getImageData(0, 0, 32, 18).data, lin = v => (v / 255) ** 2.2;
    T.tone[n] = Array.from({ length: 32 * 18 }, (_, i) => 0.2126 * lin(d[i * 4]) + 0.7152 * lin(d[i * 4 + 1]) + 0.0722 * lin(d[i * 4 + 2]));
  }
  return new Promise((ok, no) => cv.toBlob(b => b ? ok(b) : no(new Error('no picture')), 'image/jpeg', 0.85));
}
