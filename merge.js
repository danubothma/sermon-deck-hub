// New notes for slides someone has already worked on. base: the slides the old notes gave. slides: what they are now; from says which of base each one was made of.
// now: the slides the new notes give. A slide only changes where the notes changed, so the person's own work on the other slides stays.
import { isSep, norm, textOf } from './engine.js?v=9a04d61b72';
import { tidy } from './text.js?v=9a04d61b72';

const key = s => JSON.stringify([s.kind, s.tpl ?? 0, tidy(s.blocks)]);
const words = t => norm(t).split(' ').filter(Boolean);
const slideWords = s => s.blocks.length ? words(s.blocks.map(textOf).join(' ')) : [s.kind];

/** Pairs two lists in order: Map from a place in A to its place in B. The same (10) wins from nearly the same (half or more of the words). */
function pair(A, B) {
  const like = (a, b) => {
    if (a.k === b.k) return 10;
    const left = [...b.w], n = a.w.filter(w => { const i = left.indexOf(w); if (i >= 0) left.splice(i, 1); return i >= 0; }).length;
    return 2 * n / (a.w.length + b.w.length || 1);
  };
  const L = A.map(a => B.map(b => like(a, b))), D = Array.from({ length: A.length + 1 }, () => new Float64Array(B.length + 1)), out = new Map();
  for (let i = A.length - 1; i >= 0; i--) for (let j = B.length - 1; j >= 0; j--)
    D[i][j] = Math.max(D[i + 1][j], D[i][j + 1], L[i][j] >= 0.5 ? L[i][j] + D[i + 1][j + 1] : 0);
  for (let i = 0, j = 0; i < A.length && j < B.length;) {
    if (L[i][j] >= 0.5 && D[i][j] === L[i][j] + D[i + 1][j + 1]) out.set(i++, j++);
    else if (D[i][j] === D[i + 1][j]) i++; else j++;
  }
  return out;
}
const pairSlides = (A, B) => pair(...[A, B].map(S => S.map(s => ({ k: key(s), w: slideWords(s) }))));

/** How much of the sermon is still there, 0 to 1. A low number means these are the notes of another sermon. */
export const alike = (base, now) => {
  const real = base.flatMap((s, i) => s.blocks.length ? [i] : []), to = pairSlides(base, now);
  return real.length ? real.filter(i => to.has(i)).length / real.length : 1;
};

/** What the new notes change: { to, items }. An item is
 *  { type: 'changed' | 'gone', at: [slides], now: [new slides], own: the person changed these too }, { type: 'moved', at, now: [new slide] } or { type: 'new', now: [new slide] }. */
export function compare(base, slides, now) {
  const to = pairSlides(base, now), used = new Set(to.values()), fresh = now.map((_, j) => j).filter(j => !used.has(j)), moved = new Set();
  base.forEach((s, k) => {
    const n = to.has(k) ? -1 : fresh.findIndex(j => key(now[j]) === key(s));
    if (n >= 0) { to.set(k, ...fresh.splice(n, 1)); moved.add(k); }
  });
  let groups = [];                    // slides that were joined or split belong together
  slides.forEach((s, i) => {
    if (!s.from?.length) return;
    const hit = groups.filter(g => g.ks.some(k => s.from.includes(k)));
    groups = [...groups.filter(g => !hit.includes(g)), { at: [...hit.flatMap(g => g.at), i], ks: [...new Set([...hit.flatMap(g => g.ks), ...s.from])] }];
  });
  const items = [];
  for (const { at, ks } of groups) {
    const js = ks.filter(k => to.has(k)).map(k => to.get(k)).sort((a, b) => a - b), single = at.length === 1 && ks.length === 1;
    if (ks.every(k => to.has(k) && key(base[k]) === key(now[to.get(k)]))) { if (ks.some(k => moved.has(k))) items.push({ type: 'moved', at, now: js }); continue; }
    if (single && js.length && key(slides[at[0]]) === key(now[js[0]])) continue;          // the person already made the same change
    items.push({ type: js.length ? 'changed' : 'gone', at, now: js, own: !single || key(slides[at[0]]) !== key(base[ks[0]]) });
  }
  items.push(...fresh.map(j => ({ type: 'new', now: [j] })));
  return { to, items: items.sort((a, b) => (a.at?.[0] ?? after(slides, to, a.now[0])) - (b.at?.[0] ?? after(slides, to, b.now[0])) || a.now[0] - b.now[0]) };
}

/** The slide a new one comes after: the last slide made of the nearest one before it in the notes. -1 is the start. */
export function after(slides, to, j) {
  let best = -1, at = -1;
  slides.forEach((s, i) => { for (const k of s.from ?? []) { const n = to ? to.get(k) : k; if (n < j && n >= best) { best = n; at = i; } } });
  return at;
}

/** The slides with the chosen items taken over. old and paras: the paragraphs of the old and the new notes. */
export function take(slides, { to, items }, now, old, paras, yes = items) {
  const text = P => P.map(p => { const t = textOf(p.all); return { k: t, w: isSep(t) ? [] : words(t) }; }), line = pair(text(old), text(paras)), fromNotes = j => ({ ...structuredClone(now[j]), from: [j] });
  const cells = slides.map(s => {
    const from = (s.from ?? []).filter(k => to.has(k)).map(k => to.get(k));
    return [{ ...s, from, src: [...new Set([...from.flatMap(j => now[j].src), ...s.src.filter(p => line.has(p)).map(p => line.get(p))])].sort((a, b) => a - b) }];
  });
  const put = [];
  for (const it of yes) {
    if (it.type === 'new') { put.push([it.now[0], [fromNotes(it.now[0])]]); continue; }
    const mine = it.at.flatMap(i => cells[i]);
    it.at.forEach(i => { cells[i] = []; });
    if (it.type === 'moved') put.push([it.now[0], mine]); else cells[it.at[0]] = it.now.map(fromNotes);
  }
  const out = cells.flat();
  for (const [j, S] of put.sort((a, b) => a[0] - b[0])) out.splice(after(out, null, j) + 1, 0, ...S);
  return out;
}

/** The words that differ, as [[' ' same | '-' old | '+' new, text], ...]. */
export function wordDiff(a, b) {
  const cut = t => t.replace(/\n/g, ' \n ').split(/ +/).filter(Boolean), A = cut(a), B = cut(b), D = Array.from({ length: A.length + 1 }, () => new Uint16Array(B.length + 1)), out = [];
  for (let i = A.length - 1; i >= 0; i--) for (let j = B.length - 1; j >= 0; j--) D[i][j] = A[i] === B[j] ? D[i + 1][j + 1] + 1 : Math.max(D[i + 1][j], D[i][j + 1]);
  const add = (op, w) => { if (out.at(-1)?.[0] === op) out.at(-1)[1] += ' ' + w; else out.push([op, w]); };
  let i = 0, j = 0;
  while (i < A.length || j < B.length) {
    if (A[i] !== undefined && A[i] === B[j]) { add(' ', A[i++]); j++; }
    else if (i < A.length && (j >= B.length || D[i + 1][j] >= D[i][j + 1])) add('-', A[i++]);
    else add('+', B[j++]);
  }
  return out;
}
