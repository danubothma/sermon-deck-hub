// Changing the words of a slide at the cursor. A place is { b: which paragraph, o: how many letters into it }; a paragraph is [[text, bold], ...], with a size as third when someone chose one. A paragraph has one size.
import { markOf, merge, run, trimRuns, textOf } from './engine.js?v=046f65a32b';

export const letters = runs => (runs ?? []).map(r => r[0]).join('');
const part = (runs, from, to = Infinity) => {
  let at = 0;
  return runs.flatMap(([t, ...look]) => { const x = t.slice(Math.max(0, from - at), Math.max(0, to - at)); at += t.length; return x ? [[x, ...look]] : []; });
};
export const inOrder = (p, q) => p.b < q.b || p.b === q.b && p.o <= q.o ? [p, q] : [q, p];

export const sizeOf = runs => runs?.[0]?.[2];
const sized = (runs, size) => merge(runs.map(([t, b]) => run(t, b, size)));
/** Gives the paragraphs from..to a size; without one they go back to the size of the design. */
export const setSize = (blocks, from, to, size) => blocks.map((r, b) => b < from || b > to ? r : sized(r, size));

/** Puts text in place of a..z. A line break in the text starts a new paragraph. size: for words on an empty line. Gives { blocks, at: the place after the text }. */
export function put(blocks, a, z, text, size) {
  const first = blocks[a.b] ?? [], before = part(first, 0, a.o), rest = part(blocks[z.b] ?? [], z.o);
  const over = part(first, a.o)[0], some = a.b !== z.b || a.o !== z.o;
  const bold = ((some && over) || before.at(-1) || (a.b === z.b && over) || [])[1] ?? false;          // new words look like the ones they replace, or the ones before them
  const lines = text.split('\n').map(t => t ? [run(t, bold, first.length ? sizeOf(first) : size)] : []);
  lines[0] = [...before, ...lines[0]];
  const at = { b: a.b + lines.length - 1, o: letters(lines.at(-1)).length };
  lines.push([...lines.pop(), ...rest]);
  return { blocks: [...blocks.slice(0, a.b), ...lines.map(l => sized(l, sizeOf(l))), ...blocks.slice(z.b + 1)], at };
}

const span = (b, a, z, runs) => [b === a.b ? a.o : 0, b === z.b ? z.o : letters(runs).length];
/** Is every word in a..z bold? */
export const isBold = (blocks, a, z) => {
  const runs = blocks.flatMap((r, b) => b < a.b || b > z.b ? [] : part(r, ...span(b, a, z, r))).filter(r => r[0].trim());
  return runs.length > 0 && runs.every(r => r[1]);
};
export const setBold = (blocks, a, z, on) => blocks.map((r, b) => {
  if (b < a.b || b > z.b) return r;
  const [x, y] = span(b, a, z, r);
  return merge([...part(r, 0, x), ...part(r, x, y).map(([t, , size]) => run(t, on, size)), ...part(r, y)]);
});
/** The word the cursor is in, as [start, end], or null between words. */
export function wordAt(blocks, { b, o }) {
  const t = letters(blocks[b]), W = /[\p{L}\p{M}\d'’-]/u;
  let x = o, y = o;
  while (x > 0 && W.test(t[x - 1])) x--;
  while (y < t.length && W.test(t[y])) y++;
  return x < y ? [{ b, o: x }, { b, o: y }] : null;
}

/** A list line without words: only its mark. */
export const isBare = runs => !!markOf(runs) && !letters(runs).slice(markOf(runs).length).trim();
/** No empty paragraphs, and no spaces at the ends of a paragraph. */
export const tidy = blocks => blocks.filter(b => !isBare(b)).map(trimRuns).filter(b => textOf(b));
/** Lines added to a list, or taken out: the numbers under the first one count on again. from: the first line that can be in a list. */
export const renumber = (blocks, from = 0) => {
  let last = null;
  return blocks.map((r, b) => {
    const [, n, end] = (b < from ? '' : letters(r)).match(/^(\d{1,3})([.)]) /) ?? [];
    if (!n) { last = null; return r; }
    const want = last === null ? +n : last + 1; last = want;
    return want === +n ? r : merge([run(`${want}${end} `, r[0][1], sizeOf(r)), ...part(r, n.length + 2)]);
  });
};
/** Text for a list line: every new line in it gets the mark of the list, unless it is empty. */
export const inList = (text, mark) => text.split('\n').map((t, i) => i ? mark + t.slice(markOf([[t]]).length) : t).join('\n');
/** The paragraphs before and after the cursor. A list line keeps its mark. */
export function splitAt(blocks, { b, o }) {
  if (o <= markOf(blocks[b]).length) o = 0;
  return [tidy([...blocks.slice(0, b), part(blocks[b] ?? [], 0, o)]), tidy([part(blocks[b] ?? [], o), ...blocks.slice(b + 1)])];
}
