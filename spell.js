// Spelling for the slide text. Afrikaans first, then English. The dictionaries are read in this browser; no text is sent.
import nspell from './spell/nspell.js?v=046f65a32b';

/** read(name) gives the text of a file in spell/. */
export async function loadSpeller(read) {
  const text = async n => (await read(n)).replace(/^\uFEFF/, ''), [aa, ad, ea, ed, names] = await Promise.all(['af-aff.txt', 'af-dic.txt', 'en-aff.txt', 'en-dic.txt', 'names.txt'].map(text));
  return new Speller(nspell(aa, ad), nspell(ea, ed), names.split(/\s+/).filter(Boolean));
}

const plain = s => s.replace(/[’‘`´ʼ]/g, "'");
const WORD = /['’‘`´ʼ][nN](?![\p{L}\p{M}])|(?<![\p{L}\p{M}\d])\p{L}(?:[\p{L}\p{M}'’‘ʼ-]*[\p{L}\p{M}])?/gu;
const isUpper = w => w.length > 1 && w === w.toUpperCase();
const letters = runs => runs.map(r => r[0]).join('');

export class Speller {
  constructor(af, en, names) { this.af = af; this.en = en; this.names = new Set([...names, ...names.map(n => n.toUpperCase())]); }

  isAf(w) {
    const l = w.toLowerCase();
    if (this.af.correct(w) || this.af.correct(l) || isUpper(w) && this.af.correct(w[0] + l.slice(1))) return true;
    // Afrikaans writes compounds as one word, and no list has them all. Parts under 4 letters would hide real mistakes (nogsteeds).
    for (let i = 4; i <= l.length - 4; i++) {
      const a = l.slice(0, i);
      if (this.af.correct(l.slice(i)) && (this.af.correct(a) || a.length > 4 && a.endsWith('s') && this.af.correct(a.slice(0, -1)))) return true;
    }
    return false;
  }
  isEn(w) { const l = w.toLowerCase(); return this.en.correct(w) || this.en.correct(l) || isUpper(w) && this.en.correct(w[0] + l.slice(1)); }
  ok(word) {
    const w = plain(word).normalize('NFC');
    if (w.length === 1) return w.toLowerCase() !== 'n';
    if (/^'n$/i.test(w) || !/^[\p{Script=Latin}\p{M}'-]+$/u.test(w)) return true;
    const known = x => x.length < 2 || this.names.has(x) || this.isAf(x) || this.isEn(x);
    return known(w) || w.includes('-') && w.split('-').every(known);
  }

  /** The unknown words on the slides, one entry per spelling: { word, at: [{ slide, block, start }] }. */
  check(slides, skip = () => false) {
    const found = new Map();
    slides.forEach((s, slide) => s.blocks.forEach((runs, block) => {
      for (const m of letters(runs).matchAll(WORD)) {
        const word = m[0];
        if (this.ok(word) || skip(word)) continue;
        if (!found.has(word)) found.set(word, { word, at: [] });
        found.get(word).at.push({ slide, block, start: m.index });
      }
    }));
    return [...found.values()];
  }

  /** Up to four fixes. line is the text around the word, to see which language it is in. */
  suggest(word, line) {
    const w = plain(word).normalize('NFC');
    if (/^n$/i.test(w)) { const q = line.match(/['’‘](?=[nN](?!\p{L}))/u)?.[0] ?? "'"; return w === 'N' ? [q + 'n', q + 'N'] : [q + 'n']; }
    const around = [...line.matchAll(WORD)].map(m => plain(m[0])).filter(x => x !== w && x.length > 1);
    const af = around.filter(x => this.isAf(x)).length, en = around.filter(x => this.isEn(x)).length;
    const base = isUpper(w) ? w.toLowerCase() : w, from = d => d.suggest(base);
    const list = en > af ? [...from(this.en).slice(0, 3), ...from(this.af)] : [...from(this.af).slice(0, 3), ...from(this.en).slice(0, from(this.af).length ? 1 : 4)];
    // two words with the space left out: heiligdommet
    let split;
    for (let i = base.length - 3; i >= 3 && !split; i--) if (this.af.correct(base.slice(0, i)) && this.af.correct(base.slice(i))) split = base.slice(0, i) + ' ' + base.slice(i);
    const all = [...new Set([...list.filter(x => x !== base).slice(0, split ? 3 : 4), ...(split ? [split] : [])])];
    return all.map(x => isUpper(w) ? x.toUpperCase() : x);
  }
}

/** Puts text in place of the characters start..end of a block. A word can run over bold and normal text; it takes the look of its first letter. */
export function replaceIn(runs, start, end, text) {
  let at = 0, put = false;
  return runs.map(([t, ...look]) => {
    const a = Math.max(0, start - at), b = Math.min(t.length, end - at);
    at += t.length;
    if (a >= b) return [t, ...look];
    const now = t.slice(0, a) + (put ? '' : text) + t.slice(b);
    put = true;
    return [now, ...look];
  }).filter(r => r[0]);
}

/** Fixes every place in the slides where this exact word stands. */
export function fixWord(slides, word, text) {
  for (const s of slides) s.blocks = s.blocks.map(runs => {
    for (const m of [...letters(runs).matchAll(WORD)].reverse()) if (m[0] === word) runs = replaceIn(runs, m.index, m.index + word.length, text);
    return runs;
  });
}
