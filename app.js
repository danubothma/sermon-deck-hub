import { Font, Layout, makePptx, readNotes, mark, plan, gaps, missedHeads, fewMarked, classify, isSep, markOf, shownText, textOf, LIST } from './engine.js?v=046f65a32b';
import { inList, inOrder, isBare, isBold, letters, put, renumber, setBold, setSize, sizeOf, splitAt, tidy, wordAt } from './text.js?v=046f65a32b';
import { after, alike, compare, take, wordDiff } from './merge.js?v=046f65a32b';
import { Problem, baseFont, drawSlide, fontFile, guess, look, packTemplate, readTemplate, toSeries } from './template.js?v=046f65a32b';
import { loadSpeller, fixWord } from './spell.js?v=046f65a32b';

const $ = id => document.getElementById(id);
const el = (tag, props = {}, ...kids) => { const e = Object.assign(document.createElement(tag), props); e.append(...kids.filter(k => k != null)); return e; };
const button = (text, onclick, cls = '') => el('button', { type: 'button', textContent: text, className: cls, onclick });
const KINDS = { point: 'Point', heading: 'Heading and text', scripture: 'Scripture', statement: 'Statement', list: 'Letter list' };
const fixed = s => ['cover', 'week'].includes(s.kind);
const HEADS = { point: Infinity, list: Infinity, heading: 1, scripture: 1 };          // lines whose look is fixed by the design, so Bold does nothing there

let index, series, layout, template, notes, fileName, how, slides = [], undo = [], passed = new Set();          // passed: warnings about the notes the person has checked
let base = [];                    // the slides as the notes gave them; new notes are compared with these
let cur = 0, sel = null;          // the slide on the stage, and the cursor on it: { a, z }
let box = null;                   // the open storage, so a save starts at once when the page is closed
let deck, unsaved = false, saving, refused = false, showAll = false;          // refused: this browser doesn't keep anything (a private window, or no space)

// The series files are encrypted. The key is the part of the team link after #k=.
let key;
async function get(path, as = 'json') {
  const r = await fetch(path + '.bin');
  if (!r.ok) throw new Error(path + ' ' + r.status);
  const b = await r.arrayBuffer(), d = await crypto.subtle.decrypt({ name: 'AES-GCM', iv: b.slice(0, 12) }, key, b.slice(12));
  return as === 'json' ? JSON.parse(new TextDecoder().decode(d)) : d;
}
const pics = new Map();
// Pictures of a template added in this browser: slug -> name ('s1' with its words, 'b1' without) -> a promise of a blob.
const own = new Map();
const pic = path => {
  const [, slug, name] = path.match(/^series\/(.+)\/(\w+)\.jpg$/);
  if (own.has(slug)) return own.get(slug)(name);
  if (!pics.has(path)) pics.set(path, get(path, 'arrayBuffer').then(b => URL.createObjectURL(new Blob([b], { type: 'image/jpeg' }))).catch(e => { pics.delete(path); throw e; }));
  return pics.get(path);
};
async function unlock() {
  const k = location.hash.match(/^#k=([\w-]{43})$/)?.[1];
  if (!k) return false;
  key = await crypto.subtle.importKey('raw', Uint8Array.from(atob(k.replace(/-/g, '+').replace(/_/g, '/') + '='), c => c.charCodeAt(0)), 'AES-GCM', false, ['decrypt']);
  return true;
}
addEventListener('hashchange', () => location.reload());

// ---------------------------------------------------------------- start
const fail = msg => { $('error').textContent = msg; $('error').hidden = !msg; };
const stop = msg => { $('steps').hidden = true; fail(msg); };
const LINK = 'This page only opens with the full team link. Ask the person who sent it to you, and copy all of it.';
if (!window.DecompressionStream) stop('This browser is too old. Use an up-to-date Chrome, Edge or Safari.');
else if (!await unlock()) stop(LINK);
else try { await tiles(); }
catch (e) {
  console.error(e);
  stop(e.name === 'OperationError' ? LINK : "The series didn't load. Check your internet and reload the page.");
}

async function tiles(chosen) {
  index ??= await get('series/index.json');
  const added = await templates('readonly', s => s.getAll()).catch(e => { console.error(e); return []; });
  for (const t of added) own.set(t.slug, blobs(t.pics));
  await showSaved();
  const tile = (s, i) => {
    const img = el('img', { alt: '' });
    pic(`series/${s.slug}/s${s.cover}.jpg`).then(u => { img.src = u; }, console.error);
    return el('label', {}, img, el('input', { type: 'radio', name: 'series', value: s.slug, checked: chosen ? s.slug === chosen : !i }), s.name, s.setup ? el('small', { textContent: 'Only on this computer' }) : null);
  };
  $('series').replaceChildren(...index.map(tile), ...added.map(t => el('div', { className: 'tile' }, tile({ ...t, name: t.series.name, cover: t.series.cover }, 1),
    el('div', {}, button('Change', () => openTemplate(t.template, t), 'quiet'), button('Remove', async () => {
      const n = (await decks('readonly', s => s.getAll()).catch(() => [])).filter(d => d.slug === t.slug).length;
      if (!confirm(`Remove the template "${t.series.name}" from this computer?${n ? ` ${n === 1 ? 'One saved sermon uses' : n + ' saved sermons use'} it and won't open without it.` : ''}`)) return;
      await templates('readwrite', s => s.delete(t.slug)); own.delete(t.slug); if (series?.slug === t.slug) series = null; tiles();
    }, 'quiet')))), el('button', { type: 'button', className: 'add', onclick: () => $('tplfile').click() }, 'Add a template', el('small', { textContent: 'PowerPoint, .pptx' })));
}

async function loadSeries(slug) {
  if (series?.slug === slug) return;
  if (own.has(slug)) {
    const t = await templates('readonly', s => s.get(slug));
    layout = new Layout(t.series, await useFonts(slug, t.fonts)); series = t.series; template = t.template;
    return;
  }
  const dir = `series/${slug}/`, s = await get(dir + 'series.json'), fonts = {};
  const [tpl] = await Promise.all([get(dir + 'template.pptx', 'arrayBuffer'), ...Object.entries(s.fonts).map(async ([k, f]) => {
    const buf = await get(dir + f.file, 'arrayBuffer');
    fonts[k] = new Font(buf);
    document.fonts.add(await new FontFace(`${slug}-${k === 'bold' ? 'body' : k}`, buf, { weight: k === 'bold' ? '700' : '400' }).load());
  })]);
  series = s; template = tpl; layout = new Layout(s, fonts);
}

/** Reads a Word file. Says what is wrong and gives nothing if it can't. */
async function readFile(file, say) {
  if (!/\.docx$/i.test(file.name)) return say('Use a Word file that ends in .docx. In Word or Google Docs, save or download the notes as .docx.');
  let read;
  try { read = await readNotes(await file.arrayBuffer()); }
  catch (e) { console.error(e); return say("That file couldn't be read. Open it in Word, save it again as .docx, and try once more."); }
  if (!read.paras.length) return say('There is no text in that file.');
  return { read, name: file.name.replace(/\.docx$/i, '').replace(/ ?\(\d+\)$/, '') };          // a second download is called "Preek (1)"
}
const NOSLIDES = "These notes couldn't be turned into slides. Send the Word file to the person who sent you the link.";
const marked = read => read.red && read.highlight ? 'both' : read.red ? 'red' : 'highlight';

async function open(file) {
  fail('');
  if (!file) return;
  if (/\.pptx$/i.test(file.name)) return openTemplate(await file.arrayBuffer(), null, file.name.replace(/\.pptx$/i, ''));
  $('pick').disabled = true;
  try {
    const got = await readFile(file, fail), slug = document.querySelector('[name=series]:checked').value;
    if (!got) return;
    try { await loadSeries(slug); }
    catch (e) { console.error(e); return fail("The series didn't load. Check your internet and try again."); }
    try {
      const all = await decks('readonly', s => s.getAll()).catch(() => []), was = all.filter(d => d.slug === slug && d.name === got.name).sort((a, b) => b.changed - a.changed)[0];
      if (was) { resume(was); if (bring(got)) return; }
      begin(got);
    } catch (e) { console.error(e); view('start'); fail(NOSLIDES); }
  } finally { $('pick').disabled = false; $('file').value = ''; }
}
function view(id) {
  for (const v of ['start', 'setup', 'compare', 'editor']) $(v).hidden = v !== id;
  scrollTo(0, 0);
}
function begin({ read, name }) {
  deck = { id: crypto.randomUUID() }; notes = read; fileName = name; how = marked(read);
  undo = []; skipped = new Set(); passed = new Set();
  build(); keep(); startSpelling(); view('editor'); select(0);
  navigator.storage?.persist?.();
}

// ---------------------------------------------------------------- kept on this computer
function decks(mode, f) { return db('decks', mode, f); }
function keep() { unsaved = true; clearTimeout(saving); saving = setTimeout(store, 300); }
async function store() {
  clearTimeout(saving); unsaved = false;
  try {
    await decks('readwrite', s => s.put({ id: deck.id, name: fileName, slug: series.slug, series: series.name, cover: series.cover, notes, how, base, slides, cur, skipped: [...skipped], passed: [...passed], changed: Date.now() }));
    refused = false;
  } catch (e) { console.error(e); refused = unsaved = true; }
  title();
}
addEventListener('visibilitychange', () => { if (document.hidden && unsaved) store(); });
addEventListener('beforeunload', e => { if (unsaved) { store(); e.preventDefault(); } });

function when(t) {
  const d = new Date(t), day = n => new Date(Date.now() - n * 864e5).toDateString() === d.toDateString(), at = d.toLocaleTimeString('en-GB', { hour: '2-digit', minute: '2-digit' });
  return day(0) ? `changed today at ${at}` : day(1) ? `changed yesterday at ${at}` : d.toLocaleDateString('en-GB', { day: 'numeric', month: 'long', ...(d.getFullYear() !== new Date().getFullYear() && { year: 'numeric' }) });
}
function here(slug) { return own.has(slug) || index.some(s => s.slug === slug); }
async function showSaved() {
  const all = (await decks('readonly', s => s.getAll()).catch(e => { console.error(e); return []; })).sort((a, b) => b.changed - a.changed);
  $('saved').hidden = !all.length; $('pick').className = all.length ? '' : 'primary';
  $('decks').replaceChildren(...all.slice(0, showAll ? all.length : 4).map((d, i) => {
    const img = el('img', { alt: '' });
    if (here(d.slug)) pic(`series/${d.slug}/s${d.cover}.jpg`).then(u => { img.src = u; }, console.error);
    const act = (text, f, cls) => { const b = button(text, f, cls); b.setAttribute('aria-label', `${text}: ${d.name}`); return b; };
    return el('div', { className: 'card deck' }, img, el('div', {}, el('strong', { textContent: d.name }), el('span', { className: 'hint', textContent: `${d.series}, ${d.slides.length} slides, ${when(d.changed)}` })),
      act('Remove', async () => {
        if (!confirm(`Remove "${d.name}" from this computer? The slides and your changes will be gone.`)) return;
        await decks('readwrite', s => s.delete(d.id)); showSaved();
      }, 'quiet'), act(i ? 'Open' : 'Carry on', () => carryOn(d), i ? '' : 'primary'));
  }), ...(all.length > 4 && !showAll ? [button(`Show all ${all.length}`, () => { showAll = true; showSaved(); }, 'quiet')] : []));
}
async function carryOn(d) {
  fail('');
  if (!here(d.slug)) return fail(`The template "${d.series}" is not on this computer any more, so these slides can't be opened.`);
  try { await loadSeries(d.slug); } catch (e) { console.error(e); return fail("The series didn't load. Check your internet and try again."); }
  resume(d);
}
function resume(d) {
  deck = d; ({ notes, how, base, slides } = d); fileName = d.name;
  undo = []; skipped = new Set(d.skipped); passed = new Set(d.passed);
  startSpelling(); view('editor'); select(Math.min(d.cur, slides.length - 1));
}
$('home').onclick = async () => { leave(); if (unsaved) await store(); view('start'); await showSaved(); };

// ---------------------------------------------------------------- new notes for these slides
let next;          // the notes being compared: { read, name, how, now, found }
/** Compares new notes with the slides on the screen. False if they are the notes of another sermon. */
function bring({ read, name }) {
  const way = read[how] || how === 'both' && read.red && read.highlight ? how : marked(read);
  mark(read, way);
  const now = plan(read, series);
  if (alike(base, now) < 0.3) return false;
  leave();
  next = { read, name, how: way, now, found: compare(base, slides, now) };
  const n = next.found.items.length;
  if (!n) { useNew([]); toast('The slides are the same in these notes. Your changes stay.'); return true; }
  const others = slides.length - new Set(next.found.items.flatMap(i => i.at ?? [])).size;
  $('newname').textContent = name; $('howmany').textContent = n === 1 ? '1 slide is different' : `${n} slides are different`;
  $('stays').textContent = `The other ${others} slides stay as they are now, with your changes.`;
  $('use').textContent = 'Use the new notes'; $('onebyone').hidden = false;
  $('diffs').replaceChildren(...next.found.items.map(difference));
  view('compare');
  return true;
}
const wordsOn = s => s.kind === 'week' ? series.week_texts[s.tpl].filter(x => x !== 'nbsp').join(' · ') : s.blocks.map(shownText).join('\n');
function difference(it) {
  const was = (it.at ?? []).map(i => wordsOn(slides[i])).join('\n'), is = it.now.map(j => wordsOn(next.now[j])).join('\n'), no = it.at && `${it.at.length > 1 ? 'Slides' : 'Slide'} ${it.at.map(i => i + 1).join(', ')}`;
  const before = it.type === 'new' && after(slides, next.found.to, it.now[0]) + 1, D = wordDiff(it.type === 'moved' ? is : was, is);
  const head = { changed: `${no}, changed`, gone: `${no}, not in the new notes`, new: before ? `New slide after ${before}` : 'New slide at the start', moved: `${no}, moved in the notes` }[it.type];
  const tick = el('input', { type: 'checkbox', checked: true, hidden: true, className: 'tick', ariaLabel: `Use this: ${head}` });
  it.yes = () => tick.checked;
  return el('div', { className: 'diff' }, tick, el('div', {}, el('p', { className: 'hint', textContent: head }),
    el('p', { className: 'words' }, ...D.flatMap(([op, t]) => [op === '-' ? el('del', { textContent: t }) : op === '+' ? el('ins', { textContent: t }) : t, ' '])),
    it.type === 'changed' && D.every(d => d[0] === ' ') ? el('p', { className: 'hint', textContent: 'The same words. The bold, a list or the slide type is different.' }) : null,
    it.own ? el('p', { className: 'mine', textContent: 'You changed this slide yourself. The new notes replace your version.' }) : null));
}
function useNew(items) {
  save();
  const src = notes.paras;
  slides = take(slides, next.found, next.now, src, next.read.paras, items);
  notes = next.read; base = next.now; how = next.how; fileName = next.name; passed = new Set(); next = null;
  view('editor'); select(Math.min(cur, slides.length - 1)); keep();
}
$('use').onclick = () => { useNew(next.found.items.filter(i => i.yes())); toast('The new notes are in. Undo takes them out again.'); };
$('onebyone').onclick = () => {
  $('onebyone').hidden = true; $('use').textContent = 'Use the ticked ones';
  document.querySelectorAll('#diffs .tick').forEach(t => { t.hidden = false; }); $('diffs').querySelector('.tick').focus();
};
$('keepold').onclick = () => { next = null; view('editor'); render(); };
$('scratch').onclick = () => { const { read, name } = next; next = null; begin({ read, name }); };
async function renew(file) {
  const got = await readFile(file, toast);
  if (!got) return;
  try { if (!bring(got)) { if (unsaved) await store(); begin(got); toast('These are the notes of another sermon, so they got their own slides. The others are still on the start page.'); } }
  catch (e) { console.error(e); view('editor'); toast(NOSLIDES); }
}
$('renew').onclick = () => $('newfile').click();
$('newfile').onchange = e => { const f = e.target.files[0]; e.target.value = ''; if (f) renew(f); };

$('pick').onclick = () => $('file').click();
$('file').onchange = e => open(e.target.files[0]);
$('tplfile').onchange = e => { const f = e.target.files[0]; e.target.value = ''; if (f && !/\.pptx$/i.test(f.name)) fail('Use a PowerPoint file that ends in .pptx. In Canva, choose Share, Download, PPTX.'); else open(f); };
addEventListener('dragover', e => { e.preventDefault(); $('drop').classList.add('over'); });
addEventListener('dragleave', e => { if (!e.relatedTarget) $('drop').classList.remove('over'); });
addEventListener('drop', e => { e.preventDefault(); $('drop').classList.remove('over'); const f = e.dataTransfer.files[0]; if (!f) return; if (!$('start').hidden) open(f); else if (!$('editor').hidden) renew(f); });

function build() {
  mark(notes, how);
  base = plan(notes, series); slides = structuredClone(base).map((s, k) => ({ ...s, from: [k] })); cur = 0; sel = null;
}
$('marks').onclick = e => { const m = e.target.dataset.m; if (m && m !== how) { save(); how = m; build(); keep(); render(); } };

// ---------------------------------------------------------------- changes
let typing = null;          // { cur, t }: letters typed one after the other are one step for Undo
const save = () => { undo.push({ slides: JSON.stringify(slides), how, notes, base, fileName, cur }); typing = null; };
function change(f, to = cur) { save(); f(); cur = Math.min(to, slides.length - 1); sel = null; keep(); render(); }
$('undo').onclick = () => {
  if (!undo.length) return;
  const old = undo.pop();
  ({ how, notes, base, fileName, cur } = old); slides = JSON.parse(old.slides); mark(notes, how); sel = null; typing = null; keep(); render();
};
const heads = s => HEADS[s.kind] ?? 0;
/** The person is done with the words on this slide: empty lines and spaces at the ends go. */
function leave() { const s = slides[cur]; if (s) s.blocks = tidy(s.blocks); }
function select(i) { leave(); cur = i; sel = null; typing = null; render(); }

function join(i) {
  const a = slides[i], b = slides[i + 1], same = a.kind === 'scripture' && b.kind === 'scripture' && textOf(a.blocks[0] ?? []) === textOf(b.blocks[0] ?? []);
  slides.splice(i, 2, { ...a, kind: a.kind === 'point' ? 'heading' : a.kind, blocks: tidy([...a.blocks, ...b.blocks.slice(same ? 1 : 0)]), src: [...new Set([...a.src, ...b.src])], from: [...new Set([...a.from ?? [], ...b.from ?? []])], check: a.check && !same ? a.check : undefined });
}
function split() {
  readCursor();
  const s = slides[cur], [a, b] = sel ? splitAt(s.blocks, inOrder(sel.a, sel.z)[0]) : [[], []], verse = s.kind === 'scripture', check = 'Set the verse numbers for this part.';
  if (!a.length || !b.length || verse && a.length < 2) return toast('Click in the text where the next slide should start');
  if (verse) b.unshift(a[0]);
  change(() => slides.splice(cur, 1, { ...s, blocks: a, ...(verse && { check }) }, { ...s, ...(s.kind === 'heading' && markOf(b[0]) && { kind: 'statement' }), blocks: b, ...(verse && { check }) }), cur + 1);
}
function move(from, to) { if (from !== to) change(() => slides.splice(to, 0, ...slides.splice(from, 1)), to); }
function add(...paras) {
  let first;
  leave();
  change(() => paras.forEach(p => {
    const runs = p.all.map(r => [r[0], r[1]]), [s] = classify([{ ...p, runs, on: true }], series);
    if (!s) return;
    let at = 0;
    slides.forEach((x, i) => { if (x.src.length && Math.min(...x.src) < p.i || i === 0 || x.kind === 'week') at = i + 1; });
    slides.splice(at, 0, s); first ??= at;
  }));
  select(first ?? cur);
}

// ---------------------------------------------------------------- drawing
const cq = px => `${px / 19.2}cqw`;
const stage = $('stage'), EMPTY = '\u200b';          // an empty line needs one letter to have a height; this one can't be seen
function paint() {
  const L = layout.all(slides.map((s, i) => i !== cur || fixed(s) ? s : { ...s, blocks: (s.blocks.length ? s.blocks : [[]]).map(b => textOf(b) ? b : [[EMPTY, false]]) }));
  while (strip.children.length > slides.length) strip.lastChild.remove();
  while (strip.children.length < slides.length) strip.append(thumb());
  L.forEach((l, i) => {
    const s = slides[i], t = strip.children[i], [no, box] = t.children, bad = l.over || !!s.check;
    draw(box, l);
    no.firstChild.textContent = i + 1; no.lastChild.hidden = !bad;
    t.setAttribute('aria-selected', i === cur); t.tabIndex = i === cur ? 0 : -1;
    t.setAttribute('aria-label', `Slide ${i + 1}${bad ? ', check this one' : ''}: ${s.blocks.map(shownText).join('. ') || (s.kind === 'week' ? 'week title' : 'series artwork')}`);
  });
  if (draw(stage, L[cur])) {
    const s = slides[cur], list = s.kind === 'list' && L[cur].boxes?.length === 3 && L[cur].boxes[1].paras.every(p => p.runs[0][0] === '—');
    const P = [...stage.children].map(d => [...d.children]), name = (p, b, o) => { p.dataset.b = b; p.dataset.o = o; };          // which letters of the slide each line shows
    if (list) s.blocks.forEach((b, n) => { const t = letters(b); name(P[0][n], n, t.length - t.trimStart().length); P[1][n].contentEditable = 'false'; name(P[2][n], n, t.length - t.match(LIST)[2].length); });
    else P.flat().forEach((p, n) => name(p, n, markAt(n)));
    if (document.activeElement === stage && sel) putCursor();
  }
  return L;
}
/** Draws a slide if it looks different from what is there. */
function draw(box, l) {
  if (box.l && box.l.tpl === l.tpl && box.l.boxes === l.boxes && box.l.s === series) return false;
  box.l = { ...l, s: series }; show(box, l, series, layout);
  return true;
}
function show(box, l, series, layout) {
  const bg = box.dataset.bg = `series/${series.slug}/${l.boxes ? 'b' : 's'}${l.tpl}.jpg`;
  pic(bg).then(u => { if (box.dataset.bg === bg) box.style.backgroundImage = `url("${u}")`; }, console.error);
  box.replaceChildren(...(l.boxes ?? []).map(b => {
    const d = el('div', {}, ...b.paras.map(p => {
      const lineHeight = cq(layout.pitch(p) * 4 / 3);
      const e = el('p', {}, ...p.runs.map(([t, fam, size, col, bold]) => {
        const s = el('span', { textContent: t }), px = size * 4 / 3;
        Object.assign(s.style, { fontFamily: `"${series.face ?? series.slug}-${fam}"`, fontSize: cq(px), fontWeight: bold ? 700 : 400, letterSpacing: cq(layout.spc[fam] * px), color: '#' + layout.col(col), lineHeight });
        return s;
      }));
      // height on the words only: on the paragraph too, its empty first letter makes every line taller
      Object.assign(e.style, { lineHeight: 0, textAlign: { ctr: 'center', r: 'right', l: 'left' }[p.align], fontSize: 0 });
      if (p.indent) e.style.paddingLeft = cq(p.indent);
      if (p.mark) {          // the page draws the mark, so the cursor can't get into it
        const { fontFamily, fontWeight, color, fontSize } = e.firstChild.style;
        e.dataset.mark = p.mark; Object.assign(e.style, { fontFamily, fontWeight, color }); e.style.setProperty('--size', fontSize); e.style.setProperty('--line', lineHeight);
      }
      return e;
    }));
    Object.assign(d.style, { left: cq(b.x), top: cq(b.y), width: cq(b.w) });
    return d;
  }));
}

// ---------------------------------------------------------------- the strip
function thumb() { return el('div', { className: 'th', draggable: true }, el('span', { className: 'no' }, el('span'), el('b', { textContent: '!', title: 'Check this slide' })), el('div', { className: 'slide' })); }
const strip = $('strip'), nth = e => [...strip.children].indexOf(e.target.closest?.('.th'));
strip.onclick = e => { const i = nth(e); if (i >= 0) { select(i); strip.children[cur].focus({ preventScroll: true }); } };
strip.onkeydown = e => {
  const last = slides.length - 1, to = { ArrowUp: cur - 1, ArrowLeft: cur - 1, ArrowDown: cur + 1, ArrowRight: cur + 1, Home: 0, End: last }[e.key];
  if (e.key === 'Enter') { e.preventDefault(); return stage.focus(); }
  if (e.key === 'Delete' || e.key === 'Backspace') { e.preventDefault(); $('remove').click(); }
  else if (to === undefined || e.metaKey || e.ctrlKey) return;
  else { e.preventDefault(); const i = Math.max(0, Math.min(last, to)); if (e.altKey) move(cur, i); else select(i); }
  strip.children[cur].focus({ preventScroll: true });
};
let held = -1;
const gapAt = e => { const T = [...strip.children], wide = strip.scrollWidth > strip.clientWidth + 1, i = T.findIndex(t => { const r = t.getBoundingClientRect(); return wide ? e.clientX < r.left + r.width / 2 : e.clientY < r.top + r.height / 2; }); return i < 0 ? T.length : i; };
const line = n => [...strip.children].forEach((t, i) => { t.classList.toggle('before', i === n); t.classList.toggle('after', n === strip.children.length && i === n - 1); });
strip.ondragstart = e => { held = nth(e); if (held < 0) return; leave(); e.dataTransfer.effectAllowed = 'move'; e.dataTransfer.setData('text/plain', `Slide ${held + 1}`); };
strip.ondragover = e => { if (held >= 0) { e.preventDefault(); e.dataTransfer.dropEffect = 'move'; line(gapAt(e)); } };
strip.ondrop = e => { if (held < 0) return; e.preventDefault(); const n = gapAt(e), from = held; line(-1); held = -1; move(from, n > from ? n - 1 : n); };
strip.ondragend = () => { held = -1; line(-1); };
strip.ondragleave = e => { if (!strip.contains(e.relatedTarget)) line(-1); };

// ---------------------------------------------------------------- typing on the slide
// The browser only shows the text. Every change is made in slides and drawn again, so the size and the line breaks are always the real ones.
const lines = () => [...stage.querySelectorAll('p[data-b]')], count = b => letters(slides[cur].blocks[b]).length;
/** How many letters of line b are its list mark, which only shows. */
const markAt = b => stage.l?.boxes?.flatMap(x => x.paras)[b]?.cut ?? 0;
/** A place in the page -> a place in the slide's words. */
function placeOf(node, off) {
  const p = (node.nodeType === 1 ? node : node.parentElement).closest('p[data-b]'), r = document.createRange();
  if (!p) {
    r.setStart(node, off);
    const n = lines().find(x => r.comparePoint(x, 0) >= 0);
    return n ? { b: +n.dataset.b, o: +n.dataset.o } : { b: Math.max(0, slides[cur].blocks.length - 1), o: count(slides[cur].blocks.length - 1) };
  }
  r.setStart(p, 0); r.setEnd(node, off);
  return { b: +p.dataset.b, o: Math.min(count(p.dataset.b), +p.dataset.o + r.toString().replaceAll(EMPTY, '').length) };
}
function putCursor() {
  const spot = ({ b, o }) => {
    const p = lines().filter(x => +x.dataset.b === b && +x.dataset.o <= o).at(-1) ?? lines().find(x => +x.dataset.b === b);
    if (!p) return [stage, 0];
    let n = Math.max(0, o - p.dataset.o);
    for (const s of p.children) { const t = s.firstChild; if (n <= t.length) return [t, t.data === EMPTY ? 0 : n]; n -= t.length; }
    const t = p.lastChild.firstChild; return [t, t.length];
  };
  getSelection().setBaseAndExtent(...spot(sel.a), ...spot(sel.z));
}
let accent = false;          // an accent is being typed (^ then e): leave the page alone until the letter is there
/** Where the cursor really is. The browser reports a move a moment late, so every action looks for itself first. */
function readCursor() {
  const s = getSelection();
  if (accent || document.activeElement !== stage || !s.rangeCount || !stage.contains(s.anchorNode) || !stage.contains(s.focusNode)) return;
  sel = { a: placeOf(s.anchorNode, s.anchorOffset), z: placeOf(s.focusNode, s.focusOffset) };
  return true;
}
document.addEventListener('selectionchange', () => { if (readCursor()) buttons(); });
let later;
function changed(blocks, at) {
  const s = slides[cur], now = Date.now();
  if (typing?.cur !== cur || now - typing.t > 1500) save();
  typing = { cur, t: now };
  s.blocks = blocks; delete s.check; sel = { a: at, z: at };
  paint(); title(); buttons(); keep();
  clearTimeout(later); later = setTimeout(around, 600);          // the lists wait until the word is finished
}
/** The size for words on line b. An empty line takes the one before it, but text under a heading doesn't take the heading's. */
function sizeAt(blocks, b) {
  const n = heads(slides[cur]);
  return blocks[b]?.length || !b || b < n !== b - 1 < n ? sizeOf(blocks[b]) : sizeOf(blocks[b - 1]);
}
function write(a, z, text) {
  const was = slides[cur].blocks, mark = slides[cur].kind !== 'list' && markAt(a.b) ? markOf(was[a.b]) : '';
  if (mark && text === '\n' && isBare(was[a.b])) { text = ''; a = { b: a.b, o: 0 }; }          // Enter on an empty line ends the list
  const r = put(was, a, z, mark ? inList(text, mark) : text, sizeAt(was, a.b));
  if (r.blocks.length !== was.length && slides[cur].kind !== 'scripture') { const n = letters(r.blocks[r.at.b]).length; r.blocks = renumber(r.blocks, heads(slides[cur])); r.at.o += letters(r.blocks[r.at.b]).length - n; }
  changed(r.blocks, r.at);
}
stage.addEventListener('beforeinput', e => {
  const t = e.inputType;
  if (accent || e.isComposing || t === 'insertCompositionText') return;
  e.preventDefault(); readCursor();
  if (t === 'historyUndo') return $('undo').click();
  if (t === 'formatBold') return bold();
  if (/^(format|history)/.test(t)) return;
  const r = e.getTargetRanges()[0], hit = r && inOrder(placeOf(r.startContainer, r.startOffset), placeOf(r.endContainer, r.endOffset));
  let [a, z] = sel ? inOrder(sel.a, sel.z) : hit ?? [];
  if (!a) return;
  const one = a.b === z.b && a.o === z.o;
  if (!t.startsWith('delete')) {
    if (one && hit) [a, z] = hit;          // holding a letter for its accents puts the new letter over the old one
    return write(a, z, t === 'insertParagraph' || t === 'insertLineBreak' ? '\n' : clean(e.data ?? e.dataTransfer?.getData('text/plain') ?? ''));
  }
  if (one && t.endsWith('Backward') && a.o && a.o <= markAt(a.b)) a = { b: a.b, o: 0 };          // first the bullet goes, then the line joins the one before it
  else if (one && t.endsWith('Backward') && !a.o) { if (!a.b) return; a = { b: a.b - 1, o: count(a.b - 1) }; }
  else if (one && t.endsWith('Forward') && z.o === count(z.b)) { if (z.b >= slides[cur].blocks.length - 1) return; z = { b: z.b + 1, o: markAt(z.b + 1) }; }
  else if (one && hit) [a, z] = hit;
  if (a.b !== z.b || a.o !== z.o) write(a, z, '');
});
const clean = t => t.replace(/\r\n?/g, '\n').replace(/[^\S\n]+/g, ' ').replace(/ ?\n\s*/g, '\n');
stage.onpaste = e => { e.preventDefault(); readCursor(); if (sel) write(...inOrder(sel.a, sel.z), clean(e.clipboardData.getData('text/plain')).replace(/^\n|\n$/g, '')); };
stage.oncut = e => { e.preventDefault(); readCursor(); if (sel && String(getSelection())) { e.clipboardData.setData('text/plain', String(getSelection())); write(...inOrder(sel.a, sel.z), ''); } };
stage.ondragstart = e => e.preventDefault();
stage.addEventListener('compositionstart', () => { accent = true; });
stage.addEventListener('compositionend', () => {          // read what the browser made of it
  accent = false;
  const s = getSelection(), at = stage.contains(s.focusNode) ? s : null, got = new Map(), was = slides[cur].blocks;
  let place = null;
  for (const p of lines()) {
    const runs = [...p.childNodes].map(x => [x.textContent.replaceAll(EMPTY, ''), x.nodeType === 1 && x.style.fontWeight === '700']).filter(r => r[0]), b = +p.dataset.b, had = got.get(b) ?? [];
    if (at && p.contains(at.focusNode)) { const r = document.createRange(); r.setStart(p, 0); r.setEnd(at.focusNode, at.focusOffset); place = { p: b, n: +p.dataset.o + r.toString().replaceAll(EMPTY, '').length }; }
    if (!had.length && slides[cur].kind !== 'list' && +p.dataset.o) runs.unshift([letters(was[b]).slice(0, +p.dataset.o), was[b][0][1]]);
    got.set(b, b < heads(slides[cur]) && !had.length ? runs.map(([t]) => [t, was[b]?.[0]?.[1] ?? false]) : had.length ? [...had, [' — ', false], ...runs] : runs);
  }
  const keys = [...got.keys()], blocks = [...got].flatMap(([n, runs]) => setSize([runs], 0, 0, sizeAt(was, n))), b = place ? keys.indexOf(place.p) : blocks.length - 1;
  stage.l = null; changed(blocks, { b, o: Math.min(place?.n ?? Infinity, letters(blocks[b]).length) });
});
stage.onkeydown = e => {
  const mod = e.metaKey || e.ctrlKey, k = e.key.toLowerCase();
  if (mod && k === 'b') { e.preventDefault(); bold(); }
  else if (e.key === 'PageDown' || e.key === 'PageUp') { e.preventDefault(); const i = cur + (e.key === 'PageDown' ? 1 : -1); if (slides[i]) select(i); }
  else if (e.key === 'Escape') strip.children[cur].focus({ preventScroll: true });
};
addEventListener('keydown', e => { if ((e.metaKey || e.ctrlKey) && !e.shiftKey && e.key.toLowerCase() === 'z' && !$('editor').hidden) { e.preventDefault(); $('undo').click(); } });

/** The words Bold works on: what is selected, or the word the cursor is in. */
function forBold() {
  if (!sel) return null;
  const S = slides[cur], from = heads(S);
  let [a, z] = inOrder(sel.a, sel.z);
  if (a.b === z.b && a.o === z.o) { const w = wordAt(S.blocks, a); if (!w) return null; [a, z] = w; }
  if (a.b < from) a = { b: from, o: 0 };
  return z.b < from ? null : [a, z];
}
function bold() {
  readCursor();
  const r = forBold(), S = slides[cur], at = sel;
  if (!r) return toast(sel && sel.a.b < heads(S) && sel.z.b < heads(S) ? 'This line is always in the heading letters' : 'Select the words to make bold');
  save(); S.blocks = setBold(S.blocks, ...r, !isBold(S.blocks, ...r)); keep(); render(); sel = at; stage.focus({ preventScroll: true }); putCursor();
}
function buttons() {
  const r = forBold(), n = sizes().map(p => p.now), low = Math.min(...n);
  $('bold').setAttribute('aria-pressed', !!r && isBold(slides[cur].blocks, ...r));
  $('size').value = n.length ? low + (low < Math.max(...n) ? '+' : '') : '';
  $('smaller').disabled = $('size').disabled = $('larger').disabled = !n.length;
}

/** The lines the size buttons work on: where the cursor is or what is selected, else the whole slide. A letter list has one size. */
function sizes() {
  const S = slides[cur], boxes = stage.l?.boxes ?? [], list = S.kind === 'list' && stage.querySelector('[contenteditable=false]');
  const [a, z] = sel && !list ? inOrder(sel.a, sel.z) : [{ b: 0 }, { b: Infinity }];
  return (list ? boxes[2].paras : boxes.flatMap(b => b.paras)).map((p, b) => ({ b, now: Math.round(p.runs[0][2]), size: p.size })).filter(p => p.b >= a.b && p.b <= z.b && letters(S.blocks[p.b]));
}
/** to: the size now -> the new one, or nothing for the automatic size. */
function resize(to) {
  readCursor();
  const S = slides[cur], P = sizes();
  if (!P.length) return;
  save();
  for (const { b, now, size } of P) { const n = to(now); S.blocks = setSize(S.blocks, b, b, n && Math.min(200, Math.max(16, n)) / size); }
  keep(); render();
}

for (const id of ['bold', 'smaller', 'larger', 'split', 'join', 'remove']) $(id).onpointerdown = e => e.preventDefault();          // the cursor stays on the slide
$('bold').onclick = bold;
$('smaller').onclick = () => resize(n => n - 2);
$('larger').onclick = () => resize(n => n + 2);
$('size').onfocus = e => e.target.select();
$('size').onchange = e => { const t = e.target.value.trim(), n = Math.round(+t.replace(',', '.')); if (!t) resize(() => undefined); else if (n > 0) resize(() => n); else buttons(); };
$('size').onkeydown = e => {
  if (e.key === 'ArrowUp' || e.key === 'ArrowDown') { e.preventDefault(); resize(n => n + (e.key === 'ArrowUp' ? 2 : -2)); }
  else if (e.key === 'Escape') { buttons(); e.target.blur(); }
  else if (e.key === 'Enter') { e.preventDefault(); e.target.blur(); if (sel) { stage.focus({ preventScroll: true }); putCursor(); } }
};
$('split').onclick = split;
$('join').onclick = () => { leave(); change(() => join(cur)); };
$('remove').onclick = () => { if (slides.length < 2) return toast('This is the only slide'); change(() => slides.splice(cur, 1)); toast('Slide removed. Undo brings it back.'); };
$('up').onclick = () => { leave(); move(cur, cur - 1); };
$('down').onclick = () => { leave(); move(cur, cur + 1); };
$('kind').onchange = e => change(() => { const s = slides[cur]; if (s.kind === 'week') s.tpl = +e.target.value; else s.kind = e.target.value; delete s.check; });

// ---------------------------------------------------------------- everything around the slide
let shown;          // the slide the strip and the notes were last scrolled to
function render() {
  cur = Math.min(cur, slides.length - 1);
  paint();
  const s = slides[cur], free = !fixed(s), last = slides.length - 1, option = (value, textContent, selected) => el('option', { value, textContent, selected });
  stage.contentEditable = free; stage.setAttribute('role', free ? 'textbox' : 'img');
  stage.setAttribute('aria-label', free ? `The words on slide ${cur + 1}` : `Slide ${cur + 1}, from the series`);
  $('kind').replaceChildren(...(free ? Object.entries(KINDS).filter(([k]) => series[k]).map(([k, t]) => option(k, t, k === s.kind))
    : s.kind === 'week' ? series.week_titles.map(n => option(n, series.week_texts[n].filter(x => x !== 'nbsp').join(' · '), n === s.tpl)) : [option('', 'Cover', true)]));
  $('kind').disabled = s.kind === 'cover'; $('kind').ariaLabel = s.kind === 'week' ? 'Week title' : 'Slide type';
  $('bold').disabled = $('split').disabled = !free; $('join').disabled = !free || cur === last || fixed(slides[cur + 1]);
  $('up').disabled = !cur; $('down').disabled = cur === last;
  $('which').textContent = `Slide ${cur + 1}. ${free ? 'Click on the slide and type.' : 'This one comes from the series.'}`;
  $('marks').hidden = !(notes.red && notes.highlight);
  document.querySelectorAll('[data-m]').forEach(b => b.setAttribute('aria-pressed', b.dataset.m === how));
  buttons(); around();
  const at = deck.id + cur;
  if (at === shown) return;
  shown = at; strip.children[cur].scrollIntoView({ block: 'nearest', inline: 'nearest' }); $('middle').scrollTop = 0;
  const first = $('lines').querySelector('.now');
  if (first) $('notes').scrollTop = first.offsetTop - 90;
}
function title() {
  const n = $('checks').querySelectorAll('.check').length;
  $('name').textContent = fileName;
  $('count').textContent = `${series.name}, ${slides.length} slides · ${refused ? "Not saved: this browser can't keep it. Download before you close." : 'Saved on this computer'}`;
  $('download').textContent = n ? `Download · ${n} to check` : 'Download PowerPoint';
  $('undo').disabled = !undo.length;
}

/** The notes, the checks and the header. The slide itself is left alone, so this can run while someone types. */
function around() {
  clearTimeout(later);
  const home = new Map(), now = notes.paras.map(p => ({ ...p, on: slides.some(s => s.src.includes(p.i)) })), gap = gaps(now), here = new Set(slides[cur].src);
  slides.forEach((s, i) => s.src.forEach(n => { if (!home.has(n)) home.set(n, i); }));
  let at = 0;
  $('lines').replaceChildren(...notes.paras.filter(p => !isSep(textOf(p.all))).map(p => {
    const on = home.has(p.i), miss = !on && (gap.has(p.i) || p.on);
    if (on) at = here.has(p.i) ? cur : home.get(p.i);
    const to = at, d = el('div', { className: `p${here.has(p.i) ? ' now' : ''}${on ? '' : ' off'}${miss ? ' gap' : ''}${to === cur ? ' near' : ''}` },
      el('span', { onclick: () => { if (getSelection().isCollapsed && to !== cur) select(to); } }, ...p.all.map(([t, b]) => b ? el('b', { textContent: t }) : t)));
    if (!on) d.append(' ', button(p.on ? '+ Add back' : '+ Add as slide', () => add(p), 'quiet'));
    return d;
  }));
  checks(now, home, gap);
}

function checks(now, home, gap) {
  const rows = [], short = t => t.length > 80 ? t.slice(0, 77).trim() + '...' : t, missed = passed.has('heads') ? [] : missedHeads(now);
  const row = (kind, text, ...acts) => rows.push(el('div', { className: 'check' }, el('span', { className: 'chip', textContent: kind }), el('span', { className: 'what' }, ...[text].flat()), ...acts));
  const q = (text, f) => button(text, f, 'quiet'), right = k => q('Looks right', () => { passed.add(k); keep(); around(); }), look = i => q('Show', () => { select(i); stage.scrollIntoView({ block: 'nearest' }); });
  if (!notes.paras.some(p => p.on)) row('Check', 'No red or highlighted text in these notes. Mark the slide text in Word, or add lines from the notes.');
  if (fewMarked(now, home.size) && !passed.has('few')) row('Check', `Only ${home.size} of the ${now.length} lines in these notes ${home.size === 1 ? 'is' : 'are'} on a slide. Is everything marked?`, right('few'));
  if (missed.length) row('Check', `The numbered headings aren't on a slide: ${missed.map(p => short(textOf(p.all))).join(' · ')}`, q(missed.length === 2 ? 'Add both' : `Add all ${missed.length}`, () => add(...missed)), right('heads'));
  for (const p of notes.paras) if (!home.has(p.i) && !isSep(textOf(p.all)) && (gap.has(p.i) || p.on)) row('Check', `${p.on ? 'Marked, but not on a slide' : "A numbered point isn't marked"}: ${short(textOf(p.all))}`, q('Add slide', () => add(p)));
  const over = [...strip.children].map(t => t.lastChild.l?.over);
  slides.forEach((s, i) => {
    if (s.check) row('Check', `Slide ${i + 1}: ${s.check}`, look(i), q('Looks right', () => { const c = cur; change(() => delete s.check, c); }));
    if (over[i]) row('Check', s.blocks.some(sizeOf) ? `The text on slide ${i + 1} is too big. Make it smaller or split it.` : `Slide ${i + 1} has too much text. Split it.`, look(i));
    if (!fixed(s) && !tidy(s.blocks).length) row('Check', `Slide ${i + 1} has no text. Fill it in or remove it.`, look(i));
  });
  spelling(row);
  $('checks').replaceChildren(...rows, ...waiting());
  $('checks').hidden = !$('checks').children.length;
  title();
}

// ---------------------------------------------------------------- spelling
let speller, loading, spellError = false, skipped = new Set();
// Words the person always allows, kept in this browser. A private window may refuse to store them; then they last until the page closes.
let allowed = new Set();
try { allowed = new Set(JSON.parse(localStorage.getItem('spell-allowed') ?? '[]')); } catch (e) { console.error(e); }
async function startSpelling() {
  if (speller || loading) return;
  loading = true; spellError = false; if (slides.length && !$('editor').hidden) around();
  try { speller = await loadSpeller(async n => { const r = await fetch('spell/' + n); if (!r.ok) throw new Error(n + ' ' + r.status); return r.text(); }); }
  catch (e) { console.error(e); spellError = true; }
  loading = false; if (!$('editor').hidden) around();
}
function waiting() {
  const p = (t, ...k) => el('div', { className: 'wait' }, el('span', { className: 'what hint', textContent: t }), ...k);
  if (!speller) return [spellError ? p("The spelling couldn't be checked.", button('Try again', startSpelling, 'quiet')) : p('Checking the spelling...')];
  return allowed.size ? [p('', button(`Clear allowed words (${allowed.size})`, () => {
    allowed.clear(); try { localStorage.removeItem('spell-allowed'); } catch (e) { console.error(e); }
    around(); $('checks').focus({ preventScroll: true });
  }, 'quiet'))] : [];
}
function spelling(row) {
  if (!speller) return;
  speller.check(slides, w => skipped.has(w) || allowed.has(w)).forEach(({ word, at }) => {
    const { slide, block, start } = at[0], line = letters(slides[slide].blocks[block]), end = start + word.length;
    const from = start > 40 ? line.indexOf(' ', start - 34) + 1 : 0, to = line.length > end + 40 ? line.lastIndexOf(' ', end + 34) : line.length;
    const on = [...new Set(at.map(a => a.slide + 1))];
    // the next question takes the place of this one, so the keyboard stays in the list
    const act = f => () => { const n = [...$('checks').children].indexOf(document.activeElement.closest('.check')); f(); ($('checks').children[n]?.querySelector('button') ?? $('checks')).focus({ preventScroll: true }); };
    const b = (text, f, label, cls = 'quiet') => { const x = button(text, f, cls); x.setAttribute('aria-label', label); return x; };
    row('Spelling', [`${on.length > 1 ? 'Slides' : 'Slide'} ${on.join(', ')}: ${from ? '... ' : ''}${line.slice(from, start).replace(/^\| /, '')}`, el('mark', { textContent: word }), line.slice(end, Math.max(end, to)) + (to < line.length ? ' ...' : ''),
      el('span', { className: 'fixes' }, ...speller.suggest(word, line).map(s => b(s, act(() => { const c = cur; change(() => fixWord(slides, word, s), c); }), `Change ${word} to ${s}`, '')))],
      b('Show', () => { select(slide); sel = { a: { b: block, o: start }, z: { b: block, o: end } }; stage.focus({ preventScroll: true }); putCursor(); stage.scrollIntoView({ block: 'nearest' }); }, `Show ${word} on slide ${slide + 1}`),
      b('It’s right', act(() => { skipped.add(word); keep(); around(); }), `${word} is right`),
      b('Always allow', act(() => { allowed.add(word); try { localStorage.setItem('spell-allowed', JSON.stringify([...allowed])); } catch (e) { console.error(e); } around(); }), `Always allow ${word}`));
  });
}

let timer;
function toast(t) { $('toast').textContent = t; $('toast').hidden = false; clearTimeout(timer); timer = setTimeout(() => { $('toast').hidden = true; }, 4000); }

$('download').onclick = async () => {
  leave(); render();
  const blank = slides.findIndex(s => !fixed(s) && !tidy(s.blocks).length), n = $('checks').querySelectorAll('.check').length;
  if (blank >= 0) { select(blank); return toast('This slide has no text. Fill it in or remove it.'); }
  $('download').disabled = true;
  try {
    const url = URL.createObjectURL(await makePptx(template, layout, slides));
    el('a', { href: url, download: `${fileName}.pptx` }).click();
    setTimeout(() => URL.revokeObjectURL(url), 60000);
    if (refused) unsaved = false;          // the file is the only copy, and it is safe now
    toast(n ? `PowerPoint downloaded. ${n === 1 ? '1 check is' : n + ' checks are'} still open.` : 'PowerPoint downloaded');
  } catch (e) { console.error(e); toast("The PowerPoint couldn't be made. Reload the page and try again."); }
  finally { $('download').disabled = false; }
};


// ---------------------------------------------------------------- a template of your own
function templates(mode, f) { return db('templates', mode, f); }
async function db(name, mode, f) {
  const run = () => new Promise((ok, no) => {
    const t = box.transaction(name, mode), q = f(t.objectStore(name));
    t.onabort = () => no(t.error);
    if (mode === 'readonly') q.onsuccess = () => ok(q.result);
    else { t.oncomplete = () => ok(); t.commit?.(); }          // commit: saved even when the page is closing
  });
  if (box) try { return await run(); } catch { box?.close(); box = null; }          // Safari can drop the connection while the page sleeps: open it again
  box = await new Promise((ok, no) => {
    const r = indexedDB.open('sermon-deck-hub', 2);
    r.onupgradeneeded = () => { for (const [n, keyPath] of [['templates', 'slug'], ['decks', 'id']]) if (!r.result.objectStoreNames.contains(n)) r.result.createObjectStore(n, { keyPath }); };
    r.onerror = () => no(r.error); r.onsuccess = () => ok(r.result);
  });
  const mine = box, gone = () => { mine.close(); if (box === mine) box = null; };
  box.onclose = gone; box.onversionchange = gone;
  return run();
}
function blobs(pics) { const urls = {}; return async name => urls[name] ??= URL.createObjectURL(pics[name]); }
async function face(name, buf, weight = '400') {
  const f = await new FontFace(name, buf, { weight }).load();
  for (const x of [...document.fonts]) if (x.family.replace(/["']/g, '') === name && x.weight === weight) document.fonts.delete(x);
  document.fonts.add(f);
}
async function useFonts(slug, files) {
  const out = {};
  for (const k of ['head', 'body', 'bold']) { out[k] = new Font(files[k]); await face(`${slug}-${k === 'bold' ? 'body' : k}`, files[k], k === 'bold' ? '700' : '400'); }
  return out;
}

const DESIGNS = { cover: 'Cover', point: 'Point', point2: 'Point, every second one', heading: 'Heading and text', scripture: 'Scripture', statement: 'Statement' };
const one = t => [[t, false]];
const SAMPLE = {
  point: [one('A point from the notes')], point2: [one('The next point')], heading: [one('The heading'), one('The text under the heading goes here.')],
  scripture: [one('John 1:14 NLT'), one('The verses go here. This is about as long as a normal passage, so you can see how the lines will break on the slide and if they stay clear of the artwork.')],
  statement: [one('One or two sentences from the notes go here.')],
};
let T, G, old, drawn, faces, ready = 0;

/** The font files for a family: from the template, a font file the person added, or a series that is already here. */
async function fontsOf(family) {
  const f = T.fonts[family] ?? {}, bold = f.bold ?? T.fonts[family + ' Bold']?.regular;
  if (f.regular && bold) return { regular: f.regular, bold };
  for (const { slug } of index) {
    const s = await get(`series/${slug}/series.json`), file = k => get(`series/${slug}/${s.fonts[k].file}`, 'arrayBuffer');
    if (s.fonts.body.family === family) return { regular: f.regular ?? await file('body'), bold: bold ?? await file('bold') };
    if (s.fonts.head.family === family) return { regular: f.regular ?? await file('head') };
  }
  return f.regular ? { regular: f.regular } : null;
}

async function openTemplate(buf, saved, name) {
  fail(''); toast('Reading the template...');
  try {
    T = await readTemplate(buf.slice(0)); old = saved ?? null;
    G = guess(T, name ?? saved.series.name); drawn = new Map(); faces = new Map();
    if (saved) { G = { ...G, ...structuredClone(saved.setup) }; Object.assign(T.fonts, saved.added); }
    T.added = { ...saved?.added };
    faces.fallback = await fontsOf('Open Sans');
    await face('tpl-fallback', faces.fallback.regular);
    for (const f of T.fontNames) {
      const has = await fontsOf(f);
      faces.set(f, has);
      if (has) { await face('tpl-' + f, has.regular); if (has.bold) await face('tpl-' + f, has.bold, '700'); }
    }
    own.set('draft', n => { if (!drawn.has(n)) drawn.set(n, drawSlide(T, +n.slice(1), n[0] === 's')); return drawn.get(n).then(b => b.url ??= URL.createObjectURL(b)); });
    $('start').hidden = true; $('setup').hidden = false; $('toast').hidden = $('roughnote').hidden = true; scrollTo(0, 0);
    setupScreen(); await setupFonts();
  } catch (e) {
    console.error(e); $('toast').hidden = true; closeSetup();
    fail(e instanceof Problem ? e.message : "That template couldn't be read. Open it in PowerPoint, save it again as .pptx, and try once more.");
  }
}
function closeSetup() { ready++; $('setup').hidden = true; $('start').hidden = false; own.delete('draft'); T = G = old = null; }
$('tplcancel').onclick = () => { closeSetup(); scrollTo(0, 0); };

function setupScreen() {
  const names = T.fontNames.filter(f => baseFont(T, f) === f);
  const pickFont = (k, text) => el('label', {}, text, el('select', { onchange: e => { G[k] = e.target.value; setupFonts(); } }, ...names.map(f => el('option', { value: f, textContent: f, selected: f === G[k] }))));
  $('fields').replaceChildren(
    el('label', {}, 'Series name', el('input', { value: G.name, maxLength: 60, oninput: e => { G.name = e.target.value; } })),
    pickFont('head', 'Heading font'), pickFont('body', 'Text font'),
    ...(G.tail.slides.length ? [el('label', { className: 'tick' }, el('input', { type: 'checkbox', checked: G.tail.on, onchange: e => { G.tail.on = e.target.checked; } }),
      ` Add the template's last ${G.tail.slides.length === 1 ? 'slide' : G.tail.slides.length + ' slides'} without text to the end of every deck`)] : []));
  const words = n => T.texts[n].map(b => b.text).join(' ').slice(0, 40) || 'no text';
  $('designs').replaceChildren(...Object.entries(DESIGNS).map(([k, title]) => el('section', {},
    el('h2', { textContent: title, id: 'd-' + k }),
    el('select', { ariaLabel: `Design for ${title}`, onchange: e => { const n = +e.target.value; G.use[k] = n ? { slide: n, area: look(T, G, n).area } : { slide: 0 }; preview(); } },
      ...(k === 'point2' ? [el('option', { value: 0, textContent: 'Same design as the first', selected: !G.use[k].slide })] : []),
      ...T.order.map((n, i) => el('option', { value: n, textContent: `Slide ${i + 1}: ${words(n)}`, selected: n === G.use[k].slide }))),
    el('div', { className: 'slide', id: 'p-' + k }))));
}

async function setupFonts() {
  const turn = ++ready, lost = [...new Set([G.head, G.body])].filter(f => !faces.get(f)), pickOf = async f => faces.get(f) ?? faces.fallback;
  const h = await pickOf(G.head), b = await pickOf(G.body);
  T.use = { head: h.regular, body: b.regular, bold: b.bold ?? b.regular };
  T.face = `draft-${turn % 2}`;
  T.metrics = await useFonts(T.face, T.use);
  if (turn !== ready) return;
  $('fontnote').hidden = !lost.length;
  $('fontnote').replaceChildren(...lost.map(f => {
    const file = el('input', { type: 'file', accept: '.ttf,.otf', hidden: true, onchange: async e => {
      const buf = e.target.files[0] && fontFile(new Uint8Array(await e.target.files[0].arrayBuffer().catch(() => new ArrayBuffer(4))));
      if (!buf) return toast("That font file couldn't be used. Choose a .ttf or .otf file.");
      T.fonts[f] = T.added[f] = { regular: buf }; faces.set(f, { regular: buf }); await face('tpl-' + f, buf); drawn.clear(); setupFonts();
    } });
    return el('ul', {}, el('li', {}, el('span', { textContent: `The font "${f}" isn't in this file, so text sizes are estimated. Add the font file for an exact fit. It must also be installed on the computer that shows the slides.` }), button('Add font file', () => file.click()), file));
  }));
  preview();
}

function preview() {
  const s = toSeries(T, G, 'draft'), L = new Layout(s, T.metrics), shown = { ...s, face: T.face };
  for (const k of Object.keys(DESIGNS)) {
    const box = $('p-' + k), u = G.use[k];
    box.hidden = !u.slide;
    if (box.hidden) continue;
    if (k === 'cover') { show(box, { tpl: u.slide, boxes: null }, shown, L); continue; }
    const kind = k === 'point2' ? 'point' : k, [a, b] = L.all(k === 'point2' ? [{ kind, blocks: SAMPLE.point }, { kind, blocks: SAMPLE.point2 }] : [{ kind, blocks: SAMPLE[k] }]);
    show(box, b ?? a, shown, L);
    box.append(areaBox(box, u, DESIGNS[k]));
  }
  const t = T, used = [...new Set(Object.values(G.use).map(u => u.slide).filter(Boolean))], bare = used.some(n => !t.texts[n].length && !t.tone[n]);
  Promise.allSettled([...drawn.values()]).then(() => {
    if (t !== T) return;
    const odd = used.filter(n => t.rough.has(n)).map(n => t.order.indexOf(n) + 1).sort((a, b) => a - b);
    $('roughnote').hidden = !odd.length;
    $('roughnote').textContent = `Parts of slide ${odd.join(', ')} can't be shown exactly here, such as a table, chart or special shape. Check them in PowerPoint once you've made a deck.`;
    if (bare && used.every(n => t.texts[n].length || t.tone[n])) preview();          // the text colour is known now
  });
}

/** The dashed text area: drag it, pull its corner, or use the arrow keys (Shift changes the size). */
function areaBox(box, u, title) {
  const a = el('div', { className: 'area', tabIndex: 0, role: 'group', ariaLabel: `Text area for ${title}. Arrow keys move it, Shift and arrow keys change its size.` }, el('i'));
  const put = () => Object.assign(a.style, { left: cq(u.area[0]), top: cq(u.area[1]), width: cq(u.area[2] - u.area[0]), height: cq(u.area[3] - u.area[1]) });
  const move = ([x0, y0, x1, y1], dx, dy, size) => {
    const lim = (v, lo, hi) => Math.round(Math.min(hi, Math.max(lo, v)));
    if (size) u.area = [x0, y0, lim(x1 + dx, x0 + 300, 1900), lim(y1 + dy, y0 + 150, 1060)];
    else { dx = lim(dx, 20 - x0, 1900 - x1); dy = lim(dy, 20 - y0, 1060 - y1); u.area = [x0 + dx, y0 + dy, x1 + dx, y1 + dy]; }
    put();
  };
  const again = () => { preview(); box.querySelector('.area').focus({ preventScroll: true }); };
  a.onpointerdown = e => {
    e.preventDefault(); a.focus(); a.setPointerCapture(e.pointerId);
    const from = u.area, size = e.target !== a, k = 1920 / box.clientWidth;
    a.onpointermove = m => move(from, (m.clientX - e.clientX) * k, (m.clientY - e.clientY) * k, size);
    a.onpointerup = a.onpointercancel = () => { a.onpointermove = null; again(); };
  };
  a.onkeydown = e => {
    const d = { ArrowLeft: [-20, 0], ArrowRight: [20, 0], ArrowUp: [0, -20], ArrowDown: [0, 20] }[e.key];
    if (d) { e.preventDefault(); move(u.area, ...d, e.shiftKey); again(); }
  };
  put();
  return a;
}

$('tplsave').onclick = async () => {
  G.name = G.name.trim();
  if (!G.name) return toast('Give the series a name.');
  $('tplsave').disabled = true;
  try {
    await Promise.all(Object.values(G.use).filter(u => u.slide).map(u => pic(`series/draft/b${u.slide}.jpg`)));
    const slug = old?.slug ?? 'own-' + Date.now(), s = toSeries(T, G, slug), pics = {};
    const need = new Set(['s' + s.cover, ...(s.week_titles ?? []).map(n => 's' + n), ...[...s.point, ...s.heading, s.scripture, s.statement].map(d => 'b' + d.slide)]);
    for (const n of need) { await pic(`series/draft/${n}.jpg`); pics[n] = await drawn.get(n); }
    const { name, ...setup } = G;
    const row = { slug, series: s, setup, added: T.added, fonts: T.use, pics, template: await packTemplate(T) };
    await templates('readwrite', store => store.put(row));
    navigator.storage?.persist?.();
    if (series?.slug === slug) series = null;
    closeSetup(); await tiles(slug); scrollTo(0, 0); toast('Template saved. Now add the notes.');
  } catch (e) {
    console.error(e);
    toast(e?.name === 'QuotaExceededError' ? 'There is no space left in this browser for the template.' : "The template couldn't be saved. A private window can't keep templates.");
  } finally { $('tplsave').disabled = false; }
};
