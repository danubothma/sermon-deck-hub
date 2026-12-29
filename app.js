import { Font, Layout, makePptx, readNotes, mark, plan, gaps, missedHeads, fewMarked, classify, isSep, textOf } from './engine.js';
import { Problem, baseFont, drawSlide, fontFile, guess, look, packTemplate, readTemplate, toSeries } from './template.js';
import { loadSpeller, fixWord } from './spell.js';

const $ = id => document.getElementById(id);
const el = (tag, props = {}, ...kids) => { const e = Object.assign(document.createElement(tag), props); e.append(...kids.filter(k => k != null)); return e; };
const button = (text, onclick, cls = '') => el('button', { type: 'button', textContent: text, className: cls, onclick });
const KINDS = { point: 'Point', heading: 'Heading and text', scripture: 'Scripture', statement: 'Statement', list: 'Letter list' };
const fixed = s => ['cover', 'week'].includes(s.kind);
const HEADS = { point: Infinity, heading: 1, scripture: 1 };          // lines set in the heading face, so never shown as bold

let index, series, layout, template, notes, fileName, how, slides = [], undo = [], editing = -1, dirty = false, passed = new Set();          // passed: warnings about the notes the person has checked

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
  const tile = (s, i) => {
    const img = el('img', { alt: '' });
    pic(`series/${s.slug}/s${s.cover}.jpg`).then(u => { img.src = u; }, console.error);
    return el('label', {}, img, el('input', { type: 'radio', name: 'series', value: s.slug, checked: chosen ? s.slug === chosen : !i }), s.name, s.setup ? el('small', { textContent: 'Only on this computer' }) : null);
  };
  $('series').replaceChildren(...index.map(tile), ...added.map(t => el('div', { className: 'tile' }, tile({ ...t, name: t.series.name, cover: t.series.cover }, 1),
    el('div', {}, button('Change', () => openTemplate(t.template, t), 'quiet'), button('Remove', async () => {
      if (!confirm(`Remove the template "${t.series.name}" from this computer?`)) return;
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

async function open(file) {
  fail('');
  if (!file) return;
  if (/\.pptx$/i.test(file.name)) return openTemplate(await file.arrayBuffer(), null, file.name.replace(/\.pptx$/i, ''));
  if (!/\.docx$/i.test(file.name)) return fail('Use a Word file that ends in .docx. In Word or Google Docs, save or download the notes as .docx.');
  $('pick').disabled = true;
  try {
    let read;
    try { read = await readNotes(await file.arrayBuffer()); }
    catch (e) { console.error(e); return fail("That file couldn't be read. Open it in Word, save it again as .docx, and try once more."); }
    if (!read.paras.length) return fail('There is no text in that file.');
    try { await loadSeries(document.querySelector('[name=series]:checked').value); }
    catch (e) { console.error(e); return fail("The series didn't load. Check your internet and try again."); }
    notes = read; fileName = file.name.replace(/\.docx$/i, '');
    how = notes.red && notes.highlight ? 'both' : notes.red ? 'red' : 'highlight';
    undo = []; skipped = new Set(); passed = new Set();
    try { build(); } catch (e) { console.error(e); return fail("These notes couldn't be turned into slides. Send the Word file to the person who sent you the link."); }
    startSpelling();
    $('start').hidden = true; $('editor').hidden = false; scrollTo(0, 0);
  } finally { $('pick').disabled = false; $('file').value = ''; }
}
$('pick').onclick = () => $('file').click();
$('file').onchange = e => open(e.target.files[0]);
$('tplfile').onchange = e => { const f = e.target.files[0]; e.target.value = ''; if (f && !/\.pptx$/i.test(f.name)) fail('Use a PowerPoint file that ends in .pptx. In Canva, choose Share, Download, PPTX.'); else open(f); };
addEventListener('dragover', e => { e.preventDefault(); $('drop').classList.add('over'); });
addEventListener('dragleave', e => { if (!e.relatedTarget) $('drop').classList.remove('over'); });
addEventListener('drop', e => { e.preventDefault(); $('drop').classList.remove('over'); if (!$('start').hidden) open(e.dataTransfer.files[0]); });

function build() {
  mark(notes, how);
  slides = plan(notes, series); editing = -1; dirty = false;
  render();
}
$('marks').onclick = e => { const m = e.target.dataset.m; if (m && m !== how) { save(); how = m; build(); } };

// ---------------------------------------------------------------- changes
const save = () => { undo.push(JSON.stringify({ slides, how })); dirty = true; };
function change(f, focus) { save(); f(); render(); if (focus !== undefined) $('s' + focus)?.focus({ preventScroll: true }); }
$('undo').onclick = () => {
  if (!undo.length) return;
  const old = JSON.parse(undo.pop());
  how = old.how; mark(notes, how); slides = old.slides; editing = -1; dirty = true; render();
};
$('restart').onclick = () => {
  if (dirty && !confirm('Leave these slides? Your changes will be lost.')) return;
  dirty = false; $('editor').hidden = true; $('start').hidden = false; scrollTo(0, 0);
};
addEventListener('beforeunload', e => { if (dirty) e.preventDefault(); });

const heads = s => HEADS[s.kind] ?? 0;
const toText = s => s.blocks.map((b, i) => i < heads(s) ? textOf(b) : b.map(([t, bold]) => bold && t.trim() ? t.replace(/^(\s*)([\s\S]*?)(\s*)$/, '$1**$2**$3') : t).join('')).join('\n');
const fromText = t => t.split('\n').map(l => l.trim()).filter(Boolean).map(l => l.split('**').map((x, i) => [x, i % 2 === 1]).filter(r => r[0])).filter(b => textOf(b));

function join(i) {
  const a = slides[i], b = slides[i + 1], same = a.kind === 'scripture' && b.kind === 'scripture' && textOf(a.blocks[0]) === textOf(b.blocks[0]);
  slides.splice(i, 2, { ...a, kind: a.kind === 'point' ? 'heading' : a.kind, blocks: [...a.blocks, ...b.blocks.slice(same ? 1 : 0)], src: [...new Set([...a.src, ...b.src])], check: a.check && !same ? a.check : undefined });
}
function add(...paras) {
  let first;
  change(() => paras.forEach(p => {
    const runs = p.all.map(r => [r[0], r[1]]), [s] = classify([{ ...p, runs, on: true }], series);
    if (!s) return;
    let at = 0;
    slides.forEach((x, i) => { if (x.src.length && Math.min(...x.src) < p.i || i === 0 || x.kind === 'week') at = i + 1; });
    slides.splice(at, 0, s); first ??= at;
  }));
  $('s' + first)?.focus({ preventScroll: true }); $('r' + first)?.scrollIntoView({ block: 'center' });
}

// ---------------------------------------------------------------- drawing
const cq = px => `${px / 19.2}cqw`;
function paint() {
  const L = layout.all(slides);
  L.forEach((l, i) => { show($('v' + i), l, series, layout); $('o' + i).hidden = !l.over; });
  return L;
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
      return e;
    }));
    Object.assign(d.style, { left: cq(b.x), top: cq(b.y), width: cq(b.w) });
    return d;
  }));
}

function noteLine(p, missing) {
  const runs = p.all.map(([t, b]) => b ? el('b', { textContent: t }) : t);
  if (!missing) return el('p', { className: 'p' }, ...runs);
  return el('div', { className: 'p off' + (missing === 'gap' ? ' gap' : ''), id: 'n' + p.i }, el('span', {}, ...runs),
    button(p.on ? 'Add back' : 'Add as slide', () => add(p), 'quiet'));
}

function editor(s, i) {
  const kind = el('select', { onchange: e => { save(); s.kind = e.target.value; delete s.check; render(); $('s' + i).focus({ preventScroll: true }); } },
    ...Object.entries(KINDS).filter(([k]) => series[k]).map(([k, t]) => el('option', { value: k, textContent: t, selected: k === s.kind })));
  const box = el('textarea', { value: toText(s), id: 't' + i });
  let saved = false;
  box.oninput = () => { if (!saved) { save(); saved = true; } s.blocks = fromText(box.value); delete s.check; paint(); $('undo').disabled = false; };
  const split = () => {
    const at = box.selectionStart, a = fromText(box.value.slice(0, at)), b = fromText(box.value.slice(at));
    if (!a.length || !b.length || s.kind === 'scripture' && a.length < 2) return toast('Click in the text where the next slide should start');
    if ((box.value.slice(0, at).split('**').length - 1) % 2) return toast('Split outside the ** bold ** words');
    change(() => {
      const verse = s.kind === 'scripture', check = 'Set the verse numbers for this part.';
      if (verse) b.unshift(a[0]);
      slides.splice(i, 1, { ...s, blocks: a, ...(verse && { check }) }, { ...s, blocks: b, ...(verse && { check }) });
      editing = -1;
    }, i + 1);
  };
  return el('div', { className: 'edit' }, el('label', {}, 'Slide type', kind), el('label', {}, 'Text', box),
    el('p', { className: 'hint', textContent: (s.kind === 'scripture' ? 'The first line is the reference. ' : s.kind === 'heading' ? 'The first line is the heading. ' : '') + 'Each line is its own paragraph. **Stars** make words bold.' }),
    button('Split at cursor', split), ' ', button('Done', () => { editing = -1; render(); $('s' + i).focus({ preventScroll: true }); }));
}

function slideCard(s, i) {
  const last = slides.length - 1, free = !fixed(s), swap = j => change(() => { editing = -1; [slides[i], slides[j]] = [slides[j], slides[i]]; }, j);
  const t = (text, f, label) => { const b = button(text, f, 'quiet'); b.setAttribute('aria-label', `${label ?? text}, slide ${i + 1}`); return b; };
  return el('div', { id: 's' + i, tabIndex: -1 },
    el('div', { className: 'meta' }, `${i + 1}  ${KINDS[s.kind] ?? (s.kind === 'week' ? 'Week title' : 'Cover')}`,
      el('span', { className: 'chip', id: 'o' + i, textContent: 'Too full: split it', hidden: true })),
    el('div', { className: 'slide', id: 'v' + i, role: 'img', ariaLabel: `Slide ${i + 1}: ${s.blocks.map(textOf).join('. ') || 'series artwork'}` }),
    s.kind === 'week' && el('div', { className: 'edit' }, el('label', {}, 'Week title', el('select', { onchange: e => change(() => { s.tpl = +e.target.value; delete s.check; }, i) },
      ...series.week_titles.map(n => el('option', { value: n, textContent: series.week_texts[n].filter(x => x !== 'nbsp').join(' · '), selected: n === s.tpl }))))) || null,
    el('div', { className: 'tools' },
      free ? t(editing === i ? 'Close' : 'Edit', () => { editing = editing === i ? -1 : i; render(); ($('t' + i) ?? $('s' + i)).focus({ preventScroll: true }); }) : null,
      free && i < last && !fixed(slides[i + 1]) ? t('Join with next', () => change(() => { editing = -1; join(i); }, i)) : null,
      i ? t('Move up', () => swap(i - 1)) : null, i < last ? t('Move down', () => swap(i + 1)) : null,
      slides.length > 1 ? t('Remove', () => { change(() => { editing = -1; slides.splice(i, 1); }, Math.min(i, last - 1)); toast('Slide removed. Undo brings it back.'); }) : null),
    editing === i ? editor(s, i) : null);
}

function render() {
  const home = new Map(), left = slides.map(() => []), now = notes.paras.map(p => ({ ...p, on: slides.some(s => s.src.includes(p.i)) })), gap = gaps(now), heads = passed.has('heads') ? [] : missedHeads(now);
  slides.forEach((s, i) => s.src.forEach(n => { if (!home.has(n)) home.set(n, i); }));
  let at = 0;
  for (const p of notes.paras) { at = home.get(p.i) ?? at; if (!isSep(textOf(p.all))) left[at].push(p); }
  $('rows').replaceChildren(...slides.map((s, i) => {
    const out = [];
    let run = [];
    const flush = () => {
      const lines = run.map(p => noteLine(p, gap.has(p.i) || p.on ? 'gap' : 'off'));
      if (run.length > 3) out.push(el('details', { open: run.some(p => gap.has(p.i) || p.on) }, el('summary', { textContent: `${run.length} lines not on a slide` }), ...lines));
      else out.push(...lines);
      run = [];
    };
    for (const p of left[i]) if (home.has(p.i)) { flush(); out.push(noteLine(p)); } else run.push(p);
    flush();
    return el('section', { className: 'row', id: 'r' + i }, el('div', {}, ...out), el('div', { className: 'right' }, slideCard(s, i)));
  }));
  const L = paint(), go = (text, id) => button(text, () => $(id).scrollIntoView({ block: 'center' }), 'quiet'), items = [];
  if (!notes.paras.some(p => p.on)) items.push(el('li', {}, el('span', { textContent: 'No red or highlighted text in these notes. Mark the slide text in Word, or add lines below.' })));
  const right = k => button('Looks right', () => { passed.add(k); render(); }, 'quiet'), short = t => t.length > 60 ? t.slice(0, 57).trim() + '...' : t;
  if (fewMarked(now, home.size) && !passed.has('few')) items.push(el('li', {}, el('span', { textContent: `Only ${home.size} of the ${now.length} lines in these notes ${home.size === 1 ? 'is' : 'are'} on a slide. Is everything marked?` }), right('few')));
  if (heads.length) items.push(el('li', {}, el('span', { textContent: `The numbered headings aren't on a slide: ${heads.map(p => short(textOf(p.all))).join(' · ')}` }), button(heads.length === 2 ? 'Add both' : `Add all ${heads.length}`, () => add(...heads), 'quiet'), right('heads')));
  for (const p of notes.paras) if (!home.has(p.i) && !isSep(textOf(p.all)) && (gap.has(p.i) || p.on)) items.push(el('li', {},
    el('span', { textContent: `${p.on ? 'Marked, but not on a slide' : "A numbered point isn't marked"}: ${textOf(p.all).slice(0, 80)}` }), go('Show', 'n' + p.i)));
  slides.forEach((s, i) => {
    if (s.check) items.push(el('li', {}, el('span', { textContent: `Slide ${i + 1}: ${s.check}` }), go('Show', 'r' + i), button('Looks right', () => change(() => delete s.check), 'quiet')));
    if (L[i].over) items.push(el('li', {}, el('span', { textContent: `Slide ${i + 1} has too much text. Split it.` }), go('Show', 'r' + i)));
  });
  spelling();
  $('checks').hidden = !items.length;
  $('checks').replaceChildren('Check before you download', el('ul', {}, ...items));
  $('name').textContent = fileName; $('count').textContent = `${series.name}, ${slides.length} slides`;
  $('undo').disabled = !undo.length;
  $('marks').hidden = !(notes.red && notes.highlight);
  document.querySelectorAll('[data-m]').forEach(b => b.setAttribute('aria-pressed', b.dataset.m === how));
}

// ---------------------------------------------------------------- spelling
let speller, loading, spellError = false, skipped = new Set();
// Words the person always allows, kept in this browser. A private window may refuse to store them; then they last until the page closes.
let allowed = new Set();
try { allowed = new Set(JSON.parse(localStorage.getItem('spell-allowed') ?? '[]')); } catch (e) { console.error(e); }
async function startSpelling() {
  if (speller || loading) return;
  loading = true; spellError = false; spelling();
  try { speller = await loadSpeller(async n => { const r = await fetch('spell/' + n); if (!r.ok) throw new Error(n + ' ' + r.status); return r.text(); }); }
  catch (e) { console.error(e); spellError = true; }
  loading = false; spelling();
}
function spelling() {
  const box = $('spelling'), title = t => el('h2', { textContent: t, tabIndex: -1 });
  box.hidden = false;
  if (!speller) return box.replaceChildren(title(spellError ? "The spelling couldn't be checked." : 'Checking the spelling...'), ...(spellError ? [button('Try again', startSpelling)] : []));
  const words = speller.check(slides, w => skipped.has(w) || allowed.has(w)), one = words.length === 1;
  box.replaceChildren(title(words.length ? `Spelling: ${words.length} ${one ? 'word' : 'words'} to check` : 'Spelling: nothing to fix'), ...(words.length ? [el('ul', {}, ...words.map(({ word, at }, n) => {
    const { slide, block, start } = at[0], line = slides[slide].blocks[block].map(r => r[0]).join(''), end = start + word.length;
    const from = start > 60 ? line.indexOf(' ', start - 50) + 1 : 0, to = line.length > end + 60 ? line.lastIndexOf(' ', end + 50) : line.length;
    const on = [...new Set(at.map(a => a.slide + 1))], act = f => () => { f(); const h = [...$('spelling').querySelectorAll('li')]; (h[Math.min(n, h.length - 1)]?.querySelector('button') ?? $('spelling').querySelector('h2')).focus({ preventScroll: true }); };
    const b = (text, f, label, cls) => { const x = button(text, f, cls); x.setAttribute('aria-label', label); return x; };
    return el('li', {}, el('p', {}, `${on.length > 1 ? 'Slides' : 'Slide'} ${on.join(', ')}: ${from ? '... ' : ''}${line.slice(from, start)}`, el('mark', { textContent: word }), line.slice(end, Math.max(end, to)) + (to < line.length ? ' ...' : '')),
      el('div', {}, ...speller.suggest(word, line).map(s => b(s, act(() => change(() => fixWord(slides, word, s))), `Change ${word} to ${s}`))),
      el('div', { className: 'more' }, b('Skip', act(() => { skipped.add(word); spelling(); }), `Skip ${word}`, 'quiet'),
        b('Always allow', act(() => { allowed.add(word); try { localStorage.setItem('spell-allowed', JSON.stringify([...allowed])); } catch (e) { console.error(e); } spelling(); }), `Always allow ${word}`, 'quiet'),
        b('Edit slide', () => { editing = slide; render(); $('r' + slide).scrollIntoView({ block: 'center' }); $('t' + slide)?.focus({ preventScroll: true }); }, `Edit slide ${slide + 1}`, 'quiet')));
  }))] : []), ...(allowed.size ? [button(`Clear allowed words (${allowed.size})`, () => {
    allowed.clear(); try { localStorage.removeItem('spell-allowed'); } catch (e) { console.error(e); }
    spelling(); $('spelling').querySelector('h2').focus({ preventScroll: true });
  }, 'quiet')] : []));
}

let timer;
function toast(t) { $('toast').textContent = t; $('toast').hidden = false; clearTimeout(timer); timer = setTimeout(() => { $('toast').hidden = true; }, 4000); }

$('download').onclick = async () => {
  if (slides.some(s => !fixed(s) && !s.blocks.length)) return toast('One slide has no text. Fill it in or remove it.');
  $('download').disabled = true;
  try {
    const url = URL.createObjectURL(await makePptx(template, layout, slides));
    el('a', { href: url, download: `${fileName}.pptx` }).click();
    setTimeout(() => URL.revokeObjectURL(url), 60000);
    dirty = false; toast('PowerPoint downloaded');
  } catch (e) { console.error(e); toast("The PowerPoint couldn't be made. Reload the page and try again."); }
  finally { $('download').disabled = false; }
};


// ---------------------------------------------------------------- a template of your own
function templates(mode, f) {
  return new Promise((ok, no) => {
    const r = indexedDB.open('sermon-deck-hub', 1);
    r.onupgradeneeded = () => r.result.createObjectStore('templates', { keyPath: 'slug' });
    r.onerror = () => no(r.error);
    r.onsuccess = () => {
      const t = r.result.transaction('templates', mode), q = f(t.objectStore('templates'));
      t.oncomplete = () => { r.result.close(); ok(q.result); }; t.onabort = () => { r.result.close(); no(t.error); };
    };
  });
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
