import { Font, Layout, makePptx, readNotes, mark, plan, gaps, classify, isSep, textOf } from './engine.js';

const $ = id => document.getElementById(id);
const el = (tag, props = {}, ...kids) => { const e = Object.assign(document.createElement(tag), props); e.append(...kids.filter(k => k != null)); return e; };
const button = (text, onclick, cls = '') => el('button', { type: 'button', textContent: text, className: cls, onclick });
const KINDS = { point: 'Point', heading: 'Heading and text', scripture: 'Scripture', statement: 'Statement', list: 'Letter list' };
const fixed = s => ['cover', 'week'].includes(s.kind);
const HEADS = { point: Infinity, heading: 1, scripture: 1 };          // lines set in the heading face, so never shown as bold

let series, layout, template, notes, fileName, how, slides = [], undo = [], editing = -1, dirty = false;

// The series files are encrypted. The key is the part of the team link after #k=.
let key;
async function get(path, as = 'json') {
  const r = await fetch(path + '.bin');
  if (!r.ok) throw new Error(path + ' ' + r.status);
  const b = await r.arrayBuffer(), d = await crypto.subtle.decrypt({ name: 'AES-GCM', iv: b.slice(0, 12) }, key, b.slice(12));
  return as === 'json' ? JSON.parse(new TextDecoder().decode(d)) : d;
}
const pics = new Map();
const pic = path => {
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
else try {
  (await get('series/index.json')).forEach((s, i) => {
    const img = el('img', { alt: '' });
    pic(`series/${s.slug}/s${s.cover}.jpg`).then(u => { img.src = u; }, console.error);
    $('series').append(el('label', {}, img, el('input', { type: 'radio', name: 'series', value: s.slug, checked: !i }), s.name));
  });
} catch (e) {
  console.error(e);
  stop(e.name === 'OperationError' ? LINK : "The series didn't load. Check your internet and reload the page.");
}

async function loadSeries(slug) {
  if (series?.slug === slug) return;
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
    undo = []; build();
    $('start').hidden = true; $('editor').hidden = false; scrollTo(0, 0);
  } finally { $('pick').disabled = false; $('file').value = ''; }
}
$('pick').onclick = () => $('file').click();
$('file').onchange = e => open(e.target.files[0]);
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
const fromText = t => t.split('\n').map(l => l.trim()).filter(Boolean).map(l => l.split('**').map((x, i) => [x, i % 2 === 1]).filter(r => r[0]));

function join(i) {
  const a = slides[i], b = slides[i + 1], same = a.kind === 'scripture' && b.kind === 'scripture' && textOf(a.blocks[0]) === textOf(b.blocks[0]);
  slides.splice(i, 2, { ...a, kind: a.kind === 'point' ? 'heading' : a.kind, blocks: [...a.blocks, ...b.blocks.slice(same ? 1 : 0)], src: [...new Set([...a.src, ...b.src])], check: a.check && !same ? a.check : undefined });
}
function add(p) {
  const runs = p.all.map(r => [r[0], r[1]]), [s] = classify([{ ...p, runs, on: true }]);
  if (!s) return;
  let at = 0;
  slides.forEach((x, i) => { if (x.src.length && Math.min(...x.src) < p.i || i === 0 || x.kind === 'week') at = i + 1; });
  change(() => slides.splice(at, 0, s), at);
  $('r' + at).scrollIntoView({ block: 'center' });
}

// ---------------------------------------------------------------- drawing
const cq = px => `${px / 19.2}cqw`;
function paint() {
  const L = layout.all(slides);
  L.forEach((l, i) => {
    const box = $('v' + i);
    const bg = box.dataset.bg = `series/${series.slug}/${l.boxes ? 'b' : 's'}${l.tpl}.jpg`;
    pic(bg).then(u => { if (box.dataset.bg === bg) box.style.backgroundImage = `url("${u}")`; }, console.error);
    box.replaceChildren(...(l.boxes ?? []).map(b => {
      const d = el('div', {}, ...b.paras.map(p => {
        const e = el('p', {}, ...p.runs.map(([t, fam, size, col, bold]) => {
          const s = el('span', { textContent: t }), px = size * 4 / 3;
          Object.assign(s.style, { fontFamily: `"${series.slug}-${fam}"`, fontSize: cq(px), fontWeight: bold ? 700 : 400, letterSpacing: cq(layout.spc[fam] * px), color: '#' + layout.col(col) });
          return s;
        }));
        Object.assign(e.style, { lineHeight: cq(layout.pitch(p) * 4 / 3), textAlign: { ctr: 'center', r: 'right', l: 'left' }[p.align], fontSize: 0 });
        return e;
      }));
      Object.assign(d.style, { left: cq(b.x), top: cq(b.y), width: cq(b.w) });
      return d;
    }));
    $('o' + i).hidden = !l.over;
  });
  return L;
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
  const home = new Map(), left = slides.map(() => []), gap = gaps(notes.paras.map(p => ({ ...p, on: slides.some(s => s.src.includes(p.i)) })));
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
  for (const p of notes.paras) if (!home.has(p.i) && !isSep(textOf(p.all)) && (gap.has(p.i) || p.on)) items.push(el('li', {},
    el('span', { textContent: `${p.on ? 'Marked, but not on a slide' : "A numbered point isn't marked"}: ${textOf(p.all).slice(0, 80)}` }), go('Show', 'n' + p.i)));
  slides.forEach((s, i) => {
    if (s.check) items.push(el('li', {}, el('span', { textContent: `Slide ${i + 1}: ${s.check}` }), go('Show', 'r' + i), button('Looks right', () => change(() => delete s.check), 'quiet')));
    if (L[i].over) items.push(el('li', {}, el('span', { textContent: `Slide ${i + 1} has too much text. Split it.` }), go('Show', 'r' + i)));
  });
  $('checks').hidden = !items.length;
  $('checks').replaceChildren('Check before you download', el('ul', {}, ...items));
  $('name').textContent = fileName; $('count').textContent = `${series.name}, ${slides.length} slides`;
  $('undo').disabled = !undo.length;
  $('marks').hidden = !(notes.red && notes.highlight);
  document.querySelectorAll('[data-m]').forEach(b => b.setAttribute('aria-pressed', b.dataset.m === how));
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
