'use strict';
// ------------------------------------------------------------------ utilita'
const $ = s => document.querySelector(s);
const el = (tag, props = {}, ...kids) => {
  const e = document.createElement(tag);
  for (const [k, v] of Object.entries(props)) {
    if (k === 'style') e.style.cssText = v;
    else if (k === 'class') e.className = v;
    else if (k in e) e[k] = v;
    else e.setAttribute(k, v);
  }
  e.append(...kids.filter(k => k != null));  // solo testo: il contenuto dei PDF non diventa mai HTML
  return e;
};
const icon = code => el('i', {}, String.fromCharCode(code));
const MARKS = ['Highlight', 'Underline', 'StrikeOut', 'Squiggly'];
const INKS = { mark: ['#ffe14a', '#7ee787', '#79c0ff', '#ff9ecb', '#ffb066'], pen: ['#111111', '#0b5cad', '#d1242f', '#1a7f37'] };
const FACES = { Helv: 'Arial', Tiro: '"Times New Roman"', Cour: '"Courier New"' };

const S = {
  doc: null, pages: [], words: {}, views: [], z: 96 / 72, tool: 'select', sel: null, text: null,
  color: { mark: '#ffe14a', pen: '#d1242f', text: '#111111' }, width: 2, size: 12, font: 'Helv',
  hits: [], hit: -1, picked: new Set(), signs: [], place: null, links: {}, trail: [],
  tab: null, tabs: [],  // le schede: { id, name, path, dirty, view }
};

// ------------------------------------------------------------ dialogo col motore
/** Ogni richiesta va al documento di una scheda: di norma quella che si sta guardando. */
async function callIn(tab, name, ...args) {
  const r = await pywebview.api.call(tab, name, args);
  if (!r.ok) throw Object.assign(new Error(r.error), { password: r.password });
  return r.value;
}
const call = (name, ...args) => callIn(S.tab, name, ...args);
let chain = Promise.resolve();  // le modifiche partono una dopo l'altra, nell'ordine dei gesti
function edit(name, ...args) {
  const run = chain.then(async () => { const st = await call(name, ...args); apply(st); return st; });
  chain = run.catch(() => {});
  return run.catch(e => { toast(e.message, true); return null; });
}
/** Conferma la nota o il testo che si sta scrivendo, prima di salvare. */
async function flush() {
  if (document.activeElement) document.activeElement.blur();
  await chain;
}
async function guard(fn) {
  try { return await fn(); } catch (e) { toast(e.message, true); return null; } finally { busy(null); }
}

let toastTimer;
function toast(text, bad, action, run) {
  const t = $('#toast');
  clearTimeout(toastTimer);
  t.className = bad ? 'bad' : '';
  t.replaceChildren(text);
  if (action) t.append(el('button', { onclick: () => { t.replaceChildren(); run(); } }, action));
  toastTimer = setTimeout(() => t.replaceChildren(), action ? 12000 : bad ? 8000 : 4000);
}
const done = (text, path) => toast(text, false, 'Apri', () => pywebview.api.reveal(path));
function busy(text, value, onCancel) {
  $('#busy').hidden = text == null;
  if (text == null) return;
  $('#busytext').textContent = text;
  if (value == null) $('#busybar').removeAttribute('value'); else $('#busybar').value = value;
  $('#cancel').hidden = !onCancel;
  $('#cancel').onclick = onCancel || null;
}

/** Finestra di dialogo generica. Restituisce i valori dei campi, o null se annullata. */
function form({ title, text, fields = [], ok = 'OK', body, wide, hideOk }) {
  return new Promise(resolve => {
    const d = $('#dlg'), inputs = {};
    let result = null;
    const f = el('form', { method: 'dialog', onsubmit: e => {
      if (hideOk) return e.preventDefault();
      result = Object.fromEntries(Object.entries(inputs).map(([k, i]) => [k, i.type === 'checkbox' ? i.checked : i.value]));
    } }, el('h2', {}, title), text ? el('p', {}, text) : null);
    for (const x of fields) {
      const i = x.options ? el('select', {}, ...x.options.map(([v, t]) => el('option', { value: v }, t)))
        : el('input', { type: x.type || 'text', placeholder: x.placeholder || '' });
      if (x.min != null) { i.min = x.min; i.max = x.max; }
      if (x.type === 'checkbox') i.checked = !!x.value; else if (x.value != null) i.value = x.value;
      inputs[x.name] = i;
      f.append(x.type === 'checkbox' ? el('label', { class: 'check' }, i, x.label) : el('label', {}, x.label, i));
    }
    if (body) f.append(body);
    f.append(el('div', { class: 'actions' }, el('button', { type: 'button', onclick: () => d.close() }, 'Annulla'),
      hideOk ? null : el('button', { class: 'primary' }, ok)));
    d.className = wide ? 'wide' : '';
    d.replaceChildren(f);
    d.onclose = () => resolve(result);
    d.showModal();
    const first = Object.values(inputs)[0];
    if (first) first.focus();
  });
}
const ask = (title, text, ok) => form({ title, text, ok });
const pick = (kind, name) => pywebview.api.pick(kind, name || '');
const stem = () => S.doc.name.replace(/\.pdf$/i, '');

// --------------------------------------------------------------- apri e salva
/** Apre i file scelti (o quelli indicati), ognuno nella sua scheda. */
async function openFiles(paths) {
  paths = paths || await pick('open') || [];
  let any = false;
  for (const p of paths) any = await openFile(p) || any;
  return any;
}
/** Apre un file in una nuova scheda; se e' gia' aperto torna alla sua scheda. */
async function openFile(path) {
  const norm = p => p.replace(/\//g, '\\').toLowerCase();  // Windows: C:/a e c:\A sono lo stesso file
  const same = S.tabs.find(t => t.path && norm(t.path) === norm(path));
  if (same) { await showTab(same.id); return true; }
  const ok = await newTab(async id => {
    for (let password = null; ;) {
      try {
        busy(/\.pdf$/i.test(path) ? 'Apro il documento…' : 'Converto il documento in PDF…');
        return await callIn(id, 'open', path, password);
      } catch (e) {
        busy(null);
        if (!e.password) throw e;
        const r = await form({ title: 'Password', text: e.message, fields: [{ name: 'pw', label: 'Password', type: 'password' }], ok: 'Apri' });
        if (!r) return null;
        password = r.pw;
      }
    }
  });
  if (!ok) return false;
  if (S.doc.readonly) toast('L’autore ha bloccato le modifiche: puoi leggere il PDF, non modificarlo.', true);
  else if (S.doc.signed) toast('Il PDF ha una firma digitale: salvandolo modificato la firma non sarà più valida.', true);
  return true;
}
function load(st) {
  Object.assign(S, { sel: null, text: null, hits: [], hit: -1, picked: new Set(), words: {}, trail: [] });
  $('#q').value = $('#hits').textContent = '';
  setTool('select');
  document.body.classList.remove('empty');
  apply(st);
  $('#viewer').scrollTop = 0;
  fit();
}
// --------------------------------------------------------------------- schede
const tab = (id = S.tab) => S.tabs.find(t => t.id === id);
/** Crea una scheda, ci mette il documento restituito da make(id) e la mostra. */
async function newTab(make) {
  const id = await pywebview.api.new_tab();
  let st = null;
  try { st = await make(id); } catch (e) { toast(e.message, true); } finally { busy(null); }
  if (!st) { pywebview.api.close_tab(id); return false; }
  await flush();
  keep();
  S.tabs.push({ id });
  S.tab = id;
  load(st);
  return true;
}
function keep() {  // ricorda punto e zoom della scheda che si lascia
  const t = tab();
  if (t) t.view = { top: $('#viewer').scrollTop, z: S.z, fitted: S.fitted };
}
async function showTab(id) {
  if (id === S.tab) return;
  await flush();
  const st = await callIn(id, 'state').catch(e => { toast(e.message, true); return null; });
  if (!st) return;
  keep();
  S.tab = id;
  load(st);
  const v = tab().view;
  if (v) { if (!v.fitted) zoom(v.z); $('#viewer').scrollTop = v.top; }
}
async function closeTab(id) {
  const t = tab(id);
  if (!t) return;
  if (id === S.tab) await flush();
  if (t.dirty && !await ask('Modifiche non salvate', `«${t.name}» ha modifiche non salvate. Se chiudi la scheda andranno perse.`, 'Chiudi senza salvare')) return;
  const k = S.tabs.indexOf(t);
  S.tabs.splice(k, 1);
  pywebview.api.close_tab(id);
  if (id !== S.tab) return drawTabs();
  S.tab = null;
  const next = S.tabs[Math.min(k, S.tabs.length - 1)];
  if (next) showTab(next.id); else home();
}
function cycle(step) {
  const k = S.tabs.findIndex(t => t.id === S.tab), n = S.tabs.length;
  if (n > 1) showTab(S.tabs[(k + step + n) % n].id);
}
function home() {  // nessuna scheda aperta: si torna alla pagina iniziale
  Object.assign(S, { doc: null, pages: [], views: [], sel: null, text: null, hits: [], hit: -1, picked: new Set(), words: {}, links: {} });
  $('#viewer').replaceChildren();
  $('#thumbs').replaceChildren();
  $('#notes').replaceChildren();
  hidePop();
  document.body.classList.add('empty');
  drawTabs();
  pywebview.api.title('PDF Sam');
}
function drawTabs() {
  $('#tabs').replaceChildren(...S.tabs.map(t => el('div', { class: t.id === S.tab ? 'tab on' : 'tab' },
    el('button', { role: 'tab', 'aria-selected': String(t.id === S.tab), title: t.path || t.name, onclick: () => showTab(t.id),
      onauxclick: e => { if (e.button === 1) closeTab(t.id); } }, el('span', {}, (t.dirty ? '● ' : '') + (t.name || '…'))),
    el('button', { class: 'icon', title: 'Chiudi (Ctrl+W)', 'aria-label': `Chiudi ${t.name}`, onclick: () => closeTab(t.id) }, icon(0xE711)))),
  el('button', { class: 'icon', title: 'Apri un altro file (Ctrl+O)', 'aria-label': 'Apri un altro file', onclick: () => openFiles() }, icon(0xE710)));
}

async function save(as) {
  await flush();
  if (!S.doc) return;
  let path = as ? null : S.doc.path;
  if (!path && !(path = await pick('save', S.doc.name))) return;
  if (await edit('save', path)) toast('Salvato. Le note restano modificabili.');
}
async function exportNotes() {
  await flush();
  const out = await pick('save', stem() + ' con note.pdf');
  if (!out) return;
  guard(async () => {
    busy('Scrivo le note nel margine…');
    const r = await call('export_notes', out);
    done(r.notes === 1 ? 'Copia creata con 1 nota visibile.' : `Copia creata con ${r.notes} note visibili.`, r.path);
  });
}

// ------------------------------------------------------------ stato -> schermo
function apply(st) {
  const { pages, ...doc } = st;
  S.doc = doc;
  if (st.full) {
    S.words = {};
    S.links = {};
    S.pages = Array.from({ length: st.count }, (_, i) => pages[i]);
    S.picked = new Set([...S.picked].filter(i => i < st.count));
    build();
    outline();
  } else {
    S.words = { ...S.words };
    S.links = { ...S.links };
    for (const i of Object.keys(pages).map(Number)) {
      S.pages[i] = pages[i];
      delete S.words[i];
      delete S.links[i];
      paint(i, true);
    }
  }
  if (S.sel && !annot(S.sel)) select(null);
  number();
  S.pages.forEach((_, i) => overlay(i));
  panel();
  titlebar();
}
const annot = s => s && S.pages[s.page] && S.pages[s.page].annots.find(a => a.xref === s.xref);

function number() {  // stesso ordine usato dal motore nella copia esportata
  let n = 0;
  for (const p of S.pages) {
    for (const a of p.annots) a.n = 0;
    p.annots.filter(a => a.note.trim())
      .sort((a, b) => Math.floor(a.rect[1]) - Math.floor(b.rect[1]) || a.rect[0] - b.rect[0])
      .forEach(a => { a.n = ++n; });
  }
}
function titlebar() {
  const d = S.doc;
  $('#undo').disabled = !d.undo;
  $('#redo').disabled = !d.redo;
  $('#count').textContent = 'di ' + d.count;
  Object.assign(tab(), { name: d.name, path: d.path, dirty: d.dirty });
  drawTabs();
  pywebview.api.title(`${d.dirty ? '● ' : ''}${d.name} – PDF Sam`);
}

const near = new IntersectionObserver(list => {
  for (const e of list) {
    const v = S.views[e.target.dataset.i];
    if (!v || v.el !== e.target) continue;
    v.near = e.isIntersecting;
    if (v.near) paint(+e.target.dataset.i);
    else { v.img.removeAttribute('src'); v.scale = 0; }  // memoria limitata anche con centinaia di pagine
  }
}, { root: $('#viewer'), rootMargin: '900px' });
const nearThumb = new IntersectionObserver(list => {
  for (const e of list) if (e.isIntersecting) { nearThumb.unobserve(e.target); thumb(+e.target.dataset.i); }
}, { root: $('#thumbs'), rootMargin: '400px' });

function build() {
  near.disconnect();
  nearThumb.disconnect();
  const top = $('#viewer').scrollTop;
  S.views = S.pages.map((p, i) => {
    const img = el('img', { alt: '' }), fields = el('div', { class: 'layer' }), links = el('div', { class: 'layer' }), over = el('div', { class: 'layer' });
    const e = el('div', { class: 'page' }, img, fields, links, over);
    e.dataset.i = i;
    wire(e, i);
    return { el: e, img, fields, links, over, scale: 0, ver: 0 };
  });
  $('#viewer').replaceChildren(...S.views.map(v => v.el));
  resize();
  $('#viewer').scrollTop = top;
  $('#thumbs').replaceChildren(...S.pages.map((p, i) => {
    const t = el('button', { class: 'thumb', draggable: true, 'aria-label': `Pagina ${i + 1}` },
      el('div', { style: `aspect-ratio:${p.w}/${p.h}` }, el('img', { alt: '' })), String(i + 1));
    t.dataset.i = i;
    S.views[i].thumb = t;
    nearThumb.observe(t);
    return t;
  }));
  marks();
}
function resize() {
  S.views.forEach((v, i) => {
    v.el.style.width = S.pages[i].w * S.z + 'px';
    v.el.style.height = S.pages[i].h * S.z + 'px';
    near.unobserve(v.el);
    near.observe(v.el);
    fields(i);
    if (S.links[i]) links(i);
    overlay(i);
  });
  $('#zoom').textContent = Math.round(S.z * 75) + '%';
  hidePop();
}
async function paint(i, changed) {
  const v = S.views[i], scale = S.z * devicePixelRatio;
  if (!v) return;
  if (changed) {
    v.scale = 0;
    v.el.style.width = S.pages[i].w * S.z + 'px';
    v.el.style.height = S.pages[i].h * S.z + 'px';
    fields(i);
    thumb(i);
  }
  if (!v.near || v.scale === scale) return;
  v.scale = scale;
  const ver = ++v.ver;
  try {
    const src = await call('render', i, scale);
    if (ver === v.ver && v.near) v.img.src = src;
    if (v === S.views[i]) { words(i); links(i); }
  } catch (e) { if (v === S.views[i]) toast(`Pagina ${i + 1}: ${e.message}`, true); }
}
async function thumb(i) {
  const v = S.views[i], src = await call('render', i, 116 * devicePixelRatio / S.pages[i].w).catch(() => null);
  if (src && v === S.views[i]) {
    v.thumb.querySelector('img').src = src;
    v.thumb.firstChild.style.aspectRatio = `${S.pages[i].w}/${S.pages[i].h}`;
  }
}
/** Dati di pagina letti una volta sola. La risposta finisce nella memoria di quando e' stata
    chiesta: se nel frattempo il documento cambia, quella memoria e' gia' stata buttata. */
async function cached(name, i) {
  const c = S[name];
  return c[i] || (c[i] = await call(name, i));
}
const words = i => cached('words', i);

const at = (node, r) => {
  const z = S.z;
  node.style.left = r[0] * z + 'px'; node.style.top = r[1] * z + 'px';
  node.style.width = (r[2] - r[0]) * z + 'px'; node.style.height = (r[3] - r[1]) * z + 'px';
  return node;
};
// ----------------------------------------------------------- link e segnalibri
async function links(i) {
  const v = S.views[i], list = await cached('links', i);
  if (v !== S.views[i]) return;
  v.links.replaceChildren(...list.map(l => at(el('div', { class: 'link', role: 'link', tabindex: 0, title: l.uri || `Vai a pagina ${l.page + 1}`,
    onkeydown: e => { if (e.key === 'Enter') follow(l); } }), l.rect)));
}
async function follow(l) {
  if (l.uri) {  // il testo di un link puo' ingannare: si mostra l'indirizzo vero
    if (await ask('Aprire questo link?', l.uri, 'Apri')) pywebview.api.open_link(l.uri);
  } else if (l.page >= 0) {
    const i = current(), v = $('#viewer');
    S.trail.push([i, (v.scrollTop - S.views[i].el.offsetTop + v.offsetTop + 10) / S.z]);
    goto(l.page, l.y);
    toast('Pagina ' + (l.page + 1), false, 'Torna indietro', back);
  }
}
function back() {
  const p = S.trail.pop();
  if (p) goto(...p);
}
async function outline() {
  const list = await call('outline').catch(() => []), box = $('#outline'), stack = [[0, box]];
  box.replaceChildren();
  list.forEach((b, k) => {
    while (stack.length > 1 && stack.at(-1)[0] >= b.level) stack.pop();
    const go = el('button', { title: b.uri || (b.page >= 0 ? `Pagina ${b.page + 1}` : ''), onclick: e => { e.preventDefault(); follow(b); } }, b.title);
    const kids = list[k + 1] && list[k + 1].level > b.level;
    const node = kids ? el('details', { open: b.open }, el('summary', { tabindex: 0 }, go)) : go;
    stack.at(-1)[1].append(node);
    if (kids) stack.push([b.level, node]);
  });
  if (!list.length) box.append(el('p', { class: 'hint' }, 'Questo PDF non ha segnalibri.'));
}
function leftView(toc) {
  $('#left').classList.toggle('toc', toc);
  $('#voutline').setAttribute('aria-pressed', toc);
  $('#vpages').setAttribute('aria-pressed', !toc);
}

// --------------------------------------------------------------------- stampa
async function print_() {
  await flush();
  let notes = false;
  if (S.pages.some(p => p.annots.some(a => a.n))) {
    const r = await form({ title: 'Stampa', ok: 'Continua', fields: [{ name: 'what', label: 'Cosa stampare',
      options: [['notes', 'Documento con le note nel margine'], ['plain', 'Solo il documento, con le evidenziazioni']] }] });
    if (!r) return;
    notes = r.what === 'notes';
  }
  await guard(async () => {
    busy('Preparo la stampa…');
    const blob = await (await fetch('data:application/pdf;base64,' + await call('print_data', notes))).blob();
    $('#printer')?.remove();
    URL.revokeObjectURL(S.printing);
    const f = el('iframe', { id: 'printer', title: 'Stampa' });
    const ready = new Promise(r => { f.onload = r; });
    f.src = S.printing = URL.createObjectURL(blob);
    document.body.append(f);
    await ready;
    f.contentWindow.print();
  });
}

function overlay(i) {
  const v = S.views[i], p = S.pages[i];
  if (!v) return;
  const out = [];
  S.hits.forEach((h, k) => { if (h.page === i) out.push(at(el('div', { class: 'hit' + (k === S.hit ? ' now' : '') }), h.rect)); });
  if (S.text && S.text.page === i) for (const r of S.text.rects) out.push(at(el('div', { class: 'sel' }), r));
  for (const a of p.annots) {
    if (!a.n) continue;
    const q = (a.quads || [a.rect])[0];
    out.push(el('div', { class: 'badge', style: `left:${q[2] * S.z}px;top:${q[1] * S.z}px` }, String(a.n)));
  }
  const a = S.sel && S.sel.page === i && annot(S.sel);
  if (a) {
    const r = S.sel.rect || a.rect;
    out.push(at(el('div', { class: 'box' }), r));
    if (!MARKS.includes(a.type)) {
      [[0, 1, 'nwse'], [2, 1, 'nesw'], [0, 3, 'nesw'], [2, 3, 'nwse']].forEach(([x, y, c]) => {
        const h = el('div', { class: 'handle', style: `left:${r[x] * S.z}px;top:${r[y] * S.z}px;cursor:${c}-resize` });
        h.dataset.x = x; h.dataset.y = y;
        out.push(h);
      });
    }
  }
  v.over.replaceChildren(...out);
}

// --------------------------------------------------------------------- moduli
function fields(i) {
  const v = S.views[i], list = S.pages[i].widgets.filter(w => !w.readonly && !['Signature', 'Button', 'PushButton', 'Unknown'].includes(w.type));
  const key = list.map(w => w.xref).join();
  if (v.key !== key) {  // stessi campi: si aggiornano sul posto, senza perdere il cursore
    v.key = key;
    v.fields.replaceChildren(...list.map(w => {
      const send = value => edit('set_widget', i, w.xref, value);
      const props = { class: 'field', title: w.name, 'aria-label': w.name };
      if (w.type === 'CheckBox' || w.type === 'RadioButton') {
        return el('button', { ...props, onclick: () => {
          const now = S.pages[i].widgets.find(x => x.xref === w.xref);
          send(w.type === 'RadioButton' ? true : !now || !now.value || now.value === 'Off');
        } });
      }
      const e = w.options.length ? el('select', props, el('option', { value: '' }), ...w.options.map(o => el('option', { value: o }, o)))
        : el(w.multiline ? 'textarea' : 'input', props);
      e.onchange = () => send(e.value);
      return e;
    }));
  }
  list.forEach((w, k) => {
    const e = v.fields.children[k];
    at(e, w.rect);
    if (e.tagName === 'BUTTON') return;
    e.style.fontSize = Math.min(14, (w.rect[3] - w.rect[1]) * .7) * S.z + 'px';
    if (e !== document.activeElement) e.value = w.value || '';
  });
}

// ------------------------------------------------------------- pannello note
const cards = new Map();
const listed = a => MARKS.includes(a.type) || a.area || a.type === 'Text' || a.note.trim();
function panel(force) {
  const want = [];
  S.pages.forEach((p, i) => p.annots
    .filter(a => listed(a) || (force && a.xref === force.xref && i === force.page) || (document.activeElement && document.activeElement.dataset.key === i + ':' + a.xref))
    .sort((a, b) => a.rect[1] - b.rect[1]).forEach(a => want.push([i, a])));
  const keys = new Set(want.map(([i, a]) => `${i}:${a.xref}`));
  for (const [k, c] of cards) if (!keys.has(k)) { c.dead = true; c.remove(); cards.delete(k); }
  let prev = null;
  for (const [i, a] of want) {
    const k = `${i}:${a.xref}`;
    let c = cards.get(k);
    if (!c) cards.set(k, c = card(i, a.xref, k));
    c.style.setProperty('--c', a.color);
    c.querySelector('b').textContent = a.n || '';
    c.querySelector('small').textContent = 'Pagina ' + (i + 1);
    c.querySelector('q').textContent = a.quote || (a.area ? 'Area evidenziata' : 'Elemento');
    const t = c.querySelector('textarea');
    if (t !== document.activeElement) t.value = a.note;
    c.classList.toggle('on', !!S.sel && S.sel.page === i && S.sel.xref === a.xref);
    // si sposta solo se serve: muovere un nodo toglie il fuoco al campo
    if ((prev ? prev.nextSibling : $('#notes').firstChild) !== c) prev ? prev.after(c) : $('#notes').prepend(c);
    prev = c;
  }
  $('#notes').querySelector('.hint')?.remove();
  if (!want.length) $('#notes').append(el('p', { class: 'hint' }, 'Seleziona del testo nel PDF e scegli «Nota»: la trovi qui, collegata al punto evidenziato.'));
  const n = want.filter(([, a]) => a.n).length;
  $('#ncount').textContent = n || '';
}
function card(i, xref, key) {
  const c = el('article', { class: 'card' },
    el('header', {}, el('b'), el('small'), el('button', { class: 'icon', title: 'Elimina', 'aria-label': 'Elimina', onclick: () => { c.dead = true; remove({ page: i, xref }); } }, icon(0xE74D))),
    el('q', { onclick: () => { select({ page: i, xref }); show(i, annot({ page: i, xref }).rect); } }),
    el('textarea', { rows: 1, placeholder: 'Scrivi una nota…', 'aria-label': 'Nota' }));
  const t = c.querySelector('textarea');
  t.dataset.key = key;
  let touched = false;
  t.oninput = () => { if (!touched) { touched = true; call('touch'); } };
  t.onfocus = () => { if (!S.sel || S.sel.xref !== xref || S.sel.page !== i) { select({ page: i, xref }); show(i, annot({ page: i, xref }).rect); } };
  t.onchange = () => { touched = false; if (!c.dead) edit('set_note', i, xref, t.value); };
  t.onkeydown = e => { if (e.key === 'Escape' || (e.key === 'Enter' && e.ctrlKey)) { e.stopPropagation(); t.blur(); } };
  return c;
}
function note(sel) {
  document.body.classList.remove('noright');
  select(sel);
  panel(sel);
  hidePop();
  const c = cards.get(`${sel.page}:${sel.xref}`);
  c.scrollIntoView({ block: 'nearest' });
  c.querySelector('textarea').focus();
}

// ----------------------------------------------------------------- selezione
function select(s) {
  const old = S.sel;
  S.sel = s;
  if (old) overlay(old.page);
  if (s) overlay(s.page);
  for (const [k, c] of cards) c.classList.toggle('on', !!s && k === `${s.page}:${s.xref}`);
  options();
  if (!s) hidePop();
}
function clearText() {
  if (!S.text) return;
  const i = S.text.page;
  S.text = null;
  overlay(i);
  hidePop();
}
const remove = s => { select(null); return edit('delete_annot', s.page, s.xref); };
function show(i, r) {
  const v = $('#viewer'), y = S.views[i].el.offsetTop - v.offsetTop + r[1] * S.z;
  if (y < v.scrollTop + 40 || y > v.scrollTop + v.clientHeight - 80) v.scrollTo({ top: y - v.clientHeight / 3 });
}
function hidePop() { $('#pop').hidden = true; }
function pop(i, r, ...kids) {
  const p = $('#pop'), b = S.views[i].el.getBoundingClientRect();
  p.replaceChildren(...kids.filter(Boolean));
  p.hidden = false;
  const x = b.left + (r[0] + r[2]) / 2 * S.z - p.offsetWidth / 2, above = b.top + r[1] * S.z - p.offsetHeight - 12;
  p.style.left = Math.max(8, Math.min(innerWidth - p.offsetWidth - 8, x)) + 'px';
  p.style.top = Math.max(100, Math.min(innerHeight - p.offsetHeight - 8, above > 100 ? above : b.top + r[3] * S.z + 14)) + 'px';
}
const dot = (c, on, run) => el('button', { class: 'dot', style: `--c:${c}`, title: 'Colore', 'aria-label': 'Colore ' + c, 'aria-pressed': on, onclick: run });

async function markup(kind, color) {
  const t = S.text;
  clearText();
  const st = await edit('add_markup', t.page, kind, t.rects, color);
  return st && { page: t.page, xref: st.sel };
}
function popText() {
  const t = S.text, last = t.rects[0];
  pop(t.page, last,
    ...INKS.mark.map(c => dot(c, false, () => { S.color.mark = c; markup('Highlight', c); })),
    el('button', { onclick: async () => { const s = await markup('Highlight', S.color.mark); if (s) note(s); } }, icon(0xE90A), 'Nota'),
    el('button', { title: 'Sottolinea', 'aria-label': 'Sottolinea', onclick: () => markup('Underline', '#1a7f37') }, icon(0xE8DC)),
    el('button', { title: 'Barra', 'aria-label': 'Barra', onclick: () => markup('StrikeOut', '#d1242f') }, icon(0xEDE0)),
    el('button', { title: 'Copia (Ctrl+C)', 'aria-label': 'Copia', onclick: copy }, icon(0xE8C8)));
}
function popAnnot() {
  const a = annot(S.sel), s = S.sel;
  if (!a) return;
  const kind = MARKS.includes(a.type) || a.area ? 'mark' : 'pen';
  pop(s.page, a.rect,
    ...(a.type === 'Stamp' ? [] : INKS[kind].map(c => dot(c, c === a.color, () => recolor(c)))),
    a.type === 'FreeText' ? el('button', { onclick: () => type(s.page, a.rect, a) }, icon(0xE70F), 'Modifica')
      : a.type === 'Stamp' ? null : el('button', { onclick: () => note(s) }, icon(0xE90A), 'Nota'),
    el('button', { title: 'Elimina (Canc)', onclick: () => remove(s) }, icon(0xE74D), 'Elimina'));
}
async function recolor(c) {
  const s = S.sel, a = annot(s);
  const st = a.type === 'FreeText' ? await edit('set_text', s.page, s.xref, a.rect, a.text, a.size, c, a.font) : await edit('set_color', s.page, s.xref, c);
  if (st) { select({ page: s.page, xref: st.sel }); popAnnot(); }
}
async function copy() {
  if (!S.text) return;
  await navigator.clipboard.writeText(S.text.string);
  toast('Testo copiato.');
}

// ------------------------------------------------------ mouse e penna sulle pagine
const point = (e, i) => { const b = S.views[i].el.getBoundingClientRect(); return [(e.clientX - b.left) / S.z, (e.clientY - b.top) / S.z]; };
const inside = (p, r, m = 0) => p[0] >= r[0] - m && p[0] <= r[2] + m && p[1] >= r[1] - m && p[1] <= r[3] + m;
const hitAnnot = (i, p) => [...S.pages[i].annots].reverse().find(a => a.quads ? a.quads.some(q => inside(p, q)) : inside(p, a.rect, 3));
function wordAt(ws, p) {
  let best = -1, dist = Infinity;
  ws.forEach((w, k) => {
    const d = Math.max(w[0] - p[0], p[0] - w[2], 0) + 4 * Math.max(w[1] - p[1], p[1] - w[3], 0);
    if (d < dist) { dist = d; best = k; }
  });
  return best;
}
// ponytail: selezione a parole intere, non a singole lettere; passare a rawdict se serve
function textRange(i, ws, a, b) {
  if (a > b) [a, b] = [b, a];
  const lines = new Map();
  for (const w of ws.slice(a, b + 1)) {
    const k = w[5] + ':' + w[6], r = lines.get(k);
    if (r) { r.rect = [Math.min(r.rect[0], w[0]), Math.min(r.rect[1], w[1]), Math.max(r.rect[2], w[2]), Math.max(r.rect[3], w[3])]; r.t += ' ' + w[4]; }
    else lines.set(k, { rect: w.slice(0, 4), t: w[4] });
  }
  const all = [...lines.values()];
  return { page: i, rects: all.map(l => l.rect), string: all.map(l => l.t).join('\n') };
}

function svg(i, kind, pts) {
  const ns = 'http://www.w3.org/2000/svg', s = document.createElementNS(ns, 'svg'), z = S.z;
  s.setAttribute('class', 'draft');
  const color = kind === 'redact' ? '#000' : kind === 'Area' ? S.color.mark : S.color.pen;
  const [a, b] = [pts[0], pts[pts.length - 1]];
  const shape = kind === 'Ink' ? ['polyline', { points: pts.map(p => p.map(c => c * z).join()).join(' ') }]
    : kind === 'Line' || kind === 'Arrow' ? ['line', { x1: a[0] * z, y1: a[1] * z, x2: b[0] * z, y2: b[1] * z }]
      : kind === 'Circle' ? ['ellipse', { cx: (a[0] + b[0]) / 2 * z, cy: (a[1] + b[1]) / 2 * z, rx: Math.abs(a[0] - b[0]) / 2 * z, ry: Math.abs(a[1] - b[1]) / 2 * z }]
        : ['rect', { x: Math.min(a[0], b[0]) * z, y: Math.min(a[1], b[1]) * z, width: Math.abs(a[0] - b[0]) * z, height: Math.abs(a[1] - b[1]) * z }];
  const n = document.createElementNS(ns, shape[0]), solid = kind === 'Area' || kind === 'redact';
  for (const [k, v] of Object.entries({ ...shape[1], fill: solid ? color : 'none', 'fill-opacity': .4, stroke: color, 'stroke-width': solid ? 1 : S.width * z, 'stroke-linecap': 'round', 'stroke-linejoin': 'round' })) n.setAttribute(k, v);
  s.append(n);
  return s;
}

function wire(page, i) {
  let g = null;  // gesto in corso
  page.onpointerdown = async e => {
    if (e.button || e.target.closest('.typing')) return;
    if (e.target.closest('.field')) {  // si compila il campo, a meno che sopra ci sia una firma o un'immagine
      const a = hitAnnot(i, point(e, i));
      if (!a || a.quads) return;
      e.preventDefault();  // il campo non prende il cursore: si sposta cio' che sta sopra
    }
    if (document.activeElement && document.activeElement !== document.body) document.activeElement.blur();
    const p = point(e, i), tool = S.tool;
    clearText();
    hidePop();
    if (tool === 'text') { e.preventDefault(); return type(i, [p[0], p[1] - S.size * .7]); }
    if (tool === 'edit') { e.preventDefault(); return correct(i, p); }
    if (tool === 'place') return put(i, p);
    page.setPointerCapture(e.pointerId);
    if (e.target.classList.contains('handle')) {
      g = { kind: 'resize', x: +e.target.dataset.x, y: +e.target.dataset.y, rect: annot(S.sel).rect, p };
      return;
    }
    if (tool === 'select') {
      const a = hitAnnot(i, p);
      if (a && !a.quads) { select({ page: i, xref: a.xref }); g = { kind: 'move', rect: a.rect, p }; return; }
    }
    if (tool === 'select' || tool === 'Highlight') {
      g = { kind: 'text', p };
      const mine = g, ws = await words(i).catch(() => []);
      mine.ws = ws;
      mine.from = wordAt(ws, p);
      return;
    }
    g = { kind: 'draw', tool, pts: [p] };
  };
  page.onpointermove = e => {
    if (S.tool === 'place') return ghost(i, point(e, i));
    if (!g) return;
    const p = point(e, i), w = S.pages[i].w, h = S.pages[i].h;
    if (Math.hypot(p[0] - (g.p || g.pts[0])[0], p[1] - (g.p || g.pts[0])[1]) * S.z > 3) g.moved = true;
    if (!g.moved) return;
    if (g.kind === 'text') {
      if (g.ws && g.from >= 0) { S.text = textRange(i, g.ws, g.from, wordAt(g.ws, p)); overlay(i); }
    } else if (g.kind === 'move') {
      const [x0, y0, x1, y1] = g.rect;
      const dx = Math.max(-x0, Math.min(w - x1, p[0] - g.p[0])), dy = Math.max(-y0, Math.min(h - y1, p[1] - g.p[1]));
      S.sel.rect = [x0 + dx, y0 + dy, x1 + dx, y1 + dy];
      overlay(i);
    } else if (g.kind === 'resize') {
      const r = [...g.rect], fx = r[2 - g.x], fy = r[4 - g.y];  // angolo opposto: resta fermo
      let x = Math.max(0, Math.min(w, p[0])), y = Math.max(0, Math.min(h, p[1]));
      if (annot(S.sel).type === 'Stamp') {  // firme e immagini mantengono le proporzioni
        const k = Math.min(Math.max(Math.abs(x - fx) / (r[2] - r[0]), Math.abs(y - fy) / (r[3] - r[1])),
          (g.x ? w - fx : fx) / (r[2] - r[0]), (g.y === 3 ? h - fy : fy) / (r[3] - r[1]));
        x = fx + (g.x ? 1 : -1) * k * (r[2] - r[0]);
        y = fy + (g.y === 3 ? 1 : -1) * k * (r[3] - r[1]);
      }
      const n = [Math.min(x, fx), Math.min(y, fy), Math.max(x, fx), Math.max(y, fy)];
      if (n[2] - n[0] > 5 && n[3] - n[1] > 5) { S.sel.rect = n; overlay(i); }
    } else {
      const c = [Math.max(0, Math.min(w, p[0])), Math.max(0, Math.min(h, p[1]))];
      if (g.tool === 'Ink') g.pts.push(c); else g.pts[1] = c;
      S.views[i].over.querySelector('.draft')?.remove();
      S.views[i].over.append(svg(i, g.tool, g.pts));
    }
  };
  page.onpointerup = async e => {
    const d = g;
    g = null;
    if (!d) return;
    if (d.kind === 'text') {
      if (S.text) {
        if (S.tool === 'Highlight') markup('Highlight', S.color.mark); else popText();
      } else if (!d.moved) {
        const a = hitAnnot(i, d.p), l = !a && S.tool === 'select' && (S.links[i] || []).find(x => inside(d.p, x.rect));
        if (l) return follow(l);
        select(a ? { page: i, xref: a.xref } : null);
        if (a) { popAnnot(); cards.get(`${i}:${a.xref}`)?.scrollIntoView({ block: 'nearest' }); }
      } else if (d.ws && !d.ws.length) {
        toast('Questa pagina è un’immagine: usa «Area», oppure riconosci il testo.', false, 'Riconosci testo', () => run('ocr'));
      }
    } else if (d.kind === 'move' || d.kind === 'resize') {
      if (S.sel.rect) {
        const st = await edit('move_annot', i, S.sel.xref, S.sel.rect);
        select(st ? { page: i, xref: st.sel } : null);
      }
      popAnnot();
    } else if (d.moved) {
      const [a, b] = [d.pts[0], d.pts[d.pts.length - 1]];
      if (d.tool === 'redact') {
        await edit('redact', i, [[Math.min(a[0], b[0]), Math.min(a[1], b[1]), Math.max(a[0], b[0]), Math.max(a[1], b[1])]]);
        overlay(i);
        return;
      }
      if (['Square', 'Circle', 'Area'].includes(d.tool) && (Math.abs(a[0] - b[0]) < 3 || Math.abs(a[1] - b[1]) < 3)) return overlay(i);
      const st = await edit('add_shape', i, d.tool, d.tool === 'Ink' ? [d.pts] : d.pts, d.tool === 'Area' ? S.color.mark : S.color.pen, S.width);
      if (!st) return overlay(i);
      if (d.tool === 'Ink') return;
      setTool('select');
      if (d.tool === 'Area') note({ page: i, xref: st.sel });
      else { select({ page: i, xref: st.sel }); popAnnot(); }
    } else overlay(i);
  };
  page.onpointercancel = () => { g = null; if (S.sel) delete S.sel.rect; overlay(i); };
  page.ondblclick = async e => {
    if (S.tool !== 'select') return;
    const p = point(e, i), a = hitAnnot(i, p);
    if (a && a.type === 'FreeText') return type(i, a.rect, a);
    if (a && !a.quads) return;
    const ws = await words(i), k = ws.findIndex(w => inside(p, w));
    if (k >= 0) { select(null); S.text = textRange(i, ws, k, k); overlay(i); popText(); }
  };
}

/** Casella per scrivere sulla pagina; `old` e' un testo gia' aggiunto da modificare. */
function type(i, r, old) {
  const font = old ? old.font : S.font, size = old ? old.size : S.size, color = old ? old.color : S.color.text;
  const t = el('textarea', { class: 'typing', rows: 1, value: old ? old.text : '', 'aria-label': 'Testo', spellcheck: false,
    style: `left:${r[0] * S.z}px;top:${r[1] * S.z}px;max-width:${(S.pages[i].w - r[0] - 4) * S.z}px;font:${size * S.z}px ${FACES[font]};color:${color}` });
  hidePop();
  let quit = false;
  t.onkeydown = e => { e.stopPropagation(); if (e.key === 'Escape') { quit = true; t.blur(); } if (e.key === 'Enter' && e.ctrlKey) t.blur(); };
  t.onblur = async () => {
    const w = t.offsetWidth / S.z, h = t.offsetHeight / S.z, text = t.value;
    t.remove();
    if (quit || (!old && !text.trim()) || (old && text === old.text)) return;
    const st = await edit('set_text', i, old ? old.xref : null, [r[0], r[1], Math.min(S.pages[i].w, r[0] + w * 1.04 + 4), r[1] + h + size * .3], text, size, color, font);
    if (!old) setTool('select');
    if (st && st.sel) { select({ page: i, xref: st.sel }); popAnnot(); }
  };
  S.views[i].el.append(t);
  t.focus();
}
/** Corregge un testo che fa gia' parte del PDF. */
async function correct(i, p) {
  let run;
  try { run = await call('text_at', i, ...p); } catch (e) { return toast(e.message, true); }
  if (!run) return toast('Qui non c’è testo modificabile. Se è una scansione, coprilo con «Oscura» e riscrivilo con «Testo».');
  const r = run.rect;
  const t = el('input', { class: 'typing', value: run.text, 'aria-label': 'Correggi il testo', spellcheck: false,
    style: `left:${r[0] * S.z}px;top:${r[1] * S.z}px;height:${(r[3] - r[1]) * S.z}px;background:#fff;color:${run.color};font:${run.flags & 2 ? 'italic ' : ''}${run.flags & 16 ? 'bold ' : ''}${run.size * S.z}px ${run.flags & 8 ? FACES.Cour : run.flags & 4 ? FACES.Tiro : FACES.Helv}` });
  let quit = false;
  t.onkeydown = e => { e.stopPropagation(); if (e.key === 'Escape') { quit = true; t.blur(); } if (e.key === 'Enter') t.blur(); };
  t.onblur = () => { const text = t.value; t.remove(); if (!quit && text !== run.text) edit('replace_text', i, run, text); };
  S.views[i].el.append(t);
  t.focus();
}

// ---------------------------------------------------------- immagini e firma
function ghost(i, p) {
  const { url, w, h } = S.place;
  document.querySelectorAll('.ghost').forEach(g => g.remove());
  S.views[i].over.append(at(el('img', { class: 'ghost', src: url, alt: '' }), [p[0] - w / 2, p[1] - h / 2, p[0] + w / 2, p[1] + h / 2]));
}
async function put(i, p) {
  const { url, w, h } = S.place, pg = S.pages[i];
  const x = Math.max(0, Math.min(pg.w - w, p[0] - w / 2)), y = Math.max(0, Math.min(pg.h - h, p[1] - h / 2));
  setTool('select');
  overlay(i);
  const st = await edit('add_image', i, [x, y, x + w, y + h], url);
  if (st) { select({ page: i, xref: st.sel }); popAnnot(); }
}
async function place(url, width) {
  const im = new Image();
  im.src = url;
  try { await im.decode(); } catch { return toast('Immagine non valida.', true); }
  const p = S.pages[current()], w = Math.min(width || im.naturalWidth * .75, p.w * .6, p.h * .6 * im.naturalWidth / im.naturalHeight);
  setTool('place');
  S.place = { url, w, h: w * im.naturalHeight / im.naturalWidth };
  toast('Fai clic sulla pagina nel punto in cui vuoi metterla. Esc per annullare.');
}
const chooseImage = () => new Promise(resolve => {
  const f = el('input', { type: 'file', accept: 'image/*' });
  f.onchange = () => { const r = new FileReader(); r.onload = () => resolve(r.result); if (f.files[0]) r.readAsDataURL(f.files[0]); };
  f.click();
});
const lum = (px, k) => .3 * px[k] + .59 * px[k + 1] + .11 * px[k + 2];
/** Luminosità del foglio punto per punto: il più chiaro di ogni riquadro, poi sfumato.
 *  Così ombre, pieghe e luce non uniforme di una foto restano «foglio». */
function paperLight(px, w, h) {
  const B = 32, bw = Math.ceil(w / B), bh = Math.ceil(h / B), m = new Uint8ClampedArray(bw * bh * 4);
  for (let k = 0; k < px.length; k += 4) {
    const i = k / 4, j = ((i / w / B | 0) * bw + (i % w / B | 0)) * 4, v = lum(px, k);
    if (v > m[j]) m[j] = v;
  }
  const s = el('canvas', { width: bw, height: bh }), g = el('canvas', { width: w, height: h }), gx = g.getContext('2d');
  s.getContext('2d').putImageData(new ImageData(m.map((v, k) => k % 4 === 3 ? 255 : m[k - k % 4]), bw, bh), 0, 0);
  gx.drawImage(s, 0, 0, w, h);
  return gx.getImageData(0, 0, w, h).data;
}
/** Ritaglia i bordi vuoti; con `paper` rende trasparente il foglio fotografato o scansionato. */
function trim(canvas, paper) {
  const c = canvas.getContext('2d'), { width: w, height: h } = canvas, d = c.getImageData(0, 0, w, h), px = d.data;
  const bg = paper && paperLight(px, w, h);
  let x0 = w, y0 = h, x1 = -1, y1 = -1;
  for (let k = 0; k < px.length; k += 4) {
    if (paper) {  // inchiostro = molto più scuro del foglio lì intorno; il testo in trasparenza dal retro no
      const r = lum(px, k) / Math.max(bg[k], 40);
      px[k + 3] = Math.min(px[k + 3], Math.max(0, Math.min(255, (.72 - r) * 1000)));
      for (let q = 0; q < 3; q++) px[k + q] = Math.min(255, px[k + q] * 255 / Math.max(bg[k], 40)) * .6;  // inchiostro pieno, non grigio
    }
    if (px[k + 3] > 20) { const x = k / 4 % w, y = k / 4 / w | 0; x0 = Math.min(x0, x); x1 = Math.max(x1, x); y0 = Math.min(y0, y); y1 = Math.max(y1, y); }
  }
  if (x1 < x0) return null;
  c.putImageData(d, 0, 0);
  const o = el('canvas', { width: x1 - x0 + 9, height: y1 - y0 + 9 });
  o.getContext('2d').drawImage(canvas, 4 - x0, 4 - y0);
  return o.toDataURL('image/png');
}
/* La larghezza voluta sulla pagina viaggia dentro il PNG, nel campo standard della risoluzione (pHYs):
   così resta con la firma salvata, ed è lo stesso modo dell'app del telefono. */
const PT_M = 72 / .0254;  // punti in un metro
const pngBytes = url => Uint8Array.from(atob(url.split(',')[1]), c => c.charCodeAt(0));
function* pngChunks(b) {
  const d = new DataView(b.buffer);
  for (let i = 8; i + 8 <= b.length; i += 12 + d.getUint32(i)) yield [i, String.fromCharCode(...b.subarray(i + 4, i + 8)), 12 + d.getUint32(i)];
}
function crc32(b) {
  let c = ~0;
  for (const x of b) { c ^= x; for (let k = 0; k < 8; k++) c = c >>> 1 ^ (0xEDB88320 & -(c & 1)); }
  return ~c >>> 0;
}
function signWidth(url) {  // in punti, se la firma ne porta una
  if (!url.startsWith('data:image/png')) return 0;
  const b = pngBytes(url), d = new DataView(b.buffer);
  for (const [i, type] of pngChunks(b)) if (type === 'pHYs' && b[i + 16] === 1) return d.getUint32(16) / d.getUint32(i + 8) * PT_M;
  return 0;
}
function withWidth(url, pt) {
  const b = pngBytes(url), ppm = Math.round(new DataView(b.buffer).getUint32(16) / pt * PT_M);
  const c = new Uint8Array(21), v = new DataView(c.buffer);
  v.setUint32(0, 9); c.set([0x70, 0x48, 0x59, 0x73], 4); v.setUint32(8, ppm); v.setUint32(12, ppm); c[16] = 1;
  v.setUint32(17, crc32(c.subarray(4, 17)));
  const parts = [b.subarray(0, 33), c];  // dopo la firma del PNG e l'IHDR
  for (const [i, type, n] of pngChunks(b)) if (i >= 33 && type !== 'pHYs') parts.push(b.subarray(i, i + n));
  let s = '';
  for (const p of parts) for (const x of p) s += String.fromCharCode(x);
  return 'data:image/png;base64,' + btoa(s);
}
async function signature() {
  await flush();
  let chosen = null;
  const use = (url, isNew) => {
    if (!url) return toast('La firma è vuota.', true);
    if (isNew) pywebview.api.save_signs(S.signs = [url, ...S.signs].slice(0, 8));
    chosen = url;
    $('#dlg').close();
  };
  const saved = el('div', { class: 'signs' }), area = el('div');
  const list = () => saved.replaceChildren(...S.signs.map((u, k) => el('div', {},
    el('button', { type: 'button', class: 'use', title: 'Usa questa firma', onclick: () => use(u) }, el('img', { src: u, alt: 'Firma salvata' })),
    el('button', { type: 'button', class: 'icon', title: 'Elimina firma', 'aria-label': 'Elimina firma', onclick: () => { S.signs.splice(k, 1); pywebview.api.save_signs(S.signs); list(); } }, icon(0xE711)))));
  list();
  const ink = '#12255c';
  const tabs = {
    Disegna() {
      const c = el('canvas', { id: 'pad', width: 1500, height: 400 }), x = c.getContext('2d');
      Object.assign(x, { lineWidth: 6, lineCap: 'round', lineJoin: 'round', strokeStyle: ink });
      const at = e => { const b = c.getBoundingClientRect(); return [(e.clientX - b.left) * c.width / b.width, (e.clientY - b.top) * c.height / b.height]; };
      let last;
      c.onpointerdown = e => { c.setPointerCapture(e.pointerId); last = at(e); };
      c.onpointermove = e => {
        if (!last) return;
        for (const q of e.getCoalescedEvents?.() || [e]) { const p = at(q); x.beginPath(); x.moveTo(...last); x.lineTo(...p); x.stroke(); last = p; }
      };
      c.onpointerup = c.onpointercancel = () => { last = null; };
      area.replaceChildren(c, el('div', { class: 'actions' }, el('button', { type: 'button', onclick: () => x.clearRect(0, 0, c.width, c.height) }, 'Cancella'),
        el('button', { type: 'button', class: 'primary', onclick: () => use(trim(c), true) }, 'Salva e usa')));
    },
    Digita() {
      const name = el('input', { placeholder: 'Nome e cognome', 'aria-label': 'Nome e cognome', style: 'width:100%' }), faces = el('div', { class: 'faces' });
      name.oninput = () => faces.replaceChildren(...['Segoe Script', 'Ink Free', 'Gabriola', 'Segoe UI Light'].map(f => el('button', { type: 'button', style: `font-family:"${f}"`, onclick: () => {
        const c = el('canvas', { width: 3000, height: 400 }), x = c.getContext('2d');
        Object.assign(x, { font: `140px "${f}"`, fillStyle: ink, textBaseline: 'middle' });
        x.fillText(name.value, 40, 200);
        use(trim(c), true);
      } }, name.value)).slice(0, name.value.trim() ? 4 : 0));
      area.replaceChildren(name, faces);
      name.focus();
    },
    Immagine() {  // come in Adobe: una firma vera, presa da una scansione o da una foto
      const msg = el('p', {}, 'Scegli la scansione (PDF) o la foto di un foglio firmato, poi trascina un rettangolo attorno alla firma: il bianco del foglio viene tolto.');
      const img = el('img', { alt: 'Pagina scansionata', draggable: false }), box = el('div', { class: 'rect', hidden: true });
      const view = el('div', { class: 'crop', hidden: true }, img, box), pager = el('span', { class: 'pager' });
      const prev = el('button', { type: 'button', class: 'icon', title: 'Pagina precedente', 'aria-label': 'Pagina precedente', onclick: () => show(page - 1) }, icon(0xE76B));
      const next = el('button', { type: 'button', class: 'icon', title: 'Pagina successiva', 'aria-label': 'Pagina successiva', onclick: () => show(page + 1) }, icon(0xE76C));
      const ok = el('button', { type: 'button', class: 'primary', disabled: true, onclick: () => {
        const k = img.naturalWidth / img.clientWidth, [x0, y0, x1, y1] = sel.map(v => Math.round(v * k));
        const c = el('canvas', { width: x1 - x0, height: y1 - y0 });
        c.getContext('2d').drawImage(img, x0, y0, x1 - x0, y1 - y0, 0, 0, x1 - x0, y1 - y0);
        const url = trim(c, true);
        url ? adjust(url) : use(url);
      } }, 'Usa la firma selezionata');
      let file = null, page = -1, sel = null;
      async function show(n) {
        const r = await pywebview.api.page_image(file, n);
        if (!r.ok) { msg.textContent = r.error; return; }
        Object.assign(img, { src: r.value.url });
        page = r.value.page;
        pager.textContent = `Pagina ${page + 1} di ${r.value.count}`;
        prev.disabled = page === 0; next.disabled = page === r.value.count - 1;
        view.hidden = false; box.hidden = true; ok.disabled = true; sel = null;
      }
      const at = e => { const b = img.getBoundingClientRect(); return [Math.max(0, Math.min(b.width, e.clientX - b.left)), Math.max(0, Math.min(b.height, e.clientY - b.top))]; };
      let from = null;
      view.onpointerdown = e => { view.setPointerCapture(e.pointerId); from = at(e); };
      view.onpointermove = e => {
        if (!from) return;
        const p = at(e);
        sel = [Math.min(from[0], p[0]), Math.min(from[1], p[1]), Math.max(from[0], p[0]), Math.max(from[1], p[1])];
        Object.assign(box.style, { left: sel[0] + 'px', top: sel[1] + 'px', width: sel[2] - sel[0] + 'px', height: sel[3] - sel[1] + 'px' });
        box.hidden = false;
      };
      view.onpointerup = () => { from = null; ok.disabled = !sel || sel[2] - sel[0] < 8 || sel[3] - sel[1] < 8; };
      area.replaceChildren(msg, el('div', { class: 'actions' }, el('button', { type: 'button', onclick: async () => {
        file = await pick('scan');
        if (file) { msg.textContent = 'Trascina un rettangolo attorno alla firma.'; show(-1); }  // di solito si firma l'ultima pagina
      } }, icon(0xE8E5), 'Scegli file'), prev, pager, next, ok), view);
    },
  };
  async function adjust(src) {  // dopo la foto: girarla, raddrizzarla e scegliere quanto è larga sulla pagina
    const im = new Image();
    im.src = src;
    await im.decode();
    let quarter = 0, url = src;
    const view = el('img', { class: 'adjusted', alt: 'Anteprima della firma' }), tiltL = el('span'), sizeL = el('span');
    const tilt = el('input', { type: 'range', min: -20, max: 20, step: .5, value: 0, 'aria-label': 'Raddrizza' });
    const size = el('input', { type: 'range', min: 2, max: 14, step: .5, value: 5.5, 'aria-label': 'Larghezza sulla pagina' });
    const cm = v => String(v).replace('.', ',');
    const draw = () => {
      const a = (quarter * 90 + +tilt.value) * Math.PI / 180, w = im.naturalWidth, h = im.naturalHeight, cos = Math.abs(Math.cos(a)), sin = Math.abs(Math.sin(a));
      const c = el('canvas', { width: Math.ceil(w * cos + h * sin), height: Math.ceil(w * sin + h * cos) }), x = c.getContext('2d');
      x.translate(c.width / 2, c.height / 2);
      x.rotate(a);
      x.drawImage(im, -w / 2, -h / 2);
      url = trim(c) || src;
      view.src = url;
      view.style.width = `${size.value}cm`;  // a grandezza vera sullo schermo
      tiltL.textContent = `${cm(tilt.value)}°`;
      sizeL.textContent = `${cm(size.value)} cm`;
    };
    tilt.oninput = size.oninput = draw;
    const turn = (k, t, label) => el('button', { type: 'button', title: t, onclick: () => { quarter += k; draw(); } }, label);
    area.replaceChildren(el('p', {}, 'Gira o raddrizza la firma e scegli quanto è larga sulla pagina (poi puoi ancora ridimensionarla con le maniglie).'),
      el('div', { class: 'adjust' }, view),
      el('div', { class: 'actions row' }, el('b', {}, 'Ruota'), turn(-1, 'Ruota a sinistra', '↺ 90°'), turn(1, 'Ruota a destra', '↻ 90°')),
      el('label', { class: 'actions row' }, el('b', {}, 'Raddrizza'), tilt, tiltL),
      el('label', { class: 'actions row' }, el('b', {}, 'Larghezza'), size, sizeL),
      el('div', { class: 'actions' }, el('button', { type: 'button', class: 'primary', onclick: () => use(withWidth(url, size.value / 2.54 * 72), true) }, 'Salva e usa')));
    draw();
  }
  const bar = el('div', { class: 'tabs' }, ...Object.keys(tabs).map(n => el('button', { type: 'button', onclick: () => go(n) }, n)));
  const go = n => { for (const b of bar.children) b.setAttribute('aria-pressed', b.textContent === n); tabs[n](); };
  go('Disegna');
  await form({ title: 'Firma', body: el('div', {}, saved, bar, area), wide: true, hideOk: true });
  if (chosen) place(chosen, signWidth(chosen) || 150);
}

// ----------------------------------------------------------- barra strumenti
function setTool(t) {
  S.tool = t;
  clearText();
  if (t !== 'select') select(null);
  if (t !== 'place') document.querySelectorAll('.ghost').forEach(g => g.remove());
  document.querySelectorAll('[data-tool]').forEach(b => b.setAttribute('aria-pressed', b.dataset.tool === t));
  $('#shape').value = ['Square', 'Circle', 'Line', 'Arrow'].includes(t) ? t : '';
  $('#viewer').dataset.tool = t;
  $('#viewer').dataset.cursor = ['select', 'Highlight', 'text', 'edit'].includes(t) ? 'text' : 'cross';
  options();
}
function options() {
  const t = S.tool, a = annot(S.sel), free = a && a.type === 'FreeText', out = [];
  const colors = (key, list) => out.push(...list.map(c => dot(c, S.color[key] === c, () => { S.color[key] = c; options(); })),
    el('input', { type: 'color', value: S.color[key], title: 'Altro colore', 'aria-label': 'Altro colore', onchange: e => { S.color[key] = e.target.value; options(); } }));
  if (t === 'Highlight' || t === 'Area') colors('mark', INKS.mark);
  if (['Ink', 'Square', 'Circle', 'Line', 'Arrow'].includes(t)) {
    colors('pen', INKS.pen);
    const w = el('select', { 'aria-label': 'Spessore', onchange: e => { S.width = +e.target.value; } }, ...[1, 2, 3, 5, 8].map(n => el('option', { value: n }, n + ' pt')));
    w.value = S.width;
    out.push(w);
  }
  if (t === 'text' || free) {
    if (!free) colors('text', INKS.pen);
    const change = (font, size) => {
      S.font = font; S.size = size;
      if (!free) return;
      const s = S.sel, k = size / a.size, r = a.rect;
      edit('set_text', s.page, s.xref, [r[0], r[1], r[0] + (r[2] - r[0]) * k * (font === a.font ? 1 : 1.25), r[1] + (r[3] - r[1]) * k], a.text, size, a.color, font)
        .then(st => st && select({ page: s.page, xref: st.sel }));
    };
    const size = el('select', { 'aria-label': 'Dimensione' }), now = Math.round(free ? a.size : S.size);
    size.append(...[...new Set([8, 9, 10, 11, 12, 14, 16, 18, 24, 36, 48, 72, now])].sort((x, y) => x - y).map(n => el('option', { value: n }, n + ' pt')));
    size.value = now;
    const font = el('select', { 'aria-label': 'Carattere' }, el('option', { value: 'Helv' }, 'Arial'), el('option', { value: 'Tiro' }, 'Times'), el('option', { value: 'Cour' }, 'Courier'));
    font.value = free ? a.font : S.font;
    size.onchange = font.onchange = () => change(font.value, +size.value);
    out.push(font, size);
  }
  $('#options').replaceChildren(...out);
}

// ------------------------------------------------------------- pagine e zoom
function current() {
  const v = $('#viewer'), mid = v.scrollTop + v.clientHeight / 3;
  let i = S.views.findIndex(x => x.el.offsetTop - v.offsetTop + x.el.offsetHeight > mid);
  return i < 0 ? S.views.length - 1 : i;
}
function marks() {
  const now = current();
  if (document.activeElement !== $('#page')) $('#page').value = now + 1;
  S.views.forEach((v, i) => { v.thumb.classList.toggle('now', i === now); v.thumb.setAttribute('aria-pressed', S.picked.has(i)); });
}
function goto(i, y = 0) {
  const v = $('#viewer');
  i = Math.max(0, Math.min(S.views.length - 1, i));
  v.scrollTop = S.views[i].el.offsetTop - v.offsetTop - 10 + Math.max(0, Math.min(S.pages[i].h, y) * S.z);
}
function zoom(z, y) {
  S.fitted = false;
  const v = $('#viewer');
  z = Math.max(.15, Math.min(6, z));
  y ??= v.clientHeight / 2;
  const i = current(), e = S.views[i]?.el, part = e ? (v.scrollTop + y - (e.offsetTop - v.offsetTop)) / e.offsetHeight : 0;
  S.z = z;
  resize();
  if (e) v.scrollTop = e.offsetTop - v.offsetTop + part * e.offsetHeight - y;
}
function fit() {
  const w = Math.max(...S.pages.map(p => p.w));
  zoom(Math.min(($('#viewer').clientWidth - 44) / w, 2.2));
  S.fitted = true;
}
// pannelli o finestra cambiano larghezza: la pagina resta adattata, se lo era
new ResizeObserver(() => { if (S.fitted && S.pages.length) fit(); }).observe($('#viewer'));
const picked = () => S.picked.size ? [...S.picked].sort((a, b) => a - b) : [current()];

$('#thumbs').onclick = e => {
  const t = e.target.closest('.thumb');
  if (!t) return;
  const i = +t.dataset.i;
  if (e.shiftKey && S.anchor != null) { S.picked.clear(); for (let k = Math.min(i, S.anchor); k <= Math.max(i, S.anchor); k++) S.picked.add(k); }
  else if (e.ctrlKey) { S.picked.has(i) ? S.picked.delete(i) : S.picked.add(i); S.anchor = i; }
  else { S.picked = new Set([i]); S.anchor = i; goto(i); }
  marks();
};
function reorder(pages, before) {
  const rest = S.pages.map((_, i) => i).filter(i => !pages.includes(i));
  let at = rest.findIndex(i => i >= before);
  if (at < 0) at = rest.length;
  const order = [...rest.slice(0, at), ...pages, ...rest.slice(at)];
  if (order.every((v, i) => v === i)) return Promise.resolve();
  S.picked = new Set(pages.map((_, k) => at + k));
  return edit('arrange', order);
}
let dragging = null;
$('#thumbs').ondragstart = e => {
  const i = +e.target.closest('.thumb').dataset.i;
  if (!S.picked.has(i)) { S.picked = new Set([i]); marks(); }
  dragging = picked();
  e.dataTransfer.effectAllowed = 'move';
};
$('#thumbs').ondragover = e => {
  document.querySelectorAll('.thumb.over').forEach(t => t.classList.remove('over'));
  if (dragging) e.target.closest('.thumb')?.classList.add('over');
};
$('#thumbs').ondragend = () => { dragging = null; document.querySelectorAll('.thumb.over').forEach(t => t.classList.remove('over')); };
$('#thumbs').ondrop = e => {
  const t = e.target.closest('.thumb');
  if (dragging) reorder(dragging, t ? +t.dataset.i : S.pages.length);
  dragging = null;
};
$('#thumbs').onkeydown = async e => {  // spostare le pagine anche senza mouse
  const t = e.target.closest('.thumb');
  if (!t || !e.altKey || !['ArrowUp', 'ArrowDown'].includes(e.key)) return;
  e.preventDefault();
  const i = +t.dataset.i, to = e.key === 'ArrowUp' ? i - 1 : i + 2;
  if (to < 0 || to > S.pages.length) return;
  await reorder([i], to);
  S.views[[...S.picked][0]].thumb.focus();
};
$('#prot').onclick = () => edit('rotate', picked(), 90);
$('#pdel').onclick = () => {
  const gone = picked();
  if (gone.length === S.pages.length) return toast('Il PDF deve avere almeno una pagina.', true);
  S.picked.clear();
  edit('arrange', S.pages.map((_, i) => i).filter(i => !gone.includes(i)))
    .then(st => st && toast(gone.length === 1 ? 'Pagina eliminata.' : `${gone.length} pagine eliminate.`, false, 'Annulla', () => edit('undo')));
};
$('#pext').onclick = async () => {
  const pages = picked(), out = await pick('save', `${stem()} p${pages.map(i => i + 1).join('-').slice(0, 40)}.pdf`);
  if (out) guard(async () => done('Pagine estratte.', await call('extract', pages, out)));
};
$('#pins').onclick = async () => { const at = Math.max(...picked()) + 1, files = await pick('files'); if (files) edit('insert_files', files, at); };
$('#pblank').onclick = () => edit('insert_blank', Math.max(...picked()) + 1);

// -------------------------------------------------- strumenti in stile iLovePDF
const TOOLS = {
  merge: { icon: 0xE8F4, name: 'Unisci PDF', desc: 'Più PDF e immagini in un solo file', free: true, run: () => mergeDialog([]) },
  split: { icon: 0xE8C6, name: 'Dividi PDF', desc: 'Un file per ogni intervallo di pagine', run: async () => {
    const r = await form({ title: 'Dividi PDF', ok: 'Scegli la cartella', fields: [
      { name: 'mode', label: 'Come dividere', options: [['ranges', 'Per intervalli'], ['every', 'Ogni N pagine']] },
      { name: 'spec', label: `Intervalli (es. 1-3, 5, 8-) oppure numero di pagine. Il PDF ha ${S.doc.count} pagine.`, value: '1-' }] });
    const dir = r && await pick('folder');
    if (dir) { busy('Divido il PDF…'); const x = await call('split', r.mode, r.spec, dir); done(x.count === 1 ? 'Creato 1 file.' : `Creati ${x.count} file.`, x.folder); }
  } },
  compress: { icon: 0xE73F, name: 'Comprimi PDF', desc: 'Riduce il peso delle immagini', run: async () => {
    const r = await form({ title: 'Comprimi PDF', ok: 'Comprimi', fields: [{ name: 'level', label: 'Compressione', value: 'medium',
      options: [['low', 'Leggera: qualità alta'], ['medium', 'Consigliata'], ['high', 'Forte: file più piccolo']] }] });
    const out = r && await pick('save', stem() + ' compresso.pdf');
    if (!out) return;
    busy('Comprimo…');
    const x = await call('compress', r.level, out), mb = n => (n / 1048576).toLocaleString('it', { maximumFractionDigits: 2 }) + ' MB';
    done(x.after < x.before ? `Da ${mb(x.before)} a ${mb(x.after)}.` : 'Il PDF era già al minimo: copia creata senza guadagno.', x.path);
  } },
  ocr: { icon: 0xE8C1, name: 'Riconosci testo (OCR)', desc: 'Rende selezionabile una scansione', run: ocr },
  docx: { icon: 0xE8A5, name: 'PDF in Word', desc: 'Crea un documento .docx modificabile', run: async () => {
    const out = await pick('docx', stem() + '.docx');
    if (out) { busy('Converto in Word. I PDF lunghi richiedono più tempo…'); done('Documento Word creato.', (await call('to_docx', out)).path); }
  } },
  jpg: { icon: 0xEB9F, name: 'PDF in JPG', desc: 'Un’immagine per ogni pagina', run: async () => {
    const r = await form({ title: 'PDF in JPG', ok: 'Scegli la cartella', fields: [{ name: 'dpi', label: 'Qualità', value: '150', options: [['100', 'Schermo (100 dpi)'], ['150', 'Buona (150 dpi)'], ['300', 'Stampa (300 dpi)']] }] });
    const dir = r && await pick('folder');
    if (dir) { busy('Creo le immagini…'); const x = await call('to_images', dir, r.dpi); done(`Immagini create: ${x.count}.`, x.folder); }
  } },
  office: { icon: 0xE8A5, name: 'Word in PDF', desc: 'Anche Excel e PowerPoint, senza altri programmi', free: true, run: async () => {
    const file = await pick('office');
    if (file && await openFile(file)) toast('Documento convertito. Salva per conservare il PDF.');
  } },
  images: { icon: 0xE8B9, name: 'Immagini in PDF', desc: 'JPG, PNG e altre, una per pagina', free: true, run: async () => {
    const files = await pick('images');
    if (files) await newTab(id => { busy('Creo il PDF…'); return callIn(id, 'images_to_pdf', files); });
  } },
  watermark: { icon: 0xE8D2, name: 'Filigrana', desc: 'Un testo trasparente su ogni pagina', run: async () => {
    const r = await form({ title: 'Filigrana', ok: 'Applica', fields: [{ name: 'text', label: 'Testo', value: 'BOZZA' }, { name: 'color', label: 'Colore', type: 'color', value: '#888888' },
      { name: 'opacity', label: 'Opacità', type: 'range', min: 5, max: 100, value: 25 }, { name: 'size', label: 'Dimensione', type: 'range', min: 20, max: 160, value: 90 },
      { name: 'angle', label: 'Direzione', options: [['45', 'Diagonale'], ['0', 'Orizzontale']] }] });
    if (r) await edit('watermark', r.text, r.color, r.opacity / 100, +r.size, +r.angle);
  } },
  numbers: { icon: 0xE8FD, name: 'Numeri di pagina', desc: 'In alto o in basso, da dove vuoi', run: async () => {
    const r = await form({ title: 'Numeri di pagina', ok: 'Applica', fields: [
      { name: 'pos', label: 'Posizione', options: [['bottom-center', 'In basso al centro'], ['bottom-right', 'In basso a destra'], ['bottom-left', 'In basso a sinistra'], ['top-center', 'In alto al centro'], ['top-right', 'In alto a destra'], ['top-left', 'In alto a sinistra']] },
      { name: 'start', label: 'Primo numero', type: 'number', min: 0, max: 99999, value: 1 },
      { name: 'total', label: 'Mostra anche il totale (3 / 10)', type: 'checkbox' }, { name: 'skip', label: 'Salta la prima pagina', type: 'checkbox' }] });
    if (r) await edit('page_numbers', r.pos, parseInt(r.start) || 0, r.total, r.skip);
  } },
  protect: { icon: 0xE72E, name: 'Proteggi con password', desc: 'Crea una copia cifrata (AES-256)', run: async () => {
    const r = await form({ title: 'Proteggi con password', ok: 'Crea copia', text: 'Senza la password il file non si potrà più aprire: conservala.', fields: [{ name: 'a', label: 'Password', type: 'password' }, { name: 'b', label: 'Ripeti la password', type: 'password' }] });
    if (!r) return;
    if (r.a !== r.b) throw new Error('Le due password non coincidono.');
    if (!r.a) throw new Error('Scrivi una password.');
    const out = await pick('save', stem() + ' protetto.pdf');
    if (out) done('Copia protetta creata.', (await call('protect', out, r.a)).path);
  } },
  unlock: { icon: 0xE785, name: 'Rimuovi password', desc: 'Copia senza password, se la conosci', run: async () => {
    if (!S.doc.locked) throw new Error('Questo PDF non è protetto da password.');
    const out = await pick('save', stem() + ' sbloccato.pdf');
    if (out) done('Copia senza password creata.', (await call('unlock', out)).path);
  } },
};
async function run(id) {
  const t = TOOLS[id];
  if ($('#dlg').open) await new Promise(r => { $('#dlg').addEventListener('close', r, { once: true }); $('#dlg').close(); });
  await flush();
  if (!t.free && !S.doc && !await openFiles()) return;
  guard(t.run);
}
const grid = () => Object.entries(TOOLS).map(([id, t]) => el('button', { type: 'button', onclick: () => run(id) }, icon(t.icon), el('span', {}, el('b', {}, t.name), el('small', {}, t.desc))));

async function ocr() {
  let stop = false, first = true, read = 0, skipped = 0;
  const n = S.pages.length;
  for (let i = 0; i < n && !stop; i++) {
    busy(`Riconosco il testo: pagina ${i + 1} di ${n}`, i / n, () => { stop = true; $('#busytext').textContent = 'Finisco la pagina in corso…'; });
    const r = await call('ocr_page', i, first);
    if (r.skipped) { skipped++; continue; }
    first = false;
    read++;
    apply(r.state);
  }
  toast(!read && !stop ? 'Il testo di questo PDF è già selezionabile.' : `Testo riconosciuto, pagine elaborate: ${read}${skipped ? ` (già a posto: ${skipped})` : ''}. Salva per conservarlo.`);
}
async function mergeDialog(files) {
  const ul = el('ul', { class: 'files' });
  const move = (k, d) => { const [f] = files.splice(k, 1); files.splice(k + d, 0, f); draw(); };
  const b = (k, label, code, off, fn) => el('button', { type: 'button', class: 'icon', title: label, 'aria-label': label, disabled: off, onclick: fn }, icon(code));
  const draw = () => ul.replaceChildren(...files.map((f, k) => el('li', {}, el('span', { title: f }, f.split(/[\\/]/).pop()),
    b(k, 'Su', 0xE70E, k === 0, () => move(k, -1)), b(k, 'Giù', 0xE70D, k === files.length - 1, () => move(k, 1)), b(k, 'Togli', 0xE711, false, () => { files.splice(k, 1); draw(); }))));
  draw();
  const add = el('button', { type: 'button', style: 'border-color:var(--line)', onclick: async () => { files.push(...await pick('files') || []); draw(); } }, icon(0xE710), 'Aggiungi file');
  const r = await form({ title: 'Unisci PDF', text: 'I file vengono uniti in quest’ordine.', ok: 'Unisci', body: el('div', {}, ul, add) });
  if (r && await newTab(id => { busy('Unisco i file…'); return callIn(id, 'merge', files); })) toast('File uniti. Salva per conservare il risultato.');
}
// file trascinati nella finestra, o aperti con doppio clic mentre PDF Sam era gia' aperto
window.dropped = window.opened = files => files.length && openFiles(files);

// -------------------------------------------------------------------- ricerca
let lastQuery = '';
$('#find').onsubmit = async e => {
  e.preventDefault();
  const q = $('#q').value;
  if (q !== lastQuery || !S.hits.length) {
    lastQuery = q;
    S.hits = await guard(() => call('search', q)) || [];
    S.hit = S.hits.findIndex(h => h.page >= current());
    if (S.hit < 0) S.hit = S.hits.length ? 0 : -1;
  } else S.hit = (S.hit + (S.back ? -1 : 1) + S.hits.length) % S.hits.length;
  $('#hits').textContent = S.hits.length ? `${S.hit + 1}/${S.hits.length}` : q.trim() ? '0' : '';
  S.pages.forEach((_, i) => overlay(i));
  if (S.hit >= 0) show(S.hits[S.hit].page, S.hits[S.hit].rect);
};
$('#q').onkeydown = e => { S.back = e.shiftKey; if (e.key === 'Enter') { e.preventDefault(); $('#find').requestSubmit(); } };
$('#q').oninput = () => { if (!$('#q').value) { S.hits = []; S.hit = -1; $('#hits').textContent = ''; S.pages.forEach((_, i) => overlay(i)); } };

// -------------------------------------------------------------------- comandi
$('#open').onclick = $('#open2').onclick = () => openFiles();
$('#save').onclick = () => save();
$('#saveas').onclick = () => save(true);
$('#export').onclick = exportNotes;
$('#print').onclick = print_;
$('#vpages').onclick = () => leftView(false);
$('#voutline').onclick = () => leftView(true);
const travel = async way => { await flush(); select(null); clearText(); edit(way); };
$('#undo').onclick = () => travel('undo');
$('#redo').onclick = () => travel('redo');
$('#zin').onclick = () => zoom(S.z * 1.2);
$('#zout').onclick = () => zoom(S.z / 1.2);
$('#zoom').onclick = fit;
$('#page').onchange = e => { goto((parseInt(e.target.value) || 1) - 1); e.target.blur(); marks(); };
$('#page').onkeydown = e => { if (e.key === 'Enter') e.target.blur(); };
$('#tools').onclick = () => form({ title: 'Strumenti', body: el('div', { class: 'grid' }, ...grid()), wide: true, hideOk: true });
$('#tleft').onclick = () => document.body.classList.toggle('noleft');
$('#tright').onclick = () => document.body.classList.toggle('noright');
$('#toolbar').onclick = e => { const b = e.target.closest('[data-tool]'); if (b) setTool(b.dataset.tool); };
$('#shape').onchange = e => { setTool(e.target.value || 'select'); e.target.blur(); };
$('#image').onclick = async () => { await flush(); place(await chooseImage()); };
$('#sign').onclick = signature;
$('#viewer').addEventListener('scroll', () => { hidePop(); marks(); }, { passive: true });
$('#viewer').addEventListener('wheel', e => {
  if (!e.ctrlKey) return;
  e.preventDefault();
  zoom(S.z * Math.exp(-e.deltaY / 500), e.clientY - $('#viewer').getBoundingClientRect().top);
}, { passive: false });
document.addEventListener('dragover', e => e.preventDefault());
document.addEventListener('drop', e => e.preventDefault());
document.addEventListener('keydown', e => {
  const typing = e.target.closest('input, textarea, select'), k = e.key.toLowerCase();
  if ($('#dlg').open || !$('#busy').hidden) return;
  if (e.ctrlKey) {
    const f = { o: () => openFiles(), w: () => closeTab(S.tab), tab: () => cycle(e.shiftKey ? -1 : 1), s: () => save(e.shiftKey), f: () => { $('#q').focus(); $('#q').select(); }, p: print_, '+': () => zoom(S.z * 1.2), '-': () => zoom(S.z / 1.2), 0: fit,
      ...(typing ? {} : { z: () => travel(e.shiftKey ? 'redo' : 'undo'), y: () => travel('redo'), c: copy }) }[k];
    if (f) { e.preventDefault(); if (S.doc || k === 'o') f(); }
  } else if (!typing && S.doc) {
    if (e.altKey && k === 'arrowleft') { e.preventDefault(); back(); }
    if ((k === 'delete' || k === 'backspace') && S.sel) remove(S.sel);
    if (k === 'escape') { setTool('select'); select(null); }
  }
});

// --------------------------------------------------------------------- avvio
$('#grid').append(...grid());
addEventListener('pywebviewready', async () => {
  const info = await pywebview.api.start_info();
  S.signs = info.signs;
  if (info.recent.length) {
    $('#recent').append('Recenti:', ...info.recent.map(p => el('button', { title: p, onclick: () => openFile(p) }, p.split(/[\\/]/).pop())));
  }
  S.tabs = await pywebview.api.tabs();  // dopo un F5 i documenti sono ancora nel motore
  if (S.tabs.length) await showTab(S.tabs.at(-1).id);
  if (info.files.length) openFiles(info.files);
});
