import { renderFile, settle, kindOf, extOf } from './render.js';

const $ = (s) => document.querySelector(s);
const el = {
  intake: $('#intake'), pick: $('#pick'), picker: $('#picker'), work: $('#work'), list: $('#list'),
  sort: $('#sort'), sub: $('#sub'), add: $('#add'), clear: $('#clear'), print: $('#print'),
  status: $('#status'), preview: $('#preview'), pvTitle: $('#pv-title'), root: $('#print-root'),
  summary: $('#summary'), detail: $('#detail'),
};

const IGNORED = /^(~\$|\.|thumbs\.db$|desktop\.ini$)/i;
const natural = (a, b) => a.localeCompare(b, 'fr', { numeric: true, sensitivity: 'base' });

let uid = 0;
/** groups: un groupe par dossier importé, dans l'ordre d'import. */
let groups = []; // {id, name, entries:[{file,path}], items:[]}
let activeId = null;
let busy = false;
let dragId = null;

/* ---------- Import ---------- */
el.pick.onclick = el.add.onclick = () => el.picker.click();
el.picker.onchange = () => {
  const byFolder = new Map();
  for (const f of el.picker.files) {
    const path = f.webkitRelativePath || f.name;
    const top = path.includes('/') ? path.split('/')[0] : 'Fichiers';
    if (!byFolder.has(top)) byFolder.set(top, []);
    byFolder.get(top).push({ file: f, path });
  }
  byFolder.forEach((entries, name) => addGroup(name, entries));
  el.picker.value = '';
};

const dropZone = document.body;
['dragenter', 'dragover'].forEach((ev) => dropZone.addEventListener(ev, (e) => {
  if (dragId !== null) return;
  e.preventDefault(); el.intake.classList.add('over');
}));
['dragleave', 'drop'].forEach((ev) => dropZone.addEventListener(ev, (e) => { if (dragId === null) { e.preventDefault(); el.intake.classList.remove('over'); } }));
dropZone.addEventListener('drop', async (e) => {
  if (dragId !== null) return;
  const ents = [...(e.dataTransfer.items || [])].map((i) => i.webkitGetAsEntry?.()).filter(Boolean);
  for (const en of ents) {
    const out = [];
    await walk(en, '', out);
    addGroup(en.isDirectory ? en.name : 'Fichiers', out, en.isDirectory);
  }
});

async function walk(entry, prefix, out) {
  const path = prefix + entry.name;
  if (entry.isFile) out.push({ file: await new Promise((res, rej) => entry.file(res, rej)), path });
  else if (entry.isDirectory) {
    const reader = entry.createReader();
    let batch;
    do {
      batch = await new Promise((res, rej) => reader.readEntries(res, rej));
      for (const c of batch) await walk(c, path + '/', out);
    } while (batch.length);
  }
}

function addGroup(name, entries, isFolder = true) {
  const clean = entries.filter(({ file }) => !IGNORED.test(file.name));
  if (!clean.length) return;
  const existing = groups.find((g) => g.name === name);
  if (existing) existing.entries.push(...clean);
  else groups.push({ id: ++uid, name, entries: clean, items: [], isFolder });
  buildItems();
}

function buildItems() {
  const includeSub = el.sub.checked;
  for (const g of groups) {
    const prev = new Map(g.items.map((i) => [i.path, i]));
    const items = g.entries
      .filter(({ path }) => includeSub || path.split('/').length <= 2 || !g.isFolder)
      .map(({ file, path }) => prev.get(path) || {
        id: ++uid, file, path, kind: kindOf(file.name), word: !!kindOf(file.name), enabled: !!kindOf(file.name), state: 'idle', msg: '',
      });
    g.items = items.map((it) => {
      if (!it.word) it.msg = extOf(it.file.name) === 'doc' ? 'Ancien format .doc : enregistre-le en .docx' : 'Ignoré : seuls les fichiers Word (.docx) et PDF sont gérés';
      return it;
    });
    sortGroup(g);
  }
  render();
}

/* Ordre : celui de l'Explorateur (nom, numérotation naturelle) ou la date */
function sortGroup(g) {
  const mode = el.sort.value;
  const cmp = mode === 'date'
    ? (a, b) => a.file.lastModified - b.file.lastModified || natural(a.path, b.path)
    : (a, b) => natural(a.path, b.path);
  g.items.sort(cmp);
}
el.sort.onchange = () => { groups.forEach(sortGroup); render(); };
el.sub.onchange = buildItems;
el.clear.onclick = () => {
  if (busy) return;
  groups = []; activeId = null; setStatus('');
  el.preview.innerHTML = '<p class="muted pad">Sélectionne un fichier pour le voir ici.</p>'; el.pvTitle.textContent = 'Aperçu';
  render();
};

/* ---------- Liste ---------- */
const esc = (s) => String(s).replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
const fmtSize = (n) => (n < 1024 ? n + ' o' : n < 1048576 ? Math.round(n / 1024) + ' Ko' : (n / 1048576).toFixed(1) + ' Mo');
const queue = () => groups.flatMap((g) => g.items).filter((i) => i.enabled && i.word);

function render() {
  const has = groups.length > 0;
  el.intake.hidden = has;
  el.work.hidden = !has;
  el.list.innerHTML = '';
  let n = 0;
  groups.forEach((g, gi) => {
    const head = document.createElement('div');
    head.className = 'group-head';
    const nb = g.items.filter((i) => i.enabled && i.word).length;
    head.innerHTML = `<span class="gname" title="${esc(g.name)}">${esc(g.name)}</span><small>${nb} à imprimer</small>
      <span class="acts"><button data-a="gup" title="Monter le dossier" aria-label="Monter le dossier">▲</button>
      <button data-a="gdown" title="Descendre le dossier" aria-label="Descendre le dossier">▼</button>
      <button data-a="gdel" title="Retirer le dossier" aria-label="Retirer le dossier">✕</button></span>`;
    head.querySelector('[data-a=gup]').onclick = () => moveGroup(gi, -1);
    head.querySelector('[data-a=gdown]').onclick = () => moveGroup(gi, 1);
    head.querySelector('[data-a=gdel]').onclick = () => { if (!busy) { groups.splice(gi, 1); render(); } };
    el.list.appendChild(head);

    g.items.forEach((it) => {
      const row = document.createElement('div');
      row.className = 'row' + (it.id === activeId ? ' active' : '') + (!it.enabled ? ' off' : '');
      row.draggable = !busy && it.word;
      row.dataset.id = it.id;
      const seq = it.enabled && it.word ? ++n : '–';
      const sub = it.path.split('/').slice(1, -1).join(' / ');
      const info = it.state === 'error' ? `<small class="err">${esc(it.msg)}</small>`
        : it.state === 'done' ? '<small class="ok">Envoyé à l\'impression</small>'
        : it.state === 'current' ? '<small class="run">En cours…</small>'
        : it.msg ? `<small class="err">${esc(it.msg)}</small>`
        : `<small>${it.kind === 'pdf' ? 'PDF' : 'Word'} · ${fmtSize(it.file.size)}${sub ? ' · ' + esc(sub) : ''}</small>`;
      row.innerHTML = `<span class="seq${it.state === 'current' ? ' cur' : ''}">${seq}</span>
        <div class="meta"><b title="${esc(it.path)}">${esc(it.file.name)}</b>${info}</div>
        <div class="acts">
          <input type="checkbox" ${it.enabled ? 'checked' : ''} ${it.word ? '' : 'disabled'} aria-label="Inclure ${esc(it.file.name)}" />
          <button data-a="up" title="Monter" aria-label="Monter">▲</button>
          <button data-a="down" title="Descendre" aria-label="Descendre">▼</button>
          <span class="handle" title="Glisser pour réordonner" aria-hidden="true">⠿</span>
        </div>`;
      row.querySelector('input').onchange = (e) => { it.enabled = e.target.checked; render(); };
      row.querySelector('[data-a=up]').onclick = (e) => { e.stopPropagation(); move(g, it, -1); };
      row.querySelector('[data-a=down]').onclick = (e) => { e.stopPropagation(); move(g, it, 1); };
      row.onclick = (e) => { if (e.target.tagName !== 'INPUT' && e.target.tagName !== 'BUTTON') showPreview(it); };
      wireDrag(row, g, it);
      el.list.appendChild(row);
    });
  });
  const total = queue().length;
  const all = groups.reduce((s, g) => s + g.items.length, 0);
  el.summary.textContent = `${total} fichier${total > 1 ? 's' : ''} à imprimer`;
  el.detail.textContent = `${groups.length} dossier${groups.length > 1 ? 's' : ''}, ${all} fichier${all > 1 ? 's' : ''} lu${all > 1 ? 's' : ''}.`;
  el.print.disabled = busy || total === 0;
  el.print.textContent = total ? `Imprimer ${total} fichier${total > 1 ? 's' : ''}` : 'Imprimer';
}

function move(g, it, d) {
  const i = g.items.indexOf(it), j = i + d;
  if (j < 0 || j >= g.items.length) return;
  [g.items[i], g.items[j]] = [g.items[j], g.items[i]];
  render();
}
function moveGroup(i, d) {
  const j = i + d;
  if (busy || j < 0 || j >= groups.length) return;
  [groups[i], groups[j]] = [groups[j], groups[i]];
  render();
}
function wireDrag(row, g, it) {
  row.ondragstart = (e) => { dragId = it.id; row.classList.add('dragging'); e.dataTransfer.effectAllowed = 'move'; e.dataTransfer.setData('text/plain', 'row'); };
  row.ondragend = () => { dragId = null; row.classList.remove('dragging'); document.querySelectorAll('.dropline').forEach((x) => x.classList.remove('dropline')); };
  row.ondragover = (e) => { if (dragId === null) return; e.preventDefault(); row.classList.add('dropline'); };
  row.ondragleave = () => row.classList.remove('dropline');
  row.ondrop = (e) => {
    if (dragId === null) return;
    e.preventDefault(); e.stopPropagation();
    const from = g.items.findIndex((x) => x.id === dragId);
    if (from >= 0) {
      const [m] = g.items.splice(from, 1);
      g.items.splice(g.items.indexOf(it), 0, m);
    }
    dragId = null; render();
  };
}

/* ---------- Aperçu ---------- */
let pvToken = 0;
async function showPreview(it) {
  activeId = it.id;
  document.querySelectorAll('.row').forEach((r) => r.classList.toggle('active', Number(r.dataset.id) === it.id));
  el.pvTitle.textContent = it.file.name;
  if (!it.word) { el.preview.innerHTML = `<p class="muted pad">${esc(it.msg)}</p>`; return; }
  const tok = ++pvToken;
  el.preview.innerHTML = '<p class="muted pad">Chargement…</p>';
  const box = document.createElement('div');
  try {
    const wrap = await renderFile(it.file, box, { scale: 1.3 });
    if (tok !== pvToken) return;
    el.preview.innerHTML = '';
    el.preview.appendChild(box);
    await settle(box);
    const avail = el.preview.clientWidth - 32;
    const w = Math.max(...[...wrap.querySelectorAll('section.docx, .pdf-page')].map((s) => s.offsetWidth), 1);
    if (w > avail) wrap.style.zoom = (avail / w).toFixed(3);
  } catch (err) {
    if (tok === pvToken) el.preview.innerHTML = `<p class="muted pad">Impossible d'afficher ce fichier : ${esc(err.message)}</p>`;
  }
}

/* ---------- Impression ---------- */
const mode = () => document.querySelector('input[name=mode]:checked').value;
el.print.onclick = () => (mode() === 'batch' ? printBatch() : startStep());
function setStatus(html) { el.status.hidden = !html; el.status.innerHTML = html || ''; }
function lock(v) { busy = v; render(); }

function afterPrint() {
  return new Promise((resolve) => {
    let done = false;
    const fin = () => { if (!done) { done = true; window.removeEventListener('afterprint', fin); resolve(); } };
    window.addEventListener('afterprint', fin);
    window.print();
    setTimeout(fin, 1500);
  });
}
async function renderInto(it) {
  const box = document.createElement('div');
  el.root.appendChild(box);
  await renderFile(it.file, box);
  await settle(box);
}
const reset = () => groups.forEach((g) => g.items.forEach((i) => { if (i.word) { i.state = 'idle'; i.msg = ''; } }));

async function printBatch() {
  const q = queue();
  if (!q.length) return;
  lock(true); el.root.innerHTML = ''; reset();
  let ok = 0;
  for (let k = 0; k < q.length; k++) {
    const it = q[k];
    it.state = 'current';
    setStatus(`Préparation ${k + 1} sur ${q.length} : <b>${esc(it.file.name)}</b><div class="bar"><i style="width:${(k / q.length) * 100}%"></i></div>`);
    render();
    try { await renderInto(it); it.state = 'ready'; ok++; }
    catch (err) { it.state = 'error'; it.msg = 'Lecture impossible : ' + err.message; }
  }
  render();
  if (!ok) { setStatus('Aucun fichier n\'a pu être préparé. Vérifie les messages dans la liste.'); el.root.innerHTML = ''; lock(false); return; }
  setStatus(`Ouverture de la fenêtre d'impression pour ${ok} fichier${ok > 1 ? 's' : ''}…`);
  await afterPrint();
  q.forEach((it) => { if (it.state === 'ready') it.state = 'done'; });
  el.root.innerHTML = '';
  const failed = q.filter((i) => i.state === 'error').length;
  setStatus(`${ok} fichier${ok > 1 ? 's' : ''} envoyé${ok > 1 ? 's' : ''} à l'impression${failed ? `, ${failed} en échec (voir la liste)` : ''}.`);
  lock(false);
}

let step = { q: [], idx: 0 };
function startStep() {
  reset();
  step = { q: queue(), idx: 0 };
  if (!step.q.length) return;
  lock(true); stepPrint();
}
async function stepPrint() {
  const it = step.q[step.idx];
  it.state = 'current';
  setStatus(`Fichier ${step.idx + 1} sur ${step.q.length} : <b>${esc(it.file.name)}</b>, préparation…`);
  render(); el.root.innerHTML = '';
  try { await renderInto(it); await afterPrint(); it.state = 'done'; }
  catch (err) { it.state = 'error'; it.msg = 'Lecture impossible : ' + err.message; }
  el.root.innerHTML = '';
  render();
  if (step.idx >= step.q.length - 1) { setStatus('Tous les fichiers ont été traités.'); lock(false); return; }
  const next = step.q[step.idx + 1];
  const pct = ((step.idx + 1) / step.q.length) * 100;
  setStatus(`${step.idx + 1} sur ${step.q.length} traité. Suivant : <b>${esc(next.file.name)}</b>
    <div class="bar"><i style="width:${pct}%"></i></div>
    <div class="btns"><button class="btn solid sm" id="s-next">Imprimer le suivant</button>
    <button class="btn sm" id="s-redo">Réimprimer celui-ci</button><button class="btn ghost sm" id="s-stop">Arrêter</button></div>`);
  $('#s-next').onclick = () => { step.idx++; stepPrint(); };
  $('#s-redo').onclick = () => { it.state = 'idle'; stepPrint(); };
  $('#s-stop').onclick = () => { setStatus('Arrêté. Les fichiers restants n\'ont pas été imprimés.'); lock(false); };
}

render();
