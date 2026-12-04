import { renderFile, kindOf, extOf, settle, fitSheets } from './render.js';

const $ = (s) => document.querySelector(s);
const els = {
  pick: $('#pick'), picker: $('#picker'), sort: $('#sort'), sub: $('#sub'),
  count: $('#count'), drop: $('#drop'), files: $('#files'), printbar: $('#printbar'),
  print: $('#print'), status: $('#status'), preview: $('#preview'), pvTitle: $('#pv-title'),
  printRoot: $('#print-root'), listPanel: document.querySelector('.list-panel'),
};

let uid = 0;
/** @type {{id:number,file:File,path:string,kind:string|null,enabled:boolean,state:string,msg:string,raw:number}[]} */
let items = [];
let activeId = null;
let busy = false;

const IGNORED = /^(~\$|\.ds_store$|thumbs\.db$|desktop\.ini$|\.)/i;
const LEGACY = { doc: 'Ancien format .doc : enregistre-le en .docx' };

/* ---------- Chargement du dossier ---------- */
els.pick.onclick = () => els.picker.click();
els.picker.onchange = () => {
  const list = [...els.picker.files].map((f) => ({ file: f, path: f.webkitRelativePath || f.name }));
  load(list);
  els.picker.value = '';
};

['dragenter', 'dragover'].forEach((ev) =>
  els.listPanel.addEventListener(ev, (e) => { e.preventDefault(); els.listPanel.classList.add('over'); }));
['dragleave', 'drop'].forEach((ev) =>
  els.listPanel.addEventListener(ev, (e) => { e.preventDefault(); els.listPanel.classList.remove('over'); }));
els.listPanel.addEventListener('drop', async (e) => {
  if (dragId !== null) return; // réordonnancement interne
  const entries = [...(e.dataTransfer.items || [])].map((i) => i.webkitGetAsEntry?.()).filter(Boolean);
  if (!entries.length) return;
  const out = [];
  for (const en of entries) await walk(en, '', out);
  load(out);
});

async function walk(entry, prefix, out) {
  const path = prefix + entry.name;
  if (entry.isFile) {
    const file = await new Promise((res, rej) => entry.file(res, rej));
    out.push({ file, path });
  } else if (entry.isDirectory) {
    const reader = entry.createReader();
    let batch;
    do {
      batch = await new Promise((res, rej) => reader.readEntries(res, rej));
      for (const child of batch) await walk(child, path + '/', out);
    } while (batch.length);
  }
}

let loaded = [];
function load(list) {
  loaded = list.filter(({ file }) => !IGNORED.test(file.name));
  rebuild();
}

function rebuild() {
  const includeSub = els.sub.checked;
  const base = loaded.filter(({ path }) => includeSub || path.split('/').length <= 2);
  items = base.map(({ file, path }, i) => {
    const kind = kindOf(file.name);
    const ext = extOf(file.name);
    return {
      id: ++uid, file, path, kind, raw: i,
      enabled: !!kind,
      state: kind ? 'idle' : 'skip',
      msg: kind ? '' : (LEGACY[ext] || 'Seuls les fichiers Word (.docx) sont gérés'),
    };
  });
  applySort();
  activeId = null;
  els.preview.innerHTML = '<p class="muted">Clique sur un fichier pour le voir.</p>';
  els.pvTitle.textContent = 'Aperçu';
  render();
}

function applySort() {
  const mode = els.sort.value;
  if (mode === 'manual') return;
  const cmp = {
    folder: (a, b) => a.raw - b.raw,
    name: (a, b) => a.path.localeCompare(b.path, 'fr', { numeric: true, sensitivity: 'base' }),
    date: (a, b) => a.file.lastModified - b.file.lastModified,
  }[mode];
  items.sort(cmp);
}
els.sort.onchange = () => { applySort(); render(); };
els.sub.onchange = () => { if (loaded.length) rebuild(); };

/* ---------- Liste ---------- */
function fmtSize(n) {
  if (n < 1024) return n + ' o';
  if (n < 1048576) return (n / 1024).toFixed(0) + ' Ko';
  return (n / 1048576).toFixed(1) + ' Mo';
}
const LABEL = { word: 'DOC', excel: 'XLS', ppt: 'PPT' };

function render() {
  const has = items.length > 0;
  els.drop.hidden = has;
  els.files.hidden = !has;
  els.printbar.hidden = !has;
  els.files.innerHTML = '';
  let n = 0;
  items.forEach((it) => {
    const li = document.createElement('li');
    li.className = 'file' + (it.id === activeId ? ' active' : '') + (!it.enabled ? ' off' : '');
    li.draggable = !busy;
    li.dataset.id = it.id;
    const pos = it.enabled ? ++n : '';
    const sub = it.path.includes('/') ? it.path.split('/').slice(1, -1).join('/') : '';
    const stateMsg = it.state === 'error' ? `<small class="err">${esc(it.msg)}</small>`
      : it.state === 'done' ? '<small class="ok">✓ imprimé</small>'
      : it.state === 'current' ? '<small class="cur">en cours…</small>'
      : it.msg ? `<small class="err">${esc(it.msg)}</small>`
      : `<small>${fmtSize(it.file.size)}${sub ? ' · ' + esc(sub) : ''}</small>`;
    li.innerHTML = `
      <span class="num">${pos}</span>
      <span class="badge ${it.kind || 'none'}">${it.kind ? LABEL[it.kind] : extOf(it.file.name).slice(0, 4).toUpperCase() || '?'}</span>
      <div class="fname"><b title="${esc(it.path)}">${esc(it.file.name)}</b>${stateMsg}</div>
      <div class="fbtns">
        <input type="checkbox" ${it.enabled ? 'checked' : ''} ${it.kind ? '' : 'disabled'} title="Inclure dans l'impression" />
        <button data-act="up" title="Monter">▲</button>
        <button data-act="down" title="Descendre">▼</button>
        <span class="handle" title="Glisser pour réordonner">⠿</span>
      </div>`;
    li.querySelector('input').onchange = (e) => { it.enabled = e.target.checked; render(); };
    li.querySelector('[data-act=up]').onclick = (e) => { e.stopPropagation(); move(it.id, -1); };
    li.querySelector('[data-act=down]').onclick = (e) => { e.stopPropagation(); move(it.id, 1); };
    li.onclick = (e) => { if (e.target.tagName !== 'INPUT') showPreview(it); };
    wireDrag(li, it);
    els.files.appendChild(li);
  });
  const total = items.filter((i) => i.enabled).length;
  els.count.textContent = has ? `${total} à imprimer / ${items.length}` : '';
  els.print.disabled = busy || total === 0;
}
const esc = (s) => String(s).replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));

function setManual() {
  if (![...els.sort.options].some((o) => o.value === 'manual')) {
    const o = new Option('Ordre manuel', 'manual');
    els.sort.add(o);
  }
  els.sort.value = 'manual';
}
function move(id, delta) {
  const i = items.findIndex((x) => x.id === id);
  const j = i + delta;
  if (j < 0 || j >= items.length) return;
  [items[i], items[j]] = [items[j], items[i]];
  setManual();
  render();
}

let dragId = null;
function wireDrag(li, it) {
  li.ondragstart = (e) => { dragId = it.id; li.classList.add('dragging'); e.dataTransfer.effectAllowed = 'move'; e.dataTransfer.setData('text/plain', String(it.id)); };
  li.ondragend = () => { dragId = null; li.classList.remove('dragging'); document.querySelectorAll('.dropline').forEach((x) => x.classList.remove('dropline')); };
  li.ondragover = (e) => { if (dragId === null) return; e.preventDefault(); e.stopPropagation(); li.classList.add('dropline'); };
  li.ondragleave = () => li.classList.remove('dropline');
  li.ondrop = (e) => {
    if (dragId === null) return;
    e.preventDefault(); e.stopPropagation();
    const from = items.findIndex((x) => x.id === dragId);
    const [m] = items.splice(from, 1);
    const to = items.findIndex((x) => x.id === it.id);
    items.splice(to, 0, m);
    dragId = null;
    setManual();
    render();
  };
}

/* ---------- Aperçu ---------- */
let pvToken = 0;
async function showPreview(it) {
  activeId = it.id;
  document.querySelectorAll('.file').forEach((li) => li.classList.toggle('active', Number(li.dataset.id) === it.id));
  els.pvTitle.textContent = it.file.name;
  if (!it.kind) { els.preview.innerHTML = `<p class="muted">${esc(it.msg)}</p>`; return; }
  const tok = ++pvToken;
  els.preview.innerHTML = '<p class="muted">Chargement…</p>';
  const box = document.createElement('div');
  try {
    const wrap = await renderFile(it.file, box);
    if (tok !== pvToken) return;
    els.preview.innerHTML = '';
    els.preview.appendChild(box);
    await settle(box);
    if (it.kind === 'excel') fitSheets(box);
    const avail = els.preview.clientWidth - 32;
    const w = wrap.scrollWidth;
    if (w > avail) wrap.style.zoom = (avail / w).toFixed(3);
  } catch (err) {
    if (tok === pvToken) els.preview.innerHTML = `<p class="muted">Impossible d'afficher ce fichier : ${esc(err.message)}</p>`;
  }
}

/* ---------- Impression ---------- */
const mode = () => document.querySelector('input[name=mode]:checked').value;
els.print.onclick = () => (mode() === 'batch' ? printBatch() : startStep());

function setStatus(html) { els.status.hidden = !html; els.status.innerHTML = html || ''; }
function lock(v) { busy = v; render(); }

function afterPrint() {
  return new Promise((resolve) => {
    let done = false;
    const fin = () => { if (!done) { done = true; window.removeEventListener('afterprint', fin); resolve(); } };
    window.addEventListener('afterprint', fin);
    window.print();
    // Certains navigateurs ne déclenchent pas afterprint : filet de sécurité
    setTimeout(fin, 1500);
  });
}

async function renderInto(it) {
  const box = document.createElement('div');
  els.printRoot.appendChild(box);
  await renderFile(it.file, box);
  return box;
}

async function printBatch() {
  const queue = items.filter((i) => i.enabled && i.kind);
  if (!queue.length) return;
  lock(true);
  els.printRoot.innerHTML = '';
  items.forEach((i) => { if (i.kind) { i.state = 'idle'; i.msg = ''; } });
  let ok = 0;
  for (let k = 0; k < queue.length; k++) {
    const it = queue[k];
    it.state = 'current';
    setStatus(`Préparation ${k + 1}/${queue.length} : <b>${esc(it.file.name)}</b><div class="bar"><i style="width:${(k / queue.length) * 100}%"></i></div>`);
    render();
    try {
      const box = await renderInto(it);
      await settle(box);
      if (it.kind === 'excel') fitSheets(box);
      it.state = 'ready';
      ok++;
    } catch (err) {
      it.state = 'error';
      it.msg = 'Échec : ' + err.message;
    }
  }
  render();
  if (!ok) { setStatus('Aucun fichier n\'a pu être préparé.'); els.printRoot.innerHTML = ''; lock(false); return; }
  setStatus(`Ouverture de la fenêtre d'impression pour ${ok} fichier(s)…`);
  await afterPrint();
  queue.forEach((it) => { if (it.state === 'ready') it.state = 'done'; });
  els.printRoot.innerHTML = '';
  const failed = queue.filter((i) => i.state === 'error').length;
  setStatus(`Terminé : ${ok} fichier(s) envoyés à l'impression${failed ? `, ${failed} en échec (voir la liste)` : ''}.`);
  lock(false);
}

/* Fichier par fichier */
let step = { queue: [], idx: 0 };
function startStep() {
  items.forEach((i) => { if (i.kind) { i.state = 'idle'; i.msg = ''; } });
  step = { queue: items.filter((i) => i.enabled && i.kind), idx: 0 };
  if (!step.queue.length) return;
  lock(true);
  stepPrint();
}

async function stepPrint() {
  const it = step.queue[step.idx];
  it.state = 'current';
  setStatus(`Fichier ${step.idx + 1}/${step.queue.length} : <b>${esc(it.file.name)}</b> — préparation…`);
  render();
  els.printRoot.innerHTML = '';
  try {
    const box = await renderInto(it);
    await settle(box);
    if (it.kind === 'excel') fitSheets(box);
    await afterPrint();
    it.state = 'done';
  } catch (err) {
    it.state = 'error';
    it.msg = 'Échec : ' + err.message;
  }
  els.printRoot.innerHTML = '';
  render();
  const last = step.idx >= step.queue.length - 1;
  if (last) {
    setStatus('Terminé : tous les fichiers ont été traités.');
    lock(false);
    return;
  }
  const next = step.queue[step.idx + 1];
  const pct = ((step.idx + 1) / step.queue.length) * 100;
  setStatus(`${step.idx + 1}/${step.queue.length} traité. Suivant : <b>${esc(next.file.name)}</b>
    <div class="bar"><i style="width:${pct}%"></i></div>
    <div class="row">
      <button class="btn primary small" id="s-next">Imprimer le suivant</button>
      <button class="btn small" id="s-redo">Réimprimer celui-ci</button>
      <button class="btn small" id="s-stop">Arrêter</button>
    </div>`);
  $('#s-next').onclick = () => { step.idx++; stepPrint(); };
  $('#s-redo').onclick = () => { it.state = 'idle'; stepPrint(); };
  $('#s-stop').onclick = () => { setStatus('Arrêté. Les fichiers restants n\'ont pas été imprimés.'); lock(false); };
}

render();
