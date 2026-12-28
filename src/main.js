import { listProfiles, saveProfile, deleteProfile } from './db.js';
import { FIELDS, INTERVENTIONS, PASSAGES, DEFAULT_HORAIRES, norm, readWorkbook, readSheet, resolveColumns, buildRows } from './excel.js';
import JSZip from 'jszip';
import { prepareTemplate, renderAvis, pickTemplate, filledDocx } from './avis.js';

const $ = (s) => document.querySelector(s);
const esc = (s) => String(s ?? '').replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
const uid = () => Math.random().toString(36).slice(2, 10);

const S = { profiles: [], profile: null, wb: null, file: null, sheet: '', data: null, headers: [], rows: [], selected: new Set(), active: null, busy: false, departmentWorkbook: false, groupLabel: '' };
const prepared = new Map();

/* ================= Bailleurs ================= */
async function loadProfiles(selectId) {
  try { S.profiles = (await listProfiles()).sort((a, b) => a.name.localeCompare(b.name, 'fr')); }
  catch { S.profiles = []; showStatus('Le navigateur ne permet pas d\'enregistrer les bailleurs (navigation privée ?).'); }
  const last = selectId || localStorage.getItem('avis-last-profile');
  S.profile = S.profiles.find((p) => p.id === last) || S.profiles[0] || null;
  prepared.clear(); styled.clear(); document.getElementById('style-store').innerHTML = '';
  const sel = $('#profile');
  sel.innerHTML = S.profiles.length ? S.profiles.map((p) => `<option value="${p.id}">${esc(p.name)}</option>`).join('') : '<option value="">Aucun bailleur : clique sur « Nouveau »</option>';
  if (S.profile) sel.value = S.profile.id;
  $('#p-edit').disabled = !S.profile;
  const p = S.profile;
  $('#p-info').textContent = p ? `${p.templates?.length || 0} modèle(s) Word · ${[p.logoEntity, p.logoClient].filter(Boolean).length} logo(s)` : '';
  if (S.wb) recompute();
}
$('#profile').onchange = (e) => {
  S.profile = S.profiles.find((p) => p.id === e.target.value) || null;
  localStorage.setItem('avis-last-profile', e.target.value);
  loadProfiles(e.target.value);
};

/* ---- Fenêtre d'édition ---- */
let draft = null;
const dlg = $('#dlg');

function typeOptions(cur) {
  const list = INTERVENTIONS.includes(cur) || !cur ? INTERVENTIONS : [cur, ...INTERVENTIONS];
  return list.map((t) => `<option ${t === cur ? 'selected' : ''}>${esc(t)}</option>`).join('');
}
function passageOptions(cur) {
  return `<option value="">Tous les passages</option>` + PASSAGES.map((p) => `<option ${p === cur ? 'selected' : ''}>${p}</option>`).join('');
}
function guessRule(name) {
  const n = norm(name);
  if (/COLONNE|VIDE.?ORDURE/.test(n)) return { type: 'NETTOYAGE DES COLONNES VIDE ORDURES', passage: '' };
  if (/CURAGE|NOTTAGE/.test(n)) return { type: INTERVENTIONS[3], passage: '' };
  const passage = /2ND|2E |2EME|SECOND/.test(n) ? '2e passage' : /1ER|1ERE|PREMIER/.test(n) ? '1er passage' : '';
  if (/DESIN.*DERAT|DERAT.*DESIN/.test(n)) return { type: INTERVENTIONS[2], passage };
  if (/DERAT/.test(n)) return { type: INTERVENTIONS[1], passage };
  if (/DESIN/.test(n)) return { type: INTERVENTIONS[0], passage };
  return { type: INTERVENTIONS[0], passage: '' };
}

function drawDraft() {
  $('#f-name').value = draft.name;
  for (const k of ['1', '2']) {
    const blob = draft[k === '1' ? 'logoEntity' : 'logoClient'];
    const img = $(`#f-l${k}-img`);
    if (img.dataset.url) URL.revokeObjectURL(img.dataset.url);
    if (blob) { img.dataset.url = URL.createObjectURL(blob); img.src = img.dataset.url; } else { img.removeAttribute('src'); img.dataset.url = ''; }
  }
  $('#f-tpls').innerHTML = '';
  draft.templates.forEach((t) => {
    const row = document.createElement('div');
    row.className = 'tpl';
    row.innerHTML = `<span class="name" title="${esc(t.name)}">${esc(t.name)}</span>
      <select aria-label="Type d'intervention">${typeOptions(t.type)}</select>
      <select aria-label="Passage">${passageOptions(t.passage)}</select>
      <button type="button" class="btn ghost sm danger" aria-label="Retirer ce modèle">Retirer</button>`;
    const [selT, selP] = row.querySelectorAll('select');
    selT.onchange = () => { t.type = selT.value; };
    selP.onchange = () => { t.passage = selP.value; };
    row.querySelector('button').onclick = () => { draft.templates = draft.templates.filter((x) => x !== t); drawDraft(); };
    $('#f-tpls').appendChild(row);
  });
  $('#f-hor').value = draft.horaires;
  $('#f-cols').innerHTML = FIELDS.map((f) => `<label>${esc(f.label)}<input data-k="${f.key}" value="${esc(draft.mapping[f.key] || '')}" placeholder="${esc(f.def)}" /></label>`).join('');
  $('#f-del').hidden = !draft.saved;
  $('#dlg-title').textContent = draft.saved ? 'Modifier le bailleur' : 'Nouveau bailleur';
}
function openDialog(p) {
  draft = p
    ? { ...p, templates: p.templates.map((t) => ({ ...t })), mapping: { ...(p.mapping || {}) }, saved: true }
    : { id: uid(), name: '', logoEntity: null, logoClient: null, templates: [], mapping: {}, horaires: DEFAULT_HORAIRES, saved: false };
  drawDraft();
  dlg.showModal();
}
$('#p-new').onclick = () => openDialog(null);
$('#p-edit').onclick = () => S.profile && openDialog(S.profile);
$('#f-cancel').onclick = () => dlg.close();
$('#f-l1').onchange = (e) => { draft.logoEntity = e.target.files[0] || draft.logoEntity; e.target.value = ''; drawDraft(); };
$('#f-l2').onchange = (e) => { draft.logoClient = e.target.files[0] || draft.logoClient; e.target.value = ''; drawDraft(); };
$('#f-addtpl').onclick = () => $('#f-tplfile').click();
$('#f-tplfile').onchange = (e) => {
  for (const f of e.target.files) draft.templates.push({ id: uid(), name: f.name, blob: f, ...guessRule(f.name) });
  e.target.value = ''; drawDraft();
};
$('#f-name').oninput = (e) => { draft.name = e.target.value; };
$('#pf').onsubmit = async (e) => {
  e.preventDefault();
  draft.name = $('#f-name').value.trim();
  draft.horaires = $('#f-hor').value;
  draft.mapping = {};
  document.querySelectorAll('#f-cols input').forEach((i) => { if (i.value.trim()) draft.mapping[i.dataset.k] = i.value.trim(); });
  const { saved, ...clean } = draft;
  try { await saveProfile(clean); } catch { alert('Impossible d\'enregistrer ce bailleur dans le navigateur.'); return; }
  localStorage.setItem('avis-last-profile', clean.id);
  dlg.close();
  await loadProfiles(clean.id);
};
$('#f-del').onclick = async () => {
  if (!confirm(`Supprimer le bailleur « ${draft.name} » ? Ses modèles et logos seront effacés de ce navigateur.`)) return;
  await deleteProfile(draft.id);
  dlg.close();
  await loadProfiles();
};

/* ================= Excel ================= */
const intake = $('#intake');
$('#x-pick').onclick = () => $('#x-file').click();
$('#x-change').onclick = () => $('#x-file').click();
$('#x-file').onchange = (e) => { if (e.target.files[0]) importFile(e.target.files[0]); e.target.value = ''; };
['dragenter', 'dragover'].forEach((ev) => document.body.addEventListener(ev, (e) => { e.preventDefault(); intake.classList.add('over'); }));
['dragleave', 'drop'].forEach((ev) => document.body.addEventListener(ev, (e) => { e.preventDefault(); intake.classList.remove('over'); }));
document.body.addEventListener('drop', (e) => { const f = e.dataTransfer?.files?.[0]; if (f) importFile(f); });

async function importFile(file) {
  try {
    S.wb = await readWorkbook(file);
  } catch (err) { showStatus('Fichier illisible : ' + err.message); return; }
  S.file = file;
  const names = S.wb.SheetNames.filter((n) => S.wb.Sheets[n]['!ref']);
  S.departmentWorkbook = names.length > 0 && names.every((n) => /^(?:A0[1-9](?:_\d{2})?(?:_[A-Z0-9]+)*|D\d{2}(?:_[A-Z0-9]+)*|SECT_[A-Z0-9_]+|TECH_[A-Z0-9_]+|NORD|SUD|EST|OUEST|CENTRE)$/.test(n));
  S.groupLabel = S.departmentWorkbook ? 'Unité' : 'Feuille';
  S.sheet = S.departmentWorkbook ? names[0] : (names.find((n) => norm(n) === 'DONNEES') || names[0] || '');
  $('#x-sheet-label').textContent = S.departmentWorkbook ? S.groupLabel : 'Feuille';
  $('#x-sheet').innerHTML = names.map((n) => `<option value="${esc(n)}" ${n === S.sheet ? 'selected' : ''}>${S.departmentWorkbook ? S.groupLabel + ' ' : ''}${esc(n)}</option>`).join('');
  $('#x-name').textContent = file.name;
  intake.hidden = true; $('#x-loaded').hidden = false;
  recompute(true);
}
$('#x-sheet').onchange = (e) => { S.sheet = e.target.value; recompute(true); };

function recompute(resetSelection) {
  if (!S.wb) return;
  S.data = readSheet(S.wb, S.sheet);
  S.headers = S.data.headers;
  // Les classeurs départementaux ont des en-têtes normalisés intégrés : ils priment sur les mappings du bailleur.
  const cols = resolveColumns(S.headers, S.departmentWorkbook ? {} : S.profile?.mapping);
  S.cols = cols;
  S.rows = buildRows(S.data, cols, S.profile?.horaires || DEFAULT_HORAIRES);
  if (resetSelection) { S.selected = new Set(S.rows.filter(printable).map((r) => r.id)); S.active = null; }
  drawColumns(cols);
  drawList();
}

function drawColumns(cols) {
  const missing = FIELDS.filter((f) => cols[f.key] < 0);
  $('#cols-sum').textContent = missing.length ? `Colonnes à vérifier (${missing.length} introuvable${missing.length > 1 ? 's' : ''})` : 'Colonnes reconnues';
  $('#cols-sum').className = missing.length ? 'warn' : '';
  $('#cols').open = missing.length > 0;
  $('#cols-body').innerHTML = FIELDS.map((f) => `<label class="${cols[f.key] < 0 ? 'miss' : ''}">${esc(f.label)}
    <select data-k="${f.key}"><option value="">— choisir —</option>${S.headers.map((h, i) => (h ? `<option value="${i}" ${cols[f.key] === i ? 'selected' : ''}>${esc(h)}</option>` : '')).join('')}</select></label>`).join('');
  $('#cols-body').querySelectorAll('select').forEach((sel) => {
    sel.onchange = async () => {
      if (!S.profile) { showStatus('Choisis ou crée d\'abord un bailleur.'); return; }
      const key = sel.dataset.k;
      S.profile.mapping = { ...(S.profile.mapping || {}) };
      if (sel.value === '') delete S.profile.mapping[key]; else S.profile.mapping[key] = S.headers[Number(sel.value)];
      try { await saveProfile(S.profile); } catch { /* sans enregistrement */ }
      recompute(true);
    };
  });
}

/* ================= Liste ================= */
function tplFor(row) { return S.profile ? pickTemplate(S.profile, row) : null; }
function printable(row) { return row.nb > 0 && !!tplFor(row) && !!row.date && (!row.creneauSrc || !!row.horaire); }

function drawList() {
  const has = S.rows.length > 0;
  $('#s3').hidden = !has;
  const list = $('#list');
  list.innerHTML = '';
  if (!has) { return; }
  // groupes : suites de lignes ayant la même date
  const groups = [];
  for (const r of S.rows) {
    const g = groups[groups.length - 1];
    if (g && g.key === r.dateKey) g.rows.push(r); else groups.push({ key: r.dateKey, label: r.dateLong || 'Sans date', rows: [r] });
  }
  for (const g of groups) {
    const head = document.createElement('div');
    head.className = 'dayhead';
    const ok = g.rows.filter(printable);
    const all = ok.length > 0 && ok.every((r) => S.selected.has(r.id));
    head.innerHTML = `<input type="checkbox" ${all ? 'checked' : ''} ${ok.length ? '' : 'disabled'} aria-label="Tout sélectionner pour ce jour"><span class="d">${esc(g.label)}</span><small>${ok.reduce((s, r) => s + r.nb, 0)} avis</small>`;
    head.querySelector('input').onchange = (e) => { ok.forEach((r) => (e.target.checked ? S.selected.add(r.id) : S.selected.delete(r.id))); drawList(); };
    list.appendChild(head);
    for (const r of g.rows) list.appendChild(rowEl(r));
  }
  updateSummary();
}

function problem(r) {
  if (!tplFor(r) && r.nb > 0) return S.profile ? `Aucun modèle pour « ${r.type || '?'} » ${r.passage || ''}`.trim() : 'Choisis un bailleur';
  return r.issues[0] || '';
}
function rowEl(r) {
  const el = document.createElement('div');
  const can = printable(r);
  el.className = 'row' + (S.active === r.id ? ' active' : '') + (!S.selected.has(r.id) ? ' off' : '');
  const pb = problem(r);
  const state = r.state === 'done' ? '<small class="ok">Envoyé à l\'impression</small>'
    : r.state === 'current' ? '<small class="run">En cours…</small>'
    : r.state === 'error' ? `<small class="err">${esc(r.msg)}</small>`
    : pb ? `<small class="err">${esc(pb)}</small>`
    : `<small>${esc([r.type, r.passage, r.horaire && r.horaire.replace(/^De /, '')].filter(Boolean).join(' · '))}</small>`;
  el.innerHTML = `<input type="checkbox" ${S.selected.has(r.id) ? 'checked' : ''} ${can ? '' : 'disabled'} aria-label="Imprimer cet avis">
    <div class="meta"><b title="${esc(r.adresse)}">${esc(r.adresse || '(adresse vide)')}</b>${state}</div>
    <div class="copies">${r.nb}<small>exemplaire${r.nb > 1 ? 's' : ''}</small></div>`;
  el.querySelector('input').onchange = (e) => { e.target.checked ? S.selected.add(r.id) : S.selected.delete(r.id); el.classList.toggle('off', !e.target.checked); updateSummary(); };
  el.onclick = (e) => { if (e.target.tagName !== 'INPUT') showPreview(r); };
  return el;
}

function counts() {
  const sel = S.rows.filter((r) => S.selected.has(r.id) && printable(r));
  return { rows: sel, pages: sel.reduce((s, r) => s + r.nb, 0), noTpl: S.rows.filter((r) => r.nb > 0 && !tplFor(r)).length };
}
function updateSummary() {
  const c = counts();
  $('#summary').textContent = `${S.rows.length} ligne${S.rows.length > 1 ? 's' : ''} dans le fichier${c.noTpl ? `, dont ${c.noTpl} sans modèle Word` : ''}.`;
  $('#print').disabled = S.busy || c.pages === 0;
  $('#dl').disabled = S.busy || c.pages === 0;
  $('#print').textContent = c.pages ? `Imprimer ${c.pages} avis` : 'Aucun avis sélectionné';
}

/* ================= Aperçu ================= */
let pvTok = 0;
async function templateBytes(profile, tpl) {
  const key = `${profile.id}:${tpl.id}`;
  if (!prepared.has(key)) prepared.set(key, await prepareTemplate(tpl.blob, profile));
  return prepared.get(key);
}
/** Un seul jeu de styles par modèle, gardé dans la page ; les autres rendus utilisent un conteneur jetable. */
const styled = new Set();
function styleHostFor(key) {
  if (styled.has(key)) return null;
  styled.add(key);
  const host = document.createElement('div');
  host.dataset.styles = key;
  document.getElementById('style-store').appendChild(host);
  return host;
}
async function showPreview(r) {
  S.active = r.id;
  document.querySelectorAll('#list .row').forEach((e) => e.classList.remove('active'));
  drawList();
  $('#pv-title').textContent = r.adresse || 'Avis';
  const tpl = tplFor(r);
  const box = $('#preview');
  if (!tpl) { box.innerHTML = `<p class="muted pad">${esc(problem(r) || 'Aucun modèle')}. Ajoute le modèle Word correspondant dans « Modifier » du bailleur.</p>`; return; }
  const tok = ++pvTok;
  box.innerHTML = '<p class="muted pad">Chargement…</p>';
  const holder = document.createElement('div');
  try {
    const wrap = await renderAvis(await templateBytes(S.profile, tpl), r, holder, styleHostFor(`${S.profile.id}:${tpl.id}`));
    if (tok !== pvTok) return;
    box.innerHTML = ''; box.appendChild(holder);
    const avail = box.clientWidth - 32;
    const w = Math.max(...[...wrap.querySelectorAll('section.docx')].map((s) => s.offsetWidth), 1);
    if (w > avail) wrap.style.zoom = (avail / w).toFixed(3);
  } catch (err) { if (tok === pvTok) box.innerHTML = `<p class="muted pad">Impossible d'afficher cet avis : ${esc(err.message)}</p>`; }
}

/* ================= Impression ================= */
function showStatus(html) { $('#status').hidden = !html; $('#status').innerHTML = html || ''; if (html && $('#s3').hidden) { $('#s3').hidden = false; } }
const tick = () => new Promise((r) => setTimeout(r, 0));
function afterPrint() {
  return new Promise((resolve) => {
    let done = false;
    const fin = () => { if (!done) { done = true; window.removeEventListener('afterprint', fin); resolve(); } };
    window.addEventListener('afterprint', fin);
    window.print();
    setTimeout(fin, 1500);
  });
}

async function runPrint(pdfName) {
  const { rows, pages } = counts();
  if (!rows.length) return;
  S.busy = true; updateSummary();
  const root = $('#print-root');
  root.innerHTML = '';
  S.rows.forEach((r) => { r.state = ''; r.msg = ''; });
  let ok = 0, fail = 0, made = 0;
  for (let k = 0; k < rows.length; k++) {
    const r = rows[k];
    showStatus(`Préparation ${k + 1} sur ${rows.length} : <b>${esc(r.adresse)}</b><div class="bar"><i style="width:${(k / rows.length) * 100}%"></i></div>`);
    try {
      const holder = document.createElement('div');
      const tp = tplFor(r);
      const wrap = await renderAvis(await templateBytes(S.profile, tp), r, holder, styleHostFor(`${S.profile.id}:${tp.id}`));
      for (let c = 0; c < r.nb; c++) {
        const box = document.createElement('div');
        box.appendChild(c === 0 ? wrap : wrap.cloneNode(true));
        root.appendChild(box); made++;
      }
      r.state = 'ready'; ok++;
    } catch (err) { r.state = 'error'; r.msg = 'Échec : ' + err.message; fail++; }
    if (k % 5 === 4) await tick();
  }
  if (!made) { showStatus('Aucun avis n\'a pu être préparé.'); S.busy = false; drawList(); return; }
  showStatus(`Ouverture de la fenêtre d'impression : ${made} page${made > 1 ? 's' : ''}…`);
  await tick();
  const oldTitle = document.title;
  if (pdfName) document.title = pdfName;
  await afterPrint();
  document.title = oldTitle;
  rows.forEach((r) => { if (r.state === 'ready') r.state = 'done'; });
  root.innerHTML = '';
  showStatus(pdfName
    ? `${made} avis prêt${made > 1 ? 's' : ''} pour le PDF${fail ? `, ${fail} ligne(s) en échec (voir la liste)` : ''}.`
    : `${made} avis envoyé${made > 1 ? 's' : ''} à l'impression${fail ? `, ${fail} ligne(s) en échec (voir la liste)` : ''}.`);
  S.busy = false;
  drawList();
}
$('#print').onclick = () => runPrint();

/* ================= Archive (.zip de fichiers Word) ================= */
const safe = (t) => String(t).replace(/[\\/:*?"<>|]+/g, ' ').replace(/\s+/g, ' ').trim();
const two = (n) => String(n).padStart(2, '0');

async function downloadWord() {
  const { rows, pages } = counts();
  if (!rows.length) return;
  S.busy = true; updateSummary();
  const d = new Date();
  const stamp = `${two(d.getDate())}-${two(d.getMonth() + 1)}-${d.getFullYear()} ${two(d.getHours())}-${two(d.getMinutes())}-${two(d.getSeconds())}`;
  const folder = `Avis de passage ${stamp}`;
  const zip = new JSZip();
  let n = 0, fail = 0;
  for (let k = 0; k < rows.length; k++) {
    const r = rows[k];
    showStatus(`Création des fichiers ${k + 1} sur ${rows.length} : <b>${esc(r.adresse)}</b><div class="bar"><i style="width:${(k / rows.length) * 100}%"></i></div>`);
    try {
      const bytes = await filledDocx(await templateBytes(S.profile, tplFor(r)), r);
      for (let c = 1; c <= r.nb; c++) {
        n++;
        zip.file(`${folder}/${n}_Avis de passage ${safe(r.code)} - ${safe(r.adresse1)} - ${safe(r.adresse)} ${c}.docx`, bytes, { compression: 'STORE' });
      }
    } catch (err) { fail++; r.state = 'error'; r.msg = 'Échec : ' + err.message; }
    if (k % 10 === 9) await tick();
  }
  if (!n) { showStatus('Aucun fichier n\'a pu être créé.'); S.busy = false; drawList(); return; }
  showStatus('Compression de l\'archive…');
  await tick();
  const blob = await zip.generateAsync({ type: 'blob', compression: 'STORE' });
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = `${folder}.zip`;
  document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 60000);
  showStatus(`Archive téléchargée : ${n} avis de passage (${(blob.size / 1048576).toFixed(1)} Mo)${fail ? `, ${fail} ligne(s) en échec` : ''}.`);
  S.busy = false; drawList();
}

/* Choix du format au téléchargement */
const stampNow = () => {
  const d = new Date();
  return `${two(d.getDate())}-${two(d.getMonth() + 1)}-${d.getFullYear()} ${two(d.getHours())}-${two(d.getMinutes())}-${two(d.getSeconds())}`;
};
$('#dl').onclick = () => {
  const { rows, pages } = counts();
  if (!rows.length) return;
  $('#fmt-info').textContent = `${pages} avis de passage (${rows.length} logement${rows.length > 1 ? 's' : ''})`;
  $('#fmt').showModal();
};
$('#fmt-cancel').onclick = () => $('#fmt').close();
$('#fmt-word').onclick = () => { $('#fmt').close(); downloadWord(); };
$('#fmt-pdf').onclick = () => { $('#fmt').close(); runPrint(`Avis de passage ${stampNow()}`); };

loadProfiles();
