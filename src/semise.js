import * as XLSX from 'xlsx';
import JSZip from 'jszip';
import { analyzeWorkbook } from './excel-intelligence.js';

const $ = (selector) => document.querySelector(selector);
const state = { rows: [], sourceName: '', sourceSheets: [], sourceType: '', groups: null, groupType: '' };

const norm = (value) => String(value ?? '')
  .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
  .toUpperCase().replace(/\s+/g, ' ').trim();

const hasValue = (value) => value !== null && value !== undefined && String(value).trim() !== '';

function detectAndTransform(workbook, fileName = '') {
  return analyzeWorkbook(workbook, fileName);
}

function excelDateLabel(value) {
  let date = value;
  if (typeof value === 'number') {
    if (typeof XLSX.SSF?.parse_date_code === 'function') {
      const parsed = XLSX.SSF.parse_date_code(value);
      if (!parsed) return String(value);
      date = new Date(Date.UTC(parsed.y, parsed.m - 1, parsed.d));
    } else {
      date = new Date(Date.UTC(1899, 11, 30) + Math.floor(value) * 86400000);
    }
  }
  if (!(date instanceof Date) || Number.isNaN(date.getTime())) return String(value ?? '');
  // XLSX peut fournir une Date à minuit local, stockée en UTC la veille.
  // Utiliser les composantes locales évite d'afficher J-1 dans l'aperçu.
  const day = String(date.getDate()).padStart(2, '0');
  const month = String(date.getMonth() + 1).padStart(2, '0');
  return `${day}/${month}/${date.getFullYear()}`;
}

function showPreview(rows) {
  $('#row-count').textContent = rows.length.toLocaleString('fr-FR');
  $('#address-count').textContent = rows.length.toLocaleString('fr-FR');
  $('#preview-body').innerHTML = rows.slice(0, 8).map((row) => `<tr>
    <td>${escapeHtml(excelDateLabel(row.date))}</td>
    <td>${escapeHtml(row.horaire)}</td>
    <td>${escapeHtml(row.programme)}</td>
    <td>${escapeHtml(row.residence)}</td>
    <td>${escapeHtml(row.commune)}</td>
    <td class="empty"></td><td class="empty"></td>
    <td>${escapeHtml(row.adresse)}</td><td>1</td>
  </tr>`).join('');
  $('#result').hidden = false;
  const summary = $('#department-summary');
  if (state.groups) {
    const noun = 'Groupe';
    summary.hidden = false;
    summary.textContent = Object.entries(state.groups).sort(([a], [b]) => a.localeCompare(b)).map(([group, info]) => info.label + ' : ' + info.rows.length.toLocaleString('fr-FR') + ' adresses').join(' · ');
    $('#download').hidden = true;
    $('#emmaus-downloads').hidden = false;
    $('#download-departments').textContent = '↓ Télécharger les fichiers Excel par ' + 'groupe' + ' (.zip)';
    $('#download-master').textContent = '↓ Télécharger le classeur complet pour créer les avis';
    $('#emmaus-downloads .footnote').textContent = 'Le classeur complet conserve un onglet par agence, département, secteur ou technicien détecté. Importe-le une seule fois dans Avis de passage, puis sélectionne le groupe à traiter.';
  } else {
    summary.hidden = true;
    $('#download').hidden = false;
    $('#emmaus-downloads').hidden = true;
  }
}

function escapeHtml(value) {
  return String(value ?? '').replace(/[&<>"']/g, (char) => ({
    '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;'
  })[char]);
}

const OUTPUT_HEADERS = ['Date intervention', 'Créneau Intervention', 'Code programme', 'Résidence - Adresse 1', 'Code postal - communes', 'Type intervention', 'Num Passage', 'Adresse Intervention', 'Nb Impressions'];

function makeOutputSheet(rows) {
  const aoa = [OUTPUT_HEADERS, ...rows.map((row) => [row.date, row.horaire, row.programme, row.residence, row.commune, '', '', row.adresse, 1])];
  const output = XLSX.utils.aoa_to_sheet(aoa);
  // Format directement compatible avec l'onglet Données du macro BHP : A:I,
  // en-têtes en ligne 1 et interventions dès la ligne 2.
  output['!cols'] = [
    { wch: 34 }, { wch: 19 }, { wch: 18 }, { wch: 40 }, { wch: 40 },
    { wch: 25 }, { wch: 19 }, { wch: 50 }, { wch: 16 }
  ];
  output['!rows'] = [{ hpt: 24 }, ...rows.map(() => ({ hpt: 24 }))];
  for (let r = 2; r <= rows.length + 1; r += 1) { if (output['A' + r]) output['A' + r].z = '[$-40C]dddd dd mmmm yyyy'; }
  return output;
}

function makeWorkbook(rows, sheetName = 'Feuil2') {
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, makeOutputSheet(rows), sheetName);
  return workbook;
}

function saveBlob(blob, filename) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a'); a.href = url; a.download = filename;
  document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 60000);
}

function downloadWorkbook() {
  const base = state.sourceName.replace(/\.(xlsx|xlsm|xls)$/i, '');
  XLSX.writeFile(makeWorkbook(state.rows), base + '_transforme.xlsx', { compression: true });
  $('#success').textContent = 'Téléchargement du fichier Excel transformé lancé.';
  $('#success').hidden = false;
}

async function downloadGroupedFiles() {
  const zip = new JSZip();
  const bailleur = 'Print_Queue';
  for (const [group, info] of Object.entries(state.groups || {}).sort(([a], [b]) => a.localeCompare(b))) {
    const bytes = XLSX.write(makeWorkbook(info.rows), { type: 'array', bookType: 'xlsx', compression: true });
    zip.file(bailleur + '_' + group + '.xlsx', bytes);
  }
  const blob = await zip.generateAsync({ type: 'blob', compression: 'DEFLATE', compressionOptions: { level: 6 } });
  const base = state.sourceName.replace(/\.(xlsx|xlsm|xls)$/i, '').replace(/[^a-z0-9_-]+/gi, '_');
  saveBlob(blob, base + '_fichiers_par_groupe.zip');
  $('#success').textContent = 'Archive téléchargée : un fichier Excel au format standard par groupe détecté.';
  $('#success').hidden = false;
}

function downloadGroupedMaster() {
  const workbook = XLSX.utils.book_new();
  for (const [group, info] of Object.entries(state.groups || {}).sort(([a], [b]) => a.localeCompare(b))) {
    XLSX.utils.book_append_sheet(workbook, makeOutputSheet(info.rows), group);
  }
  const base = state.sourceName.replace(/\.(xlsx|xlsm|xls)$/i, '').replace(/[^a-z0-9_-]+/gi, '_');
  XLSX.writeFile(workbook, base + '_toutes_unites_pour_avis.xlsx', { compression: true });
  $('#success').textContent = 'Classeur complet téléchargé : importe-le une seule fois dans Avis de passage, puis choisis le groupe à traiter.';
  $('#success').hidden = false;
}

async function loadFile(file) {
  $('#error').hidden = true;
  $('#result').hidden = true;
  $('#success').hidden = true;
  // Un nouvel import repart toujours de zéro : pas de lignes ni de groupes
  // résiduels provenant du classeur précédent, même si le nouveau fichier échoue.
  state.rows = [];
  state.sourceName = '';
  state.sourceSheets = [];
  state.sourceType = '';
  state.groups = null;
  state.groupType = '';
  if (!file) return;
  try {
    const workbook = XLSX.read(await file.arrayBuffer(), { type: 'array', cellDates: true, cellText: true });
    const result = detectAndTransform(workbook, file.name);
    state.rows = result.rows;
    state.sourceName = file.name;
    state.sourceSheets = result.sheets;
    state.sourceType = result.type;
    state.groups = result.groups || null;
    state.groupType = result.groupType || '';
    const label = 'Reconnaissance universelle · ' + result.confidence + '% de confiance';
    $('#file-name').textContent = file.name + ' · ' + label + ' · ' + result.sheets.length + ' feuille(s)';
    $('#file-line').hidden = false;
    const ignoredNames = result.ignored.slice(0, 6).map((item) => item.sheet + ' : ' + item.reason).join(' · ');
    const warningDetails = result.warnings.slice(0, 5).map((item) => item.sheet + (item.row ? ' ligne ' + item.row : '') + ' : ' + item.message).join(' · ');
    $('#source-details').textContent = 'Feuilles utilisées : ' + result.sheets.join(', ') +
      ' · ' + result.ignored.length + ' feuille(s) écartée(s)' +
      (ignoredNames ? ' (' + ignoredNames + (result.ignored.length > 6 ? ' …' : '') + ')' : '') +
      ' · ' + result.duplicateRows.length + ' doublon(s) conservé(s) et signalé(s)' +
      ' · ' + result.warnings.length + ' anomalie(s)' +
      (warningDetails ? ' (' + warningDetails + (result.warnings.length > 5 ? ' …' : '') + ')' : '') + '.';
    showPreview(state.rows);
  } catch (error) {
    state.rows = [];
    $('#error').textContent = error?.message || 'Impossible de lire ce fichier Excel.';
    $('#error').hidden = false;
  }
}

$('#file-input').addEventListener('change', (event) => loadFile(event.target.files?.[0]));
$('#download').addEventListener('click', downloadWorkbook);
$('#download-departments').addEventListener('click', downloadGroupedFiles);
$('#download-master').addEventListener('click', downloadGroupedMaster);
$('#reset').addEventListener('click', () => {
  state.rows = [];
  state.sourceName = '';
  state.sourceSheets = [];
  state.sourceType = '';
  state.groups = null;
  state.groupType = '';
  $('#file-input').value = '';
  $('#file-line').hidden = true;
  $('#result').hidden = true;
  $('#error').hidden = true;
  $('#success').hidden = true;
});
const drop = $('#drop-zone');
for (const eventName of ['dragenter', 'dragover']) drop.addEventListener(eventName, (event) => {
  event.preventDefault(); drop.classList.add('over');
});
for (const eventName of ['dragleave', 'drop']) drop.addEventListener(eventName, (event) => {
  event.preventDefault(); drop.classList.remove('over');
});
drop.addEventListener('drop', (event) => {
  const file = event.dataTransfer?.files?.[0];
  if (file) loadFile(file);
});
