import * as XLSX from 'xlsx';
import JSZip from 'jszip';

const $ = (selector) => document.querySelector(selector);
const state = { rows: [], sourceName: '', sourceSheets: [], sourceType: '', groups: null, groupType: '' };

const norm = (value) => String(value ?? '')
  .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
  .toUpperCase().replace(/\s+/g, ' ').trim();

const hasValue = (value) => value !== null && value !== undefined && String(value).trim() !== '';

const FIELD_ALIASES = {
  DATE: ['DATE', 'DATES'],
  HORAIRE: ['HORAIRE', 'HORAIRES'],
  PROGRAMME: ['PROGRAMME', 'PROGRAMMES'],
  RESIDENCE: ['RESIDENCE', 'RESIDENCES'],
  'ADRESSES IMMEUBLES': ['ADRESSES IMMEUBLES'],
  COMMUNES: ['COMMUNES']
};
const REQUIRED_FIELDS = Object.keys(FIELD_ALIASES);

function locateHeaders(sheet) {
  if (!sheet['!ref']) throw new Error('La feuille est vide.');
  const range = XLSX.utils.decode_range(sheet['!ref']);
  const lastRow = Math.min(range.e.r, range.s.r + 60);

  for (let r = range.s.r; r <= lastRow; r += 1) {
    const found = {};
    for (let c = range.s.c; c <= range.e.c; c += 1) {
      const cell = sheet[XLSX.utils.encode_cell({ r, c })];
      const label = norm(cell?.w ?? cell?.v);
      if (label) found[label] = c;
    }

    const indexes = {};
    for (const [field, aliases] of Object.entries(FIELD_ALIASES)) {
      const match = Object.keys(found).find((candidate) => aliases.includes(candidate));
      if (match !== undefined) indexes[field] = found[match];
    }
    if (REQUIRED_FIELDS.every((field) => Number.isInteger(indexes[field]))) {
      return { headerRow: r, indexes };
    }
  }
  throw new Error('Colonnes attendues introuvables : DATE(S), HORAIRE(S), PROGRAMME(S), RESIDENCE(S), ADRESSES IMMEUBLES et COMMUNES.');
}

function transformSheet(sheet, sheetName) {
  const { headerRow, indexes } = locateHeaders(sheet);
  const fields = ['DATE', 'HORAIRE', 'PROGRAMME', 'RESIDENCE', 'COMMUNES'];
  const current = Object.fromEntries(fields.map((field) => [field, null]));
  const rows = [];
  const range = XLSX.utils.decode_range(sheet['!ref']);

  for (let r = headerRow + 1; r <= range.e.r; r += 1) {
    for (const field of fields) {
      const cell = sheet[XLSX.utils.encode_cell({ r, c: indexes[field] })];
      const value = cell?.v;
      if (hasValue(value)) current[field] = value;
    }

    const addressCell = sheet[XLSX.utils.encode_cell({ r, c: indexes['ADRESSES IMMEUBLES'] })];
    const address = addressCell?.v ?? addressCell?.w;
    if (!hasValue(address)) continue;

    const missing = fields.filter((field) => !hasValue(current[field]));
    if (missing.length) {
      throw new Error('Informations manquantes dans la feuille « ' + sheetName + ' », ligne ' + (r + 1) + ' : ' + missing.join(', ') + '.');
    }

    rows.push({
      date: current.DATE,
      horaire: String(current.HORAIRE).trim(),
      programme: current.PROGRAMME,
      residence: String(current.RESIDENCE).trim(),
      commune: String(current.COMMUNES).trim(),
      desinsectisation: '',
      passage: '',
      adresse: String(address).trim(),
      columnJ: 1,
      sourceSheet: sheetName
    });
  }
  return rows;
}

function isEmmausTechnicianSheet(name) {
  const normalized = norm(name);
  return /^\d{2}\s*-\s*.+/.test(normalized) && !normalized.includes('GENERAL');
}

function detectAndTransform(workbook, fileName = '') {
  const semiseName = workbook.SheetNames.find((name) => norm(name) === 'SEMISE');
  if (semiseName) {
    const rows = transformSheet(workbook.Sheets[semiseName], semiseName);
    return { rows, sheets: [semiseName], type: 'SEMISE' };
  }

  // Emmaüs : seules les feuilles département/technicien actuelles sont retenues.
  // « 93 - Général » est volontairement exclue car elle reprend les tournées
  // déjà détaillées dans les feuilles 93 - PITSHOU, 93 - DUAKI et 93 - FABRICE.
  const selectedSheets = workbook.SheetNames.filter((name) => {
    if (!isEmmausTechnicianSheet(name)) return false;
    try {
      locateHeaders(workbook.Sheets[name]);
      return true;
    } catch {
      return false;
    }
  });

  if (selectedSheets.length) {
    const departmentGroups = {};
    for (const name of selectedSheets) {
      const department = norm(name).match(/^(\d{2})\s*-/)?.[1];
      if (!department) continue;
      departmentGroups[department] ||= [];
      departmentGroups[department].push(...transformSheet(workbook.Sheets[name], name));
    }
    const rows = Object.values(departmentGroups).flat();
    if (!rows.length) throw new Error('Aucune adresse n’a été trouvée dans les feuilles de techniciens.');
    return { rows, sheets: selectedSheets, type: 'EMMAUS', groups: departmentGroups, groupType: 'DEPARTEMENT' };
  }

  // VALOPHIS : les feuilles de planning sont identifiées par agence (A01 à A10).
  // Les feuilles annexes (ex. Feuil1 et répartition des techniciens) ne possèdent
  // pas les six colonnes attendues et sont donc exclues.
  const valophisSheets = norm(fileName).includes('VALOPHIS') ? workbook.SheetNames.filter((name) => {
    try { locateHeaders(workbook.Sheets[name]); return true; } catch { return false; }
  }).map((name) => {
    const sheetAgency = norm(name).match(/A[0-9]{2}/);
    const fileAgency = norm(fileName).match(/A[0-9]{2}/);
    const agency = sheetAgency?.[0] || fileAgency?.[0];
    if (!agency) return null;
    return { name, agency };
  }).filter(Boolean) : [];

  if (valophisSheets.length) {
    const groups = {};
    for (const { name, agency } of valophisSheets) {
      groups[agency] ||= [];
      groups[agency].push(...transformSheet(workbook.Sheets[name], name));
    }
    const rows = Object.values(groups).flat();
    if (!rows.length) throw new Error('Aucune adresse n’a été trouvée dans les feuilles VALOPHIS.');
    return { rows, sheets: valophisSheets.map((item) => item.name), type: 'VALOPHIS', groups, groupType: 'AGENCE' };
  }

  // Compatibilité avec les classeurs SEMISE dont la feuille porte un autre nom.
  const compatibleName = workbook.SheetNames.find((name) => {
    try { locateHeaders(workbook.Sheets[name]); return true; } catch { return false; }
  });
  if (compatibleName) {
    const rows = transformSheet(workbook.Sheets[compatibleName], compatibleName);
    return { rows, sheets: [compatibleName], type: 'EXCEL' };
  }

  throw new Error('Aucune feuille compatible n’a été trouvée. Vérifie les colonnes du fichier.');
}

function excelDateLabel(value) {
  let date = value;
  if (typeof value === 'number') {
    const parsed = XLSX.SSF.parse_date_code(value);
    if (!parsed) return String(value);
    date = new Date(Date.UTC(parsed.y, parsed.m - 1, parsed.d));
  }
  if (!(date instanceof Date) || Number.isNaN(date.getTime())) return String(value ?? '');
  return new Intl.DateTimeFormat('fr-FR', { day: '2-digit', month: '2-digit', year: 'numeric', timeZone: 'UTC' }).format(date);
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
    const isAgency = state.groupType === 'AGENCE';
    const noun = isAgency ? 'Agence' : 'Département';
    summary.hidden = false;
    summary.textContent = Object.entries(state.groups).sort(([a], [b]) => a.localeCompare(b)).map(([group, items]) => noun + ' ' + group + ' : ' + items.length.toLocaleString('fr-FR') + ' adresses').join(' · ');
    $('#download').hidden = true;
    $('#emmaus-downloads').hidden = false;
    $('#download-departments').textContent = '↓ Télécharger les fichiers Excel par ' + (isAgency ? 'agence' : 'département') + ' (.zip)';
    $('#download-master').textContent = '↓ Télécharger le classeur complet pour créer les avis';
    $('#emmaus-downloads .footnote').textContent = 'Le classeur complet contient un onglet par ' + (isAgency ? 'agence' : 'département') + '. Dans Avis de passage, importe-le une seule fois, puis sélectionne ' + (isAgency ? 'l’agence' : 'le département') + ' à traiter.';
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

const OUTPUT_HEADERS = ['', 'Date intervention', 'Créneau Intervention', 'Code programme', 'Résidence - Adresse 1', 'Code postal - communes', 'Type intervention', 'Num Passage', 'Adresse Intervention', 'Nb Impressions'];

function makeOutputSheet(rows) {
  const aoa = [OUTPUT_HEADERS, [], [], ...rows.map((row) => ['', row.date, row.horaire, row.programme, row.residence, row.commune, '', '', row.adresse, 1])];
  const output = XLSX.utils.aoa_to_sheet(aoa);
  output['!cols'] = [{ wch: 3 }, { wch: 25 }, { wch: 13 }, { wch: 12 }, { wch: 30 }, { wch: 34 }, { wch: 22 }, { wch: 17 }, { wch: 42 }, { wch: 11 }];
  output['!rows'] = [{ hidden: true, hpt: 1 }, { hpt: 6 }, { hpt: 6 }];
  for (let r = 4; r <= rows.length + 3; r += 1) { if (output['B' + r]) output['B' + r].z = '[$-40C]dddd dd mmmm yyyy'; }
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
  const bailleur = state.sourceType === 'VALOPHIS' ? 'VALOPHIS' : 'Emmaus_Habitat';
  for (const [group, rows] of Object.entries(state.groups || {}).sort(([a], [b]) => a.localeCompare(b))) {
    const bytes = XLSX.write(makeWorkbook(rows), { type: 'array', bookType: 'xlsx', compression: true });
    zip.file(bailleur + '_' + group + '.xlsx', bytes);
  }
  const blob = await zip.generateAsync({ type: 'blob', compression: 'DEFLATE', compressionOptions: { level: 6 } });
  const base = state.sourceName.replace(/\.(xlsx|xlsm|xls)$/i, '').replace(/[^a-z0-9_-]+/gi, '_');
  saveBlob(blob, base + '_fichiers_par_' + (state.groupType === 'AGENCE' ? 'agence' : 'departement') + '.zip');
  $('#success').textContent = 'Archive téléchargée : un fichier Excel Feuil2 par ' + (state.groupType === 'AGENCE' ? 'agence.' : 'département.');
  $('#success').hidden = false;
}

function downloadGroupedMaster() {
  const workbook = XLSX.utils.book_new();
  for (const [group, rows] of Object.entries(state.groups || {}).sort(([a], [b]) => a.localeCompare(b))) {
    XLSX.utils.book_append_sheet(workbook, makeOutputSheet(rows), group);
  }
  const base = state.sourceName.replace(/\.(xlsx|xlsm|xls)$/i, '').replace(/[^a-z0-9_-]+/gi, '_');
  XLSX.writeFile(workbook, base + '_toutes_unites_pour_avis.xlsx', { compression: true });
  $('#success').textContent = 'Classeur complet téléchargé : importe-le une seule fois dans Avis de passage, puis choisis ' + (state.groupType === 'AGENCE' ? 'l’agence' : 'le département') + '.';
  $('#success').hidden = false;
}

async function loadFile(file) {
  $('#error').hidden = true;
  $('#result').hidden = true;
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
    const label = result.type === 'EMMAUS' ? 'Emmaüs Habitat' : result.type;
    $('#file-name').textContent = file.name + ' · ' + label + ' · ' + result.sheets.length + ' feuille(s)';
    $('#file-line').hidden = false;
    $('#source-details').textContent = 'Feuilles utilisées : ' + result.sheets.join(', ') +
      (result.type === 'EMMAUS' ? ' · Feuille « 93 - Général », archives et feuilles de résultats exclues.' : result.type === 'VALOPHIS' ? ' · Feuilles de planning identifiées par agence ; feuilles annexes exclues.' : '');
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
