import * as XLSX from 'xlsx';

const $ = (selector) => document.querySelector(selector);
const state = { rows: [], sourceName: '', sourceSheet: '' };

const norm = (value) => String(value ?? '')
  .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
  .toUpperCase().replace(/\s+/g, ' ').trim();

const hasValue = (value) => value !== null && value !== undefined && String(value).trim() !== '';

function locateHeaders(sheet) {
  const range = XLSX.utils.decode_range(sheet['!ref'] || 'A1:A1');
  const required = ['DATE', 'HORAIRE', 'PROGRAMME', 'RESIDENCE', 'ADRESSES IMMEUBLES', 'COMMUNES'];
  const lastRow = Math.min(range.e.r, range.s.r + 40);
  for (let r = range.s.r; r <= lastRow; r += 1) {
    const found = {};
    for (let c = range.s.c; c <= range.e.c; c += 1) {
      const cell = sheet[XLSX.utils.encode_cell({ r, c })];
      const label = norm(cell?.w ?? cell?.v);
      if (label) found[label] = c;
    }
    const indexes = {};
    for (const label of required) {
      const key = Object.keys(found).find((candidate) => candidate === label);
      if (key !== undefined) indexes[label] = found[key];
    }
    if (required.every((label) => Number.isInteger(indexes[label]))) return { headerRow: r, indexes };
  }
  throw new Error('Je ne trouve pas les colonnes attendues dans la feuille. Il faut au minimum DATE, HORAIRE, PROGRAMME, RESIDENCE, ADRESSES IMMEUBLES et COMMUNES.');
}

function transformSheet(sheet) {
  if (!sheet['!ref']) throw new Error('La feuille SEMISE est vide.');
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
    const address = addressCell?.w ?? addressCell?.v;
    if (!hasValue(address)) continue;

    if (!current.DATE || !current.HORAIRE || !hasValue(current.PROGRAMME) ||
        !hasValue(current.RESIDENCE) || !hasValue(current.COMMUNES)) {
      throw new Error('Informations manquantes à la ligne ' + (r + 1) + ' : date, horaire, programme, résidence ou commune.');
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
      columnJ: 1
    });
  }

  if (!rows.length) throw new Error('Aucune adresse d’immeuble n’a été trouvée sous les en-têtes.');
  return rows;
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
}

function escapeHtml(value) {
  return String(value ?? '').replace(/[&<>"']/g, (char) => ({
    '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;'
  })[char]);
}

function downloadWorkbook() {
  const aoa = [[], [], []];
  for (const row of state.rows) {
    // Même disposition que Feuil2 : les données commencent en colonne B, ligne 4.
    aoa.push(['', row.date, row.horaire, row.programme, row.residence, row.commune, '', '', row.adresse, 1]);
  }
  const output = XLSX.utils.aoa_to_sheet(aoa);
  output['!cols'] = [
    { wch: 3 }, { wch: 25 }, { wch: 13 }, { wch: 12 }, { wch: 30 },
    { wch: 34 }, { wch: 22 }, { wch: 17 }, { wch: 42 }, { wch: 11 }
  ];
  output['!rows'] = [{ hpt: 6 }, { hpt: 6 }, { hpt: 6 }];
  for (let r = 4; r <= state.rows.length + 3; r += 1) {
    const dateCell = output['B' + r];
    if (dateCell) dateCell.z = 'dddd, mmmm dd, yyyy';
  }
  output['!autofilter'] = { ref: 'B4:J' + (state.rows.length + 3) };
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, output, 'Feuil2');
  const base = state.sourceName.replace(/\.(xlsx|xlsm|xls)$/i, '');
  XLSX.writeFile(workbook, base + '_transforme.xlsx', { compression: true });
  $('#success').textContent = 'Téléchargement lancé : ' + base + '_transforme.xlsx';
  $('#success').hidden = false;
}

async function loadFile(file) {
  $('#error').hidden = true;
  $('#result').hidden = true;
  if (!file) return;
  try {
    const workbook = XLSX.read(await file.arrayBuffer(), { type: 'array', cellDates: true, cellText: true });
    const sheetName = workbook.SheetNames.find((name) => norm(name) === 'SEMISE')
      || workbook.SheetNames.find((name) => {
        try { locateHeaders(workbook.Sheets[name]); return true; } catch { return false; }
      });
    if (!sheetName) throw new Error('Aucune feuille SEMISE (ou feuille avec les colonnes attendues) n’a été trouvée.');
    state.rows = transformSheet(workbook.Sheets[sheetName]);
    state.sourceName = file.name;
    state.sourceSheet = sheetName;
    $('#file-name').textContent = file.name + ' · feuille « ' + sheetName + ' »';
    $('#file-line').hidden = false;
    showPreview(state.rows);
  } catch (error) {
    state.rows = [];
    $('#error').textContent = error?.message || 'Impossible de lire ce fichier Excel.';
    $('#error').hidden = false;
  }
}

$('#file-input').addEventListener('change', (event) => loadFile(event.target.files?.[0]));
$('#download').addEventListener('click', downloadWorkbook);
$('#reset').addEventListener('click', () => {
  state.rows = [];
  state.sourceName = '';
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
