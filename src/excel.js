import * as XLSX from 'xlsx';

/** Champs d'un avis et nom de colonne par défaut (celui du fichier V5). */
export const FIELDS = [
  { key: 'date', label: 'Date intervention', def: 'Date intervention' },
  { key: 'creneau', label: 'Créneau intervention', def: 'Créneau Intervention' },
  { key: 'code', label: 'Code programme', def: 'Code programme' },
  { key: 'adresse1', label: 'Résidence - Adresse 1', def: 'Résidence - Adresse 1' },
  { key: 'cp', label: 'Code postal - commune', def: 'Code postal - communes' },
  { key: 'type', label: "Type d'intervention", def: 'Type intervention' },
  { key: 'passage', label: 'Numéro de passage', def: 'Num Passage' },
  { key: 'adresse', label: "Adresse d'intervention", def: 'Adresse Intervention' },
  { key: 'nb', label: "Nombre d'impressions", def: 'Nb Impressions' },
];
export const INTERVENTIONS = [
  'DÉSINSECTISATION', 'DÉRATISATION', 'DÉSINSECTISATION + DÉRATISATION',
  "CURAGE ET NOTTAGE DES CANALISATIONS D'EAUX USEES", 'NETTOYAGE DES COLONNES VIDE ORDURES',
];
export const PASSAGES = Array.from({ length: 10 }, (_, i) => (i === 0 ? '1er passage' : `${i + 1}e passage`));
export const DEFAULT_HORAIRES = 'APM = De 13h30 à 16h30\nMATIN = De 8h30 à 12h30\nJOURNEE = De 8h30 à 16h30';

export const norm = (s) => String(s ?? '').normalize('NFD').replace(/[̀-ͯ]/g, '').toUpperCase().replace(/\s+/g, ' ').trim();

export async function readWorkbook(file) {
  const wb = XLSX.read(await file.arrayBuffer(), { type: 'array' });
  return wb;
}

/** Lit une feuille : en-têtes (ligne 1) + lignes. Dates en numéro de série, texte tel qu'affiché. */
export function readSheet(wb, name) {
  const ws = wb.Sheets[name];
  if (!ws || !ws['!ref']) return { headers: [], raw: [] };
  const rg = XLSX.utils.decode_range(ws['!ref']);
  const headers = [];
  for (let c = rg.s.c; c <= rg.e.c; c++) {
    const cell = ws[XLSX.utils.encode_cell({ r: rg.s.r, c })];
    headers.push(cell ? String(cell.w ?? cell.v ?? '').trim() : '');
  }
  const raw = [];
  for (let r = rg.s.r + 1; r <= rg.e.r; r++) {
    const row = [];
    let any = false;
    for (let c = rg.s.c; c <= rg.e.c; c++) {
      const cell = ws[XLSX.utils.encode_cell({ r, c })];
      row.push(cell ? { v: cell.v, w: cell.w, t: cell.t } : null);
      if (cell && String(cell.v ?? '').trim() !== '') any = true;
    }
    if (any) raw.push({ n: r + 1, cells: row });
  }
  return { headers, raw };
}

/** Associe chaque champ à une colonne (réglage du profil, sinon nom par défaut). */
export function resolveColumns(headers, mapping = {}) {
  const idx = {};
  const nh = headers.map(norm);
  for (const f of FIELDS) {
    const wanted = norm(mapping[f.key] || f.def);
    let i = nh.indexOf(wanted);
    if (i < 0 && wanted) i = nh.findIndex((h) => h && (h.includes(wanted) || wanted.includes(h)));
    idx[f.key] = i;
  }
  return idx;
}

function ymd(cell) {
  if (!cell) return null;
  const v = cell.v;
  if (typeof v === 'number') {
    const d = new Date(Math.round((v - 25569) * 86400000));
    return { y: d.getUTCFullYear(), m: d.getUTCMonth(), d: d.getUTCDate() };
  }
  const m = String(cell.w ?? v).match(/(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{2,4})/);
  if (m) return { y: m[3].length === 2 ? 2000 + +m[3] : +m[3], m: +m[2] - 1, d: +m[1] };
  return null;
}
const text = (cell) => (cell ? String(cell.w ?? cell.v ?? '').trim() : '');

export function dateLongue(p) {
  if (!p) return '';
  const d = new Date(Date.UTC(p.y, p.m, p.d));
  return new Intl.DateTimeFormat('fr-FR', { weekday: 'long', day: 'numeric', month: 'long', year: 'numeric', timeZone: 'UTC' })
    .format(d).toUpperCase();
}

export function parseHoraires(str) {
  const map = new Map();
  for (const line of String(str || '').split('\n')) {
    const i = line.indexOf('=');
    if (i > 0) map.set(norm(line.slice(0, i)), line.slice(i + 1).trim());
  }
  return map;
}

/** Transforme les lignes brutes en avis à imprimer. */
export function buildRows(sheet, cols, horairesStr) {
  const hor = parseHoraires(horairesStr);
  return sheet.raw.map((r, i) => {
    const get = (k) => (cols[k] >= 0 ? r.cells[cols[k]] : null);
    const date = ymd(get('date'));
    const nbTxt = text(get('nb'));
    const nb = nbTxt === '' ? 1 : Math.max(0, parseInt(nbTxt, 10) || 0);
    const creneauSrc = text(get('creneau'));
    const row = {
      id: i, line: r.n, date, dateKey: date ? `${date.y}-${date.m}-${date.d}` : '',
      dateLong: dateLongue(date), creneauSrc, horaire: hor.get(norm(creneauSrc)) || '',
      code: text(get('code')), adresse1: text(get('adresse1')), cp: text(get('cp')),
      type: text(get('type')), passage: text(get('passage')), adresse: text(get('adresse')), nb,
    };
    row.issues = [];
    if (!date) row.issues.push('Date manquante');
    if (creneauSrc && !row.horaire) row.issues.push(`Créneau inconnu : ${creneauSrc}`);
    return row;
  });
}
