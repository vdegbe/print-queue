import * as XLSX from 'xlsx';

const TARGET_SHEET = 'MAJ du 25 novembre';
const norm = (v) => String(v ?? '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toUpperCase().replace(/\s+/g, ' ').trim();
const cellText = (cell) => String(cell?.w ?? cell?.v ?? '').trim();

function dateLabel(value) {
  if (value instanceof Date && !Number.isNaN(value.valueOf())) {
    return new Intl.DateTimeFormat('fr-FR', { weekday: 'long', day: '2-digit', month: 'long', year: 'numeric', timeZone: 'UTC' }).format(value).toUpperCase();
  }
  if (typeof value === 'number') {
    const d = XLSX.SSF.parse_date_code(value);
    if (d) return new Intl.DateTimeFormat('fr-FR', { weekday: 'long', day: '2-digit', month: 'long', year: 'numeric', timeZone: 'UTC' }).format(new Date(Date.UTC(d.y, d.m - 1, d.d))).toUpperCase();
  }
  const s = String(value ?? '').trim();
  if (!s) return '';
  const m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (m) return new Intl.DateTimeFormat('fr-FR', { weekday: 'long', day: '2-digit', month: 'long', year: 'numeric', timeZone: 'UTC' }).format(new Date(Date.UTC(+m[1], +m[2] - 1, +m[3]))).toUpperCase();
  return s;
}

function mergedValue(ws, row, col) {
  const direct = ws[XLSX.utils.encode_cell({ r: row, c: col })];
  if (direct && direct.v != null && String(direct.v).trim() !== '') return direct.v;
  for (const merge of ws['!merges'] || []) {
    if (row >= merge.s.r && row <= merge.e.r && col >= merge.s.c && col <= merge.e.c) {
      const anchor = ws[XLSX.utils.encode_cell(merge.s)];
      return anchor?.v ?? null;
    }
  }
  return null;
}

function findHeaderRow(ws, range) {
  for (let r = range.s.r; r <= Math.min(range.e.r, range.s.r + 20); r++) {
    const values = [];
    for (let c = range.s.c; c <= range.e.c; c++) values.push(norm(mergedValue(ws, r, c)));
    if (values.some(v => v === 'DATES') && values.some(v => v === 'PROGRAMMES') && values.some(v => v.includes('ADRESSES'))) return r;
  }
  throw new Error('En-têtes DATES / PROGRAMMES / ADRESSES introuvables dans la feuille MAJ.');
}

export function parseCurageWorkbook(workbook) {
  const ws = workbook?.Sheets?.[TARGET_SHEET];
  if (!ws || !ws['!ref']) throw new Error('La feuille « MAJ du 25 novembre » est absente ou vide.');
  const range = XLSX.utils.decode_range(ws['!ref']);
  const headerRow = findHeaderRow(ws, range);
  const headers = [];
  for (let c = range.s.c; c <= range.e.c; c++) headers[c] = norm(mergedValue(ws, headerRow, c));
  const col = (name) => headers.findIndex(h => h === name || h.includes(name));
  const cDate = col('DATES'), cTime = col('HORAIRES'), cCode = col('PROGRAMMES');
  const cName = col('NOM PROGRAMMES'), cAddress = col('ADRESSES'), cTown = col('COMMUNES');
  const cHomes = col('NOMBRE DE LOGEMENTS'), cGuard = col('GARDIENS'), cExtra = col('INFORMATIONS COMPLEMENTAIRES');
  if ([cDate, cCode, cName, cAddress, cHomes].some(c => c < 0)) throw new Error('Colonnes obligatoires manquantes dans la feuille MAJ.');
  const records = [];
  let activeDate = '', activeTime = '', activeTown = '';
  for (let r = headerRow + 1; r <= range.e.r; r++) {
    const rawCode = mergedValue(ws, r, cCode);
    const rawName = mergedValue(ws, r, cName);
    const rawAddress = mergedValue(ws, r, cAddress);
    const rawHomes = mergedValue(ws, r, cHomes);
    if (rawCode == null && rawName == null && rawAddress == null && rawHomes == null) continue;
    const d = cDate >= 0 ? mergedValue(ws, r, cDate) : null;
    const t = cTime >= 0 ? mergedValue(ws, r, cTime) : null;
    const town = cTown >= 0 ? mergedValue(ws, r, cTown) : null;
    if (d != null && String(d).trim()) activeDate = dateLabel(d);
    if (t != null && String(t).trim()) { const slot = cellText({ v: t }); activeTime = norm(slot) === 'JOURNEE' ? '08 H 30 à 16 H 30' : slot; }
    if (town != null && String(town).trim()) activeTown = cellText({ v: town });
    const codeCell = ws[XLSX.utils.encode_cell({ r, c: cCode })];
    const code = codeCell?.w ?? (rawCode == null ? '' : String(rawCode).padStart(4, '0'));
    const name = cellText({ v: rawName });
    const address = cellText({ v: rawAddress });
    const homes = Number(String(rawHomes ?? '').replace(',', '.'));
    if (!name || !address || !Number.isFinite(homes)) continue;
    const rowDate = activeDate || '';
    records.push({
      sourceRow: r + 1,
      code: String(code).trim(),
      residence: name,
      date: rowDate,
      timeSlot: activeTime,
      town: cellText({ v: town }) || activeTown,
      addresses: address.split(/\r?\n/).map(s => s.trim()).filter(Boolean),
      homes,
      guardians: cellText({ v: mergedValue(ws, r, cGuard) }),
      extra: cExtra >= 0 ? cellText({ v: mergedValue(ws, r, cExtra) }) : '',
      noBI: norm(mergedValue(ws, r, 0)) === 'PAS DE BI',
    });
  }
  return records;
}

export function groupCurageAvis(records) {
  const map = new Map();
  for (const row of records) {
    const key = [row.code, norm(row.residence), norm(row.town), norm(row.date)].join('|');
    if (!map.has(key)) map.set(key, { ...row, addresses: [], sourceRows: [], dateRanges: [], _addressSet: new Set(), _dateSet: new Set() });
    const group = map.get(key);
    for (const address of row.addresses) if (!group._addressSet.has(norm(address))) { group._addressSet.add(norm(address)); group.addresses.push(address); }
    group.sourceRows.push(row.sourceRow);
    if (row.date && !group._dateSet.has(row.date)) { group._dateSet.add(row.date); group.dateRanges.push(row.date); }
    group.homes = Math.max(group.homes, row.homes);
  }
  return [...map.values()].map(({ _addressSet, _dateSet, ...item }) => item);
}
