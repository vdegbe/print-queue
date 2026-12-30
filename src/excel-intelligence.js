import * as XLSX from 'xlsx';

const normalize = (value) => String(value ?? '')
  .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
  .toUpperCase().replace(/[^A-Z0-9]+/g, ' ').trim();

const ALIASES = {
  date: ['DATE', 'DATES', 'DATE INTERVENTION', 'JOUR', 'DATE PASSAGE'],
  horaire: ['HORAIRE', 'HORAIRES', 'CRENEAU', 'CRENEAUX', 'CRENEAU HORAIRE', 'PLAGE HORAIRE'],
  programme: ['PROGRAMME', 'PROGRAMMES', 'CODE PROGRAMME', 'N PROGRAMME', 'NO PROGRAMME'],
  residence: ['RESIDENCE', 'RESIDENCES', 'NOM RESIDENCE', 'NOM DE RESIDENCE', 'SITE', 'IMMEUBLE'],
  adresse: ['ADRESSE', 'ADRESSES', 'ADRESSE IMMEUBLE', 'ADRESSES IMMEUBLES', 'ADRESSE INTERVENTION', 'ADRESSE RESIDENCE'],
  commune: ['COMMUNE', 'COMMUNES', 'VILLE', 'VILLES', 'CODE POSTAL COMMUNE', 'CP VILLE'],
  gardien: ['GARDIEN', 'GARDIENS', 'ENTITE', 'ENTITES', 'GARDIENNE', 'CONTACT'],
  logements: ['LOGEMENT', 'LOGEMENTS', 'NB LOGEMENTS', 'NOMBRE DE LOGEMENTS'],
  secteur: ['SECTEUR', 'SECTEURS', 'ZONE', 'ZONES', 'SECTEUR GEOGRAPHIQUE'],
  agence: ['AGENCE', 'AGENCES', 'AGENCE DE GESTION'],
  departement: ['DEPARTEMENT', 'DEPARTEMENTS', 'DPT', 'CODE DEPARTEMENT'],
  technicien: ['TECHNICIEN', 'TECHNICIENS', 'INTERVENANT', 'INTERVENANTS']
};
const REQUIRED = ['date', 'programme', 'adresse'];

function cellText(cell) {
  if (!cell) return '';
  return String(cell.w ?? cell.v ?? '').trim();
}
function scoreHeader(label, aliases) {
  if (!label) return 0;
  if (aliases.includes(label)) return 1;
  return aliases.reduce((best, alias) => {
    const a = normalize(alias), b = normalize(label);
    if (b.length > 4 && (b.includes(a) || a.includes(b))) return Math.max(best, 0.88);
    const tokens = a.split(' ');
    const hit = tokens.filter((token) => b.split(' ').includes(token)).length;
    return Math.max(best, hit / Math.max(tokens.length, b.split(' ').length) * 0.72);
  }, 0);
}

export function recognizeHeader(sheet) {
  if (!sheet?.['!ref']) return null;
  const range = XLSX.utils.decode_range(sheet['!ref']);
  const end = Math.min(range.e.r, range.s.r + 59);
  let best = null;
  for (let r = range.s.r; r <= end; r += 1) {
    const labels = [];
    for (let c = range.s.c; c <= range.e.c; c += 1) {
      const cell = sheet[XLSX.utils.encode_cell({ r, c })];
      labels.push({ col: c, label: normalize(cell?.w ?? cell?.v) });
    }
    const mapping = {};
    let total = 0;
    for (const [field, aliases] of Object.entries(ALIASES)) {
      const matches = labels.map((item) => ({ ...item, score: scoreHeader(item.label, aliases) }))
        .filter((item) => item.score >= 0.68).sort((a, b) => b.score - a.score);
      if (matches.length) {
        mapping[field] = matches[0].col;
        total += matches[0].score;
      }
    }
    const requiredCount = REQUIRED.filter((field) => Number.isInteger(mapping[field])).length;
    const completeness = Object.keys(mapping).length;
    const rank = requiredCount * 10 + completeness + total / 20;
    if (requiredCount === REQUIRED.length && (!best || rank > best.rank)) {
      best = { headerRow: r, mapping, rank, confidence: Math.min(0.99, requiredCount / 3 * 0.55 + completeness / 7 * 0.35 + total / Math.max(1, completeness) * 0.1) };
    }
  }
  return best;
}

function toExcelDate(value) {
  if (value instanceof Date && !Number.isNaN(value.getTime())) return value;
  if (typeof value === 'number') {
    if (typeof XLSX.SSF?.parse_date_code === 'function') {
      const parsed = XLSX.SSF.parse_date_code(value);
      return parsed ? new Date(Date.UTC(parsed.y, parsed.m - 1, parsed.d)) : value;
    }
    return new Date(Date.UTC(1899, 11, 30) + Math.floor(value) * 86400000);
  }
  const text = String(value ?? '').trim();
  let match = text.match(/(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{2,4})/);
  if (match) {
    const year = Number(match[3].length === 2 ? '20' + match[3] : match[3]);
    return new Date(Date.UTC(year, Number(match[2]) - 1, Number(match[1])));
  }
  match = text.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (match) return new Date(Date.UTC(Number(match[1]), Number(match[2]) - 1, Number(match[3])));
  return value;
}
function readValue(sheet, row, col) {
  if (!Number.isInteger(col)) return '';
  const cell = sheet[XLSX.utils.encode_cell({ r: row, c: col })];
  return cell ? (cell.v ?? cell.w ?? '') : '';
}
function compactUnit(value) {
  const normalized = normalize(value).replace(/\\s+/g, '_').replace(/[^A-Z0-9_]/g, '') || 'GENERAL';
  let hash = 2166136261;
  for (let i = 0; i < normalized.length; i += 1) hash = Math.imul(hash ^ normalized.charCodeAt(i), 16777619);
  const suffix = (hash >>> 0).toString(36).toUpperCase().slice(0, 4);
  return (normalized.slice(0, 10).replace(/_+$/, '') || 'UNIT') + '_' + suffix;
}

function inferGroup(fileName, sheetName) {
  const file = normalize(fileName);
  const sheet = normalize(sheetName);
  const agencies = (value) => value.match(/\bA\s?(?:0[1-9]|10)\b/)?.[0]?.replace(/\s/g, '') || '';
  const departments = (value) => value.match(/\b(75|77|78|91|92|93|94|95|58|60)\b/)?.[1] || '';
  const sectors = ['NORD', 'SUD', 'EST', 'OUEST', 'CENTRE'];
  const bailleurs = [
    ['OPH_DRANCY', ['OPH DRANCY', 'DRANCY']], ['1001VIES', ['1001 VIES', '1001VIES']],
    ['EMMAUS', ['EMMAUS']], ['HENEO', ['HENEO']], ['IRP', ['IRP']],
    ['MVH', ['MVH']], ['RIVP', ['RIVP']], ['RLF', ['RLF']],
    ['SEMISE', ['SEMISE']], ['SEQENS', ['SEQENS']], ['SSDH', ['SSDH']],
    ['TMH', ['TMH']], ['VALOPHIS', ['VALOPHIS']], ['BBN', ['BBN']], ['BHP', ['BHP']]
  ];
  const detectBailleur = (value) => bailleurs.find(([, aliases]) => aliases.some((alias) => value.includes(alias)))?.[0] || '';
  const bailleur = detectBailleur(sheet) || detectBailleur(file);
  const agencyCode = agencies(sheet) || agencies(file);
  const agencyName = !agencyCode ? (file.match(/\bAGENCE\s+(?:DE\s+)?([A-Z0-9]+)/)?.[1] || '') : '';
  const agency = agencyCode || (agencyName ? 'AG_' + agencyName : '');
  const department = departments(sheet) || departments(file);
  const sector = sectors.find((v) => new RegExp('\\b' + v + '\\b').test(sheet)) || sectors.find((v) => new RegExp('\\b' + v + '\\b').test(file)) || '';
  const technician = String(sheetName || '').trim();
  const label = [bailleur, agency, department, sector].filter(Boolean).join(' · ') || technician || 'Général';
  const displayLabel = (agency || department || sector) ? label : [bailleur, technician].filter(Boolean).join(' · ') || 'Général';
  const unitParts = agency ? [agency, department, sector].filter(Boolean) : (bailleur === 'RLF' && sector) ? ['SECT', sector] : department ? ['D' + department, sector].filter(Boolean) : sector ? ['SECT', sector] : ['TECH', compactUnit(technician || 'GENERAL')];
  const keyParts = [...(bailleur ? [bailleur] : []), ...unitParts];
  const key = normalize(keyParts.join('_')).replace(/ /g, '_').slice(0, 27) || 'GENERAL';
  return { key, label: displayLabel, agency, department, sector, technician, bailleur };
}
function groupForRow(base, sheet, rowIndex, header) {
  const value = (field) => String(readValue(sheet, rowIndex, header.mapping[field]) ?? '').trim();
  const rawAgency = value('agence');
  const rawDepartment = value('departement');
  const rawSector = value('secteur');
  const rawTechnician = value('technicien');
  const agencyCode = rawAgency.match(/\bA\s?(?:0[1-9]|10)\b/)?.[0]?.replace(/\s/g, '') || '';
  const department = rawDepartment.match(/\b\d{2}\b/)?.[0] || base.department;
  const sectorText = rawSector ? normalize(rawSector).replace(/^SECTEUR\s*/, '') : '';
  const sector = sectorText ? sectorText.replace(/\s+/g, '_').slice(0, 10) : base.sector;
  const agencyText = rawAgency ? normalize(rawAgency).replace(/^AGENCE(?:\s+DE)?\s*/, '').replace(/\s+/g, '_').slice(0, 8) : '';
  const agency = agencyCode || (agencyText ? 'AG_' + agencyText : base.agency);
  const technician = rawTechnician || base.technician;
  const parts = [];
  if (base.bailleur) parts.push(base.bailleur);
  if (agency) parts.push(agency);
  if (base.bailleur === 'RLF' && sector) parts.push('SECT', sector);
  else {
    if (department) parts.push('D' + department);
    if (sector) parts.push('SECT', sector);
  }
  if (!agency && !department && !sector) parts.push('TECH', compactUnit(technician || 'GENERAL'));
  const key = normalize(parts.join('_')).replace(/ /g, '_').slice(0, 27) || 'GENERAL';
  const label = [base.bailleur, agency, department, sector].filter(Boolean).join(' · ') || technician || 'Général';
  const displayLabel = (agency || department || sector) ? label : [base.bailleur, technician].filter(Boolean).join(' · ') || 'Général';
  return { key, label: displayLabel, agency, department, sector, technician, bailleur: base.bailleur };
}

function latestPlanningYear(sheet, header) {
  if (!Number.isInteger(header?.mapping?.date)) return null;
  const range = XLSX.utils.decode_range(sheet['!ref']);
  let currentDate = '';
  let latestYear = null;
  for (let r = header.headerRow + 1; r <= range.e.r; r += 1) {
    const value = readValue(sheet, r, header.mapping.date);
    if (value !== '' && value !== null && value !== undefined) currentDate = value;
    const parsed = toExcelDate(currentDate);
    if (parsed instanceof Date && !Number.isNaN(parsed.getTime())) {
      const year = parsed.getUTCFullYear();
      latestYear = latestYear === null ? year : Math.max(latestYear, year);
    }
  }
  return latestYear;
}

function isLikelyPlanningSheet(name, header, workbook, sheet) {
  if (!header) return false;
  const n = normalize(name);
  if (/REPLANIF|REPLA COPRO|A PLANIFIER|DPGF|CONTACTS?|REFERENTIEL|REPARTITION|SYSTEME|CALENDRIER|ARCHIVE/.test(n)) return false;
  const range = XLSX.utils.decode_range(sheet['!ref']);
  let addresses = 0, dated = 0;
  for (let r = header.headerRow + 1; r <= Math.min(range.e.r, header.headerRow + 35); r += 1) {
    if (readValue(sheet, r, header.mapping.adresse)) addresses += 1;
    if (readValue(sheet, r, header.mapping.date)) dated += 1;
  }
  return addresses > 0 && (dated > 0 || !Number.isInteger(header.mapping.date));
}
function splitAddressByHousing(address, maxPerLine = 4) {
  const text = String(address ?? '').trim();
  // Accepte les identifiants numériques, alphanumériques et bâtiments.
  // Une liste de logements doit être au début de l'adresse.
  const unit = '(?:B[ÂA]T(?:IMENT)?\\s*\\d+[A-Z]?|\\d+[A-Z]?)';
  const pattern = new RegExp('^\\s*(' + unit + '(?:\\s*[,;-]\\s*' + unit + '){4,})\\s+(.+?)\\s*$', 'i');
  const match = text.match(pattern);
  if (!match) return [text];

  const units = match[1].split(/\\s*[,;-]\\s*/).filter(Boolean);
  let street = match[2].trim();

  // Le tiret séparant une liste de bâtiments de la rue peut faire
  // capturer le numéro de voirie comme un logement supplémentaire.
  // Si le suffixe commence par un type de voie, restitue ce numéro à l'adresse.
  const streetType = /^(?:AV(?:ENUE)?|RUE|BD|BOULEVARD|CHEMIN|IMPASSE|ALLEE|PLACE|ROUTE|SQUARE|QUAI|PASSAGE|SENTE|VOIE|RESIDENCE|RÉSIDENCE)\\b/i;
  if (/^B[ÂA]T(?:IMENT)?\\b/i.test(units[0]) && units.length > maxPerLine && /^\\d+$/.test(units[units.length - 1]) && streetType.test(street)) {
    street = units.pop() + ' ' + street;
  }

  if (units.length <= maxPerLine || !street) return [text];
  const chunks = [];
  for (let i = 0; i < units.length; i += maxPerLine) {
    chunks.push(units.slice(i, i + maxPerLine).join('-') + ' ' + street);
  }
  return chunks;
}

export function analyzeWorkbook(workbook, fileName = '') {
  const normalizedFile = normalize(fileName);
  if (/TABLEAU DES REPLANIFICATIONS|TABLEAU RESIDENCES A PLANIFIER/.test(normalizedFile)) {
    throw new Error('Ce classeur est un tableau de replanification ou de résidences à planifier, pas un planning d’interventions directement transformable.');
  }
  const accepted = [];
  const ignored = [];
  // Lorsqu'un bailleur est explicitement présent dans le nom du fichier importé,
  // il est prioritaire sur les noms d'onglets : aucun onglet ne peut injecter
  // un autre bailleur dans les groupes de cette importation.
  const sourceBailleur = inferGroup(fileName, '').bailleur;
  for (const sheetName of workbook.SheetNames) {
    const sheet = workbook.Sheets[sheetName];
    const header = recognizeHeader(sheet);
    if (!isLikelyPlanningSheet(sheetName, header, workbook, sheet)) {
      ignored.push({ sheet: sheetName, reason: 'Structure de planning non reconnue ou aucune adresse détectée.' });
      continue;
    }
    const detectedGroup = inferGroup(fileName, sheetName);
    const group = sourceBailleur ? { ...detectedGroup, bailleur: sourceBailleur } : detectedGroup;
    accepted.push({ sheetName, sheet, header, group });
  }
  if (!accepted.length) {
    throw new Error('Aucune feuille de planning reconnue. Vérifie que le classeur contient les dates, programmes et adresses des interventions.');
  }

  // Un classeur peut contenir plusieurs campagnes historiques dans des onglets
  // conservés d'une année à l'autre. On ne transforme que les onglets datés de
  // l'année de planning la plus récente ; les onglets d'archives sont écartés.
  const datedSheets = accepted.map((item) => ({ ...item, latestYear: latestPlanningYear(item.sheet, item.header) }));
  const currentYear = datedSheets.reduce((max, item) => item.latestYear === null ? max : Math.max(max ?? item.latestYear, item.latestYear), null);
  if (currentYear !== null) {
    for (const item of datedSheets) {
      if (item.latestYear !== currentYear) {
        ignored.push({ sheet: item.sheetName, reason: item.latestYear === null
          ? 'Feuille sans dates d’intervention exploitables, écartée du planning courant.'
          : 'Planning historique écarté : année ' + item.latestYear + ' ; année la plus récente du classeur : ' + currentYear + '.' });
      }
    }
    for (let i = accepted.length - 1; i >= 0; i -= 1) {
      const year = datedSheets[i].latestYear;
      if (year !== currentYear) accepted.splice(i, 1);
    }
  }

  const rows = [];
  const groups = {};
  const usedSheets = [];
  const seen = new Set();
  const duplicateRows = [];
  const warnings = [];
  for (const item of accepted) {
    const { sheet, header, sheetName, group } = item;
    const range = XLSX.utils.decode_range(sheet['!ref']);
    const current = { date: '', horaire: '', programme: '', residence: '', commune: '' };
    let sheetRows = 0;
    for (let r = header.headerRow + 1; r <= range.e.r; r += 1) {
      for (const field of Object.keys(current)) {
        const value = readValue(sheet, r, header.mapping[field]);
        if (value) current[field] = value;
      }
      const address = readValue(sheet, r, header.mapping.adresse);
      if (!address) continue;
      const parsedDate = toExcelDate(current.date);
      const rowGroup = groupForRow(group, sheet, r, header);
      const row = {
        date: parsedDate,
        horaire: String(current.horaire ?? '').trim(),
        programme: String(current.programme ?? '').trim(),
        residence: String(current.residence ?? '').trim(),
        commune: String(current.commune ?? '').trim(),
        desinsectisation: '',
        passage: '',
        adresse: address,
        columnJ: 1,
        sourceSheet: sheetName,
        sourceRow: r + 1,
        groupKey: rowGroup.key,
        groupLabel: rowGroup.label,
        agency: rowGroup.agency,
        department: rowGroup.department,
        sector: rowGroup.sector,
        technician: rowGroup.technician
      };
      const missing = ['date', 'programme', 'adresse'].filter((field) => !row[field]);
      if (missing.length) {
        warnings.push({ sheet: sheetName, row: r + 1, message: 'Champs essentiels manquants : ' + missing.join(', ') + '. Ligne conservée dans le fichier standardisé.' });
      }
      const signature = [row.date, row.horaire, row.programme, row.adresse, row.commune].map(normalize).join('|');
      if (seen.has(signature)) duplicateRows.push({ sheet: sheetName, row: r + 1, address });
      else seen.add(signature);
      const splitRows = splitAddressByHousing(row.adresse).map((adresse) => ({ ...row, adresse }));
      for (const splitRow of splitRows) {
        rows.push(splitRow);
        groups[rowGroup.key] ||= { label: rowGroup.label, rows: [] };
        groups[rowGroup.key].rows.push(splitRow);
        sheetRows += 1;
      }
    }
    if (sheetRows) usedSheets.push(sheetName);
    else ignored.push({ sheet: sheetName, reason: 'Aucune adresse d’intervention détectée après analyse.' });
  }
  if (!rows.length) throw new Error('Aucune intervention exploitable n’a été trouvée dans le classeur.');
  const averageConfidence = accepted.reduce((sum, item) => sum + item.header.confidence, 0) / accepted.length;
  return {
    rows,
    groups,
    sheets: usedSheets,
    ignored,
    duplicateRows,
    warnings,
    confidence: Math.round(averageConfidence * 100),
    type: 'UNIVERSEL',
    groupType: 'UNITE'
  };
}
,'i'));
  if (!match) return [text];
  const units = match[1].split(/\\s*[,;-]\\s*/).filter(Boolean);
  const street = match[2].trim();
  if (units.length <= maxPerLine || !street) return [text];
  const chunks = [];
  for (let i = 0; i < units.length; i += maxPerLine) {
    chunks.push(units.slice(i, i + maxPerLine).join('-') + ' ' + street);
  }
  return chunks;
}

export function analyzeWorkbook(workbook, fileName = '') {
  const normalizedFile = normalize(fileName);
  if (/TABLEAU DES REPLANIFICATIONS|TABLEAU RESIDENCES A PLANIFIER/.test(normalizedFile)) {
    throw new Error('Ce classeur est un tableau de replanification ou de résidences à planifier, pas un planning d’interventions directement transformable.');
  }
  const accepted = [];
  const ignored = [];
  // Lorsqu'un bailleur est explicitement présent dans le nom du fichier importé,
  // il est prioritaire sur les noms d'onglets : aucun onglet ne peut injecter
  // un autre bailleur dans les groupes de cette importation.
  const sourceBailleur = inferGroup(fileName, '').bailleur;
  for (const sheetName of workbook.SheetNames) {
    const sheet = workbook.Sheets[sheetName];
    const header = recognizeHeader(sheet);
    if (!isLikelyPlanningSheet(sheetName, header, workbook, sheet)) {
      ignored.push({ sheet: sheetName, reason: 'Structure de planning non reconnue ou aucune adresse détectée.' });
      continue;
    }
    const detectedGroup = inferGroup(fileName, sheetName);
    const group = sourceBailleur ? { ...detectedGroup, bailleur: sourceBailleur } : detectedGroup;
    accepted.push({ sheetName, sheet, header, group });
  }
  if (!accepted.length) {
    throw new Error('Aucune feuille de planning reconnue. Vérifie que le classeur contient les dates, programmes et adresses des interventions.');
  }

  // Un classeur peut contenir plusieurs campagnes historiques dans des onglets
  // conservés d'une année à l'autre. On ne transforme que les onglets datés de
  // l'année de planning la plus récente ; les onglets d'archives sont écartés.
  const datedSheets = accepted.map((item) => ({ ...item, latestYear: latestPlanningYear(item.sheet, item.header) }));
  const currentYear = datedSheets.reduce((max, item) => item.latestYear === null ? max : Math.max(max ?? item.latestYear, item.latestYear), null);
  if (currentYear !== null) {
    for (const item of datedSheets) {
      if (item.latestYear !== currentYear) {
        ignored.push({ sheet: item.sheetName, reason: item.latestYear === null
          ? 'Feuille sans dates d’intervention exploitables, écartée du planning courant.'
          : 'Planning historique écarté : année ' + item.latestYear + ' ; année la plus récente du classeur : ' + currentYear + '.' });
      }
    }
    for (let i = accepted.length - 1; i >= 0; i -= 1) {
      const year = datedSheets[i].latestYear;
      if (year !== currentYear) accepted.splice(i, 1);
    }
  }

  const rows = [];
  const groups = {};
  const usedSheets = [];
  const seen = new Set();
  const duplicateRows = [];
  const warnings = [];
  for (const item of accepted) {
    const { sheet, header, sheetName, group } = item;
    const range = XLSX.utils.decode_range(sheet['!ref']);
    const current = { date: '', horaire: '', programme: '', residence: '', commune: '' };
    let sheetRows = 0;
    for (let r = header.headerRow + 1; r <= range.e.r; r += 1) {
      for (const field of Object.keys(current)) {
        const value = readValue(sheet, r, header.mapping[field]);
        if (value) current[field] = value;
      }
      const address = readValue(sheet, r, header.mapping.adresse);
      if (!address) continue;
      const parsedDate = toExcelDate(current.date);
      const rowGroup = groupForRow(group, sheet, r, header);
      const row = {
        date: parsedDate,
        horaire: String(current.horaire ?? '').trim(),
        programme: String(current.programme ?? '').trim(),
        residence: String(current.residence ?? '').trim(),
        commune: String(current.commune ?? '').trim(),
        desinsectisation: '',
        passage: '',
        adresse: address,
        columnJ: 1,
        sourceSheet: sheetName,
        sourceRow: r + 1,
        groupKey: rowGroup.key,
        groupLabel: rowGroup.label,
        agency: rowGroup.agency,
        department: rowGroup.department,
        sector: rowGroup.sector,
        technician: rowGroup.technician
      };
      const missing = ['date', 'programme', 'adresse'].filter((field) => !row[field]);
      if (missing.length) {
        warnings.push({ sheet: sheetName, row: r + 1, message: 'Champs essentiels manquants : ' + missing.join(', ') + '. Ligne conservée dans le fichier standardisé.' });
      }
      const signature = [row.date, row.horaire, row.programme, row.adresse, row.commune].map(normalize).join('|');
      if (seen.has(signature)) duplicateRows.push({ sheet: sheetName, row: r + 1, address });
      else seen.add(signature);
      const splitRows = splitAddressByHousing(row.adresse).map((adresse) => ({ ...row, adresse }));
      for (const splitRow of splitRows) {
        rows.push(splitRow);
        groups[rowGroup.key] ||= { label: rowGroup.label, rows: [] };
        groups[rowGroup.key].rows.push(splitRow);
        sheetRows += 1;
      }
    }
    if (sheetRows) usedSheets.push(sheetName);
    else ignored.push({ sheet: sheetName, reason: 'Aucune adresse d’intervention détectée après analyse.' });
  }
  if (!rows.length) throw new Error('Aucune intervention exploitable n’a été trouvée dans le classeur.');
  const averageConfidence = accepted.reduce((sum, item) => sum + item.header.confidence, 0) / accepted.length;
  return {
    rows,
    groups,
    sheets: usedSheets,
    ignored,
    duplicateRows,
    warnings,
    confidence: Math.round(averageConfidence * 100),
    type: 'UNIVERSEL',
    groupType: 'UNITE'
  };
}
