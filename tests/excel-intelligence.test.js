import test from 'node:test';
import assert from 'node:assert/strict';
import * as XLSX from 'xlsx';
import { analyzeWorkbook } from '../src/excel-intelligence.js';

function planningSheet(rows) {
  return XLSX.utils.aoa_to_sheet([
    ['Planning des interventions'],
    [],
    [],
    ['DATE', 'HORAIRE', 'PROGRAMME', 'RESIDENCE', 'ADRESSES IMMEUBLES', 'COMMUNES', 'AGENCE', 'SECTEUR'],
    ...rows
  ]);
}

function workbook(entries) {
  const wb = XLSX.utils.book_new();
  for (const [name, sheet] of entries) XLSX.utils.book_append_sheet(wb, sheet, name);
  return wb;
}

test('reconnaît les colonnes déplacées, A10 et les secteurs, conserve les dates anciennes et les doublons', () => {
  const recent = new Date(Date.UTC(2026, 2, 10));
  const sourceRow = [recent, 'MATIN', '4315', 'Résidence A', '1 rue du Test', '94290 VILLENEUVE', 'A10', 'NORD'];
  const secondAddress = [null, null, null, null, '2 rue du Test', null, null, null];
  const oldRow = ['LUNDI 11/10/2021', 'MATIN', '4315', 'Résidence A', '3 rue du Test', '94290 VILLENEUVE', 'A10', 'NORD'];
  const wb = workbook([
    ['A10 - NORD', planningSheet([sourceRow, secondAddress, oldRow])],
    ['A10 - NORD copie', planningSheet([sourceRow])]
  ]);

  const result = analyzeWorkbook(wb, 'Planning VALOPHIS.xlsx');

  assert.equal(result.rows.length, 4);
  assert.equal(result.duplicateRows.length, 1);
  assert.equal(result.groups.VALOPHIS_A10_SECT_NORD.rows.length, 4);
  assert.ok(result.rows.some((row) => row.adresse === '3 rue du Test' && row.date instanceof Date && row.date.getUTCFullYear() === 2021));
  assert.ok(result.rows.every((row) => row.date instanceof Date));
});

test('conserve les regroupements RLF Nord et Sud sans les fractionner par département', () => {
  const d = new Date(Date.UTC(2026, 3, 5));
  const north = planningSheet([[d, 'MATIN', '100', 'Résidence Nord', '1 rue Nord', '75000 PARIS', '', 'NORD']]);
  const south = planningSheet([[d, 'MATIN', '200', 'Résidence Sud', '2 rue Sud', '91000 EVRY', '', 'SUD']]);
  const wb = workbook([['ALAIN - 75 NORD', north], ['ATHAF - 91 SUD', south]]);

  const result = analyzeWorkbook(wb, 'Planning RLF.xlsx');

  assert.deepEqual(Object.keys(result.groups).sort(), ['RLF_SECT_NORD', 'RLF_SECT_SUD']);
});

test('refuse une feuille sans colonne Date, Programme et Adresse', () => {
  const valid = planningSheet([[new Date(Date.UTC(2026, 0, 5)), 'MATIN', '123', 'Résidence', '1 rue Test', '75000 PARIS', '', '']]);
  const invalid = XLSX.utils.aoa_to_sheet([
    ['Code programme', 'Résidence', 'Adresse Intervention'],
    ['123', 'Résidence', '1 rue Test']
  ]);
  const wb = workbook([['Planning', valid], ['Feuil2', invalid]]);

  const result = analyzeWorkbook(wb, 'Planning SEMISE.xlsx');

  assert.deepEqual(result.sheets, ['Planning']);
  assert.ok(result.ignored.some((item) => item.sheet === 'Feuil2'));
});
