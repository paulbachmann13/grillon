import { describe, expect, it } from 'vitest';
import { cellText, type Grid } from '../../src/data/cells';
import { computePivot, distinctValues, excelSerialToDate } from '../../src/data/pivot';

const g = (rows: (string | number | null)[][]): Grid => rows.map((r) => r.map((v) => (v === null ? null : { v, t: typeof v === 'number' ? 2 : 1 })));
const texts = (grid: Grid) => grid.map((r) => r.map((c) => cellText(c)));

const data = g([
  ['Ville', 'Produit', 'Montant', 'Qté'],
  ['Lyon', 'Café', 10, 1],
  ['Paris', 'Thé', 5, 2],
  ['Lyon', 'Thé', 7, 1],
  ['Lyon', 'Café', 3, 3],
  ['Nîmes', 'Café', 8, 1],
]);

describe('tableau croisé dynamique', () => {
  it('lignes + somme, avec total général', () => {
    const out = computePivot(data, { rows: [0], columns: [], values: [{ col: 2, fn: 'sum' }], filters: [] });
    expect(texts(out)).toEqual([
      ['Étiquettes de lignes', 'Somme de Montant'],
      ['Lyon', '20'],
      ['Nîmes', '8'],
      ['Paris', '5'],
      ['Total général', '33'],
    ]);
  });

  it('lignes × colonnes avec totaux', () => {
    const out = computePivot(data, { rows: [0], columns: [1], values: [{ col: 2, fn: 'sum' }], filters: [] });
    expect(texts(out)).toEqual([
      ['Somme de Montant', 'Café', 'Thé'],
      ['Étiquettes de lignes', '', '', 'Total général'],
      ['Lyon', '13', '7', '20'],
      ['Nîmes', '8', '', '8'],
      ['Paris', '', '5', '5'],
      ['Total général', '21', '12', '33'],
    ]);
  });

  it('plusieurs valeurs (moyenne, nombre, min, max) et filtre', () => {
    const out = computePivot(data, {
      rows: [1],
      columns: [],
      values: [
        { col: 2, fn: 'average' },
        { col: 3, fn: 'count' },
        { col: 2, fn: 'min' },
        { col: 2, fn: 'max' },
      ],
      filters: [{ col: 0, include: ['Lyon'] }],
    });
    expect(texts(out)).toEqual([
      ['Étiquettes de lignes', 'Moyenne de Montant', 'Nombre de Qté', 'Min de Montant', 'Max de Montant'],
      ['Café', '6,5'.replace(',', '.'), '2', '3', '10'],
      ['Thé', '7', '1', '7', '7'],
      ['Total général', '6.666666666666667', '3', '3', '10'],
    ]);
  });

  it('valeurs distinctes pour les filtres', () => {
    expect(distinctValues(data, 0)).toEqual(['Lyon', 'Nîmes', 'Paris']);
  });

  it('pourcentage du total, de la ligne et de la colonne (valeurs et totaux)', () => {
    const totalOut = computePivot(data, { rows: [0], columns: [1], values: [{ col: 2, fn: 'sum', show: 'percentOfTotal' }], filters: [] });
    expect(totalOut[0]?.[0]?.v).toBe('Somme de Montant');
    expect(totalOut[2]?.[1]).toEqual({ v: 13 / 33, t: 2, s: { n: { pattern: '0.00%' } } });
    expect(totalOut[2]?.[3]).toEqual({ v: 20 / 33, t: 2, s: { bl: 1, n: { pattern: '0.00%' } } });
    expect(totalOut[5]?.[1]).toEqual({ v: 21 / 33, t: 2, s: { bl: 1, n: { pattern: '0.00%' } } });
    expect(totalOut[5]?.[3]).toEqual({ v: 1, t: 2, s: { bl: 1, n: { pattern: '0.00%' } } });
    expect(totalOut[3]?.[2]).toBeNull();

    const rowOut = computePivot(data, { rows: [0], columns: [1], values: [{ col: 2, fn: 'sum', show: 'percentOfRow' }], filters: [] });
    expect(rowOut[2]?.[1]).toEqual({ v: 13 / 20, t: 2, s: { n: { pattern: '0.00%' } } });
    expect(rowOut[2]?.[2]).toEqual({ v: 7 / 20, t: 2, s: { n: { pattern: '0.00%' } } });
    expect(rowOut[2]?.[3]).toEqual({ v: 1, t: 2, s: { bl: 1, n: { pattern: '0.00%' } } });
    expect(rowOut[5]?.[1]).toEqual({ v: 21 / 33, t: 2, s: { bl: 1, n: { pattern: '0.00%' } } });

    const colOut = computePivot(data, { rows: [0], columns: [1], values: [{ col: 2, fn: 'sum', show: 'percentOfCol' }], filters: [] });
    expect(colOut[2]?.[1]).toEqual({ v: 13 / 21, t: 2, s: { n: { pattern: '0.00%' } } });
    expect(colOut[2]?.[2]).toEqual({ v: 7 / 12, t: 2, s: { n: { pattern: '0.00%' } } });
    expect(colOut[2]?.[3]).toEqual({ v: 20 / 33, t: 2, s: { bl: 1, n: { pattern: '0.00%' } } });
    expect(colOut[5]?.[1]).toEqual({ v: 1, t: 2, s: { bl: 1, n: { pattern: '0.00%' } } });
    expect(colOut[5]?.[2]).toEqual({ v: 1, t: 2, s: { bl: 1, n: { pattern: '0.00%' } } });
  });

  it('conversion numéro de série Excel (système 1900 et faux 29/02/1900)', () => {
    expect(excelSerialToDate(1)).toEqual({ year: 1900, month: 1, day: 1 });
    expect(excelSerialToDate(59)).toEqual({ year: 1900, month: 2, day: 28 });
    expect(excelSerialToDate(60)).toEqual({ year: 1900, month: 2, day: 29 });
    expect(excelSerialToDate(61)).toEqual({ year: 1900, month: 3, day: 1 });
    expect(excelSerialToDate(45658)).toEqual({ year: 2025, month: 1, day: 1 });
  });

  it('regroupement des dates : années + mois et trimestres (2024-2025) avec totaux', () => {
    const dated = g([
      ['Date', 'Montant'],
      [45616, 10], // 20/11/2024
      [45306, 5],  // 15/01/2024
      [45698, 7],  // 10/02/2025
      [45677, 3],  // 20/01/2025
      [45752, 8],  // 05/04/2025
    ]);
    const ym = computePivot(dated, {
      rows: [0],
      columns: [],
      values: [{ col: 1, fn: 'sum' }],
      filters: [],
      dateGroups: [{ col: 0, units: ['years', 'months'] }],
    });
    expect(texts(ym)).toEqual([
      ['Années', 'Date', 'Somme de Montant'],
      ['2024', 'janv', '5'],
      ['2024', 'nov', '10'],
      ['2025', 'janv', '3'],
      ['2025', 'févr', '7'],
      ['2025', 'avr', '8'],
      ['Total général', '', '33'],
    ]);

    const qtr = computePivot(dated, {
      rows: [],
      columns: [0],
      values: [{ col: 1, fn: 'sum' }],
      filters: [],
      dateGroups: [{ col: 0, units: ['quarters'] }],
    });
    expect(texts(qtr)).toEqual([
      ['Somme de Montant', 'Trim1', 'Trim2', 'Trim4'],
      ['', '', '', '', 'Total général'],
      ['Total général', '15', '8', '10', '33'],
    ]);
  });
});
