import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import * as XLSX from 'xlsx';
import { isLegacyKind, legacyToXlsx, sniffSpreadsheet } from '../../src/io/legacy';
import { importXlsx } from '../../src/io/xlsx/import';
import { exportXlsx } from '../../src/io/xlsx/export';
import { cellAt, sheetByName } from './helpers';

/** Petit classeur écrit par SheetJS dans un ancien format. */
function legacyFile(bookType: 'biff8' | 'ods' | 'xlml' | 'html'): Uint8Array {
  const ws = XLSX.utils.aoa_to_sheet([
    ['Élève', 'Note 1', 'Note 2', 'Moyenne'],
    ['Léa', 12, 15, null],
    ['Tom', 9.5, 14, null],
  ]);
  ws['D2'] = { t: 'n', f: 'AVERAGE(B2:C2)', v: 13.5 };
  ws['D3'] = { t: 'n', f: 'AVERAGE(B3:C3)', v: 11.75 };
  ws['E1'] = { t: 'n', v: 45658, z: 'dd/mm/yyyy' };
  ws['!ref'] = 'A1:E3';
  ws['!merges'] = [{ s: { r: 4, c: 0 }, e: { r: 4, c: 2 } }];
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Notes');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['Seconde']]), 'Autre');
  return new Uint8Array(XLSX.write(wb, { type: 'array', bookType }) as ArrayBuffer);
}

const text = (s: string) => new TextEncoder().encode(s);

describe('anciens formats', () => {
  it('reconnaît le contenu, pas l’extension', async () => {
    expect(sniffSpreadsheet(legacyFile('biff8'))).toBe('xls');
    expect(sniffSpreadsheet(legacyFile('ods'))).toBe('ods');
    expect(sniffSpreadsheet(legacyFile('xlml'))).toBe('xml2003');
    expect(sniffSpreadsheet(text('<html><body><table><tr><td>1</td></tr></table></body></html>'))).toBe('html');
    expect(sniffSpreadsheet(text('﻿<table border=1><tr><td>a</td></tr></table>'))).toBe('html');
    expect(sniffSpreadsheet(text('Date;Libellé;Montant\n01/02/2025;Courses;-45,20\n'))).toBe('text');
    expect(sniffSpreadsheet(new Uint8Array(0))).toBe('unknown');
    const xlsx = await exportXlsx(await importXlsx(await legacyToXlsx(legacyFile('biff8'))));
    expect(sniffSpreadsheet(xlsx)).toBe('xlsx');
    expect(isLegacyKind('xlsx')).toBe(false);
    expect(isLegacyKind('text')).toBe(false);
    expect(isLegacyKind('ods')).toBe(true);
  });

  for (const type of ['biff8', 'ods', 'xlml'] as const) {
    it(`ouvre un fichier ${type} : valeurs, formules, dates, feuilles`, async () => {
      const wb = await importXlsx(await legacyToXlsx(legacyFile(type)));
      expect(wb.sheetOrder.map((id) => wb.sheets[id].name)).toEqual(['Notes', 'Autre']);
      expect(cellAt(wb, 'Notes', 'A2')?.v).toBe('Léa');
      expect(cellAt(wb, 'Notes', 'B3')?.v).toBe(9.5);
      // SheetJS n'écrit pas les formules en .xls : vérifiées sur un vrai fichier plus bas.
      if (type !== 'biff8') expect(String(cellAt(wb, 'Notes', 'D2')?.f).toUpperCase()).toBe('=AVERAGE(B2:C2)');
      expect(cellAt(wb, 'Notes', 'E1')?.v).toBe(45658);
      expect(cellAt(wb, 'Autre', 'A1')?.v).toBe('Seconde');
    });
  }

  it('ouvre de vrais .xls d’Excel : formule et format de date', async () => {
    const read = (f: string) => new Uint8Array(readFileSync(new URL(`../fixtures/legacy/${f}`, import.meta.url)));
    const withFormula = await importXlsx(await legacyToXlsx(read('SimpleWithFormula.xls')));
    expect(String(cellAt(withFormula, 'Sheet1', 'A3')?.f).toUpperCase()).toBe('=CONCATENATE(A1,A2)');
    expect(cellAt(withFormula, 'Sheet1', 'A3')?.v).toBe('replacemereplaceme');
    const dates = await importXlsx(await legacyToXlsx(read('DateFormats.xls')));
    expect(cellAt(dates, 'Sheet1', 'B1')?.v).toBe(39304);
    const s = cellAt(dates, 'Sheet1', 'B1')?.s;
    const style = typeof s === 'string' ? dates.styles[s] : s;
    expect(style?.n?.pattern).toMatch(/mmm/);
  });

  it('garde les fusions d’un .xls', async () => {
    const wb = await importXlsx(await legacyToXlsx(legacyFile('biff8')));
    expect(sheetByName(wb, 'Notes').mergeData).toEqual([expect.objectContaining({ startRow: 4, startColumn: 0, endRow: 4, endColumn: 2 })]);
  });

  it('ouvre un faux .xls qui est une page HTML (export de banque)', async () => {
    const html = text('<html><head><meta charset="utf-8"></head><body><table><tr><th>Date</th><th>Montant</th></tr><tr><td>Courses</td><td>45.2</td></tr></table></body></html>');
    const wb = await importXlsx(await legacyToXlsx(html));
    const first = wb.sheets[wb.sheetOrder[0]];
    expect(first.cellData?.[0]?.[0]?.v).toBe('Date');
    expect(first.cellData?.[1]?.[0]?.v).toBe('Courses');
  });

  it('page HTML : nombres, pourcentages, euros et dates lus à la française, accents gardés', async () => {
    const cells = ['45,20', '-1 234,56', '01/02/2025', '12,5%', '00123', '-45,20 €', 'Énergie', '=1+1'];
    const page = `<html><head><meta charset="windows-1252"></head><body><table><tr>${cells.map((c) => `<td>${c.replace('€', '&euro;')}</td>`).join('')}</tr></table></body></html>`;
    const wb = await importXlsx(await legacyToXlsx(new Uint8Array(Buffer.from(page, 'latin1'))));
    const row = wb.sheets[wb.sheetOrder[0]].cellData![0]!;
    expect(cells.map((_, i) => row[i]?.v)).toEqual([45.2, -1234.56, 45689, 0.125, '00123', -45.2, 'Énergie', '=1+1']);
    expect(row[7]?.f).toBeFalsy();
  });

  it('refuse proprement un fichier illisible', async () => {
    await expect(legacyToXlsx(new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 1, 2, 3]))).rejects.toThrow();
  });
});
