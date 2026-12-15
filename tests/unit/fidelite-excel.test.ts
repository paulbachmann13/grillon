import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { readDataValidations } from '../../src/io/xlsx/data-validation';
import { importXlsx } from '../../src/io/xlsx/import';
import { detectLosses } from '../../src/io/xlsx/losses';

describe('affichage fidèle à Excel à l’ouverture', () => {
  it('liste prise dans des cellules : pas de couleur (sinon le premier choix s’affiche en noir), flèche sans pastille', () => {
    const [rule] = readDataValidations('<worksheet><dataValidations count="1"><dataValidation type="list" sqref="A1"><formula1>$M$17:$M$23</formula1></dataValidation></dataValidations></worksheet>', 's');
    expect(rule.formula1).toBe('=$M$17:$M$23');
    expect(rule.formula2).toBeUndefined();
    expect(rule.renderMode).toBe(1);
  });

  it('date « système » en jj/mm/aaaa, note enrichie à la police de la cellule, en-tête de tableau coloré écrit en noir', async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('F');
    ws.getCell('A1').value = new Date(Date.UTC(2026, 11, 13));
    ws.getCell('A1').numFmt = 'mm-dd-yy';
    ws.getCell('B1').value = { richText: [{ text: 'petit ' }, { text: 'gras', font: { bold: true, size: 6 } }] };
    ws.getCell('B1').font = { size: 6, name: 'Arial' };
    ws.addTable({ name: 'T', ref: 'A3', headerRow: true, columns: [{ name: 'a' }, { name: 'b' }], rows: [[1, 2]] });
    ws.getCell('A3').style = { font: { bold: true, name: 'Arial' }, fill: { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFE699' } } };
    ws.getCell('B3').style = { font: { bold: true, name: 'Arial' }, fill: { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1F3864' } } };
    const data = await importXlsx(new Uint8Array(await wb.xlsx.writeBuffer()));
    const sheet = data.sheets[data.sheetOrder[0]];
    const style = (r: number, c: number) => data.styles[sheet.cellData![r][c].s as string]!;
    expect(style(0, 0).n?.pattern).toBe('dd/mm/yyyy');
    const runs = (sheet.cellData![0][1].p as unknown as { body: { textRuns: { st: number; ts: { fs?: number } }[] } }).body.textRuns;
    expect(runs.map((r) => [r.st, r.ts.fs])).toEqual([[0, 6], [6, 6]]);
    expect(style(2, 0).cl).toEqual({ rgb: '#000000' });
    // Sur un fond sombre, le texte blanc du style de tableau reste.
    expect(style(2, 1)?.cl).toBeUndefined();
  });

  it('prévient quand des bulles d’aide seules ou des liens vers d’autres classeurs seraient perdus', async () => {
    const zip = new JSZip();
    zip.file('xl/worksheets/sheet1.xml', '<worksheet><dataValidations><dataValidation allowBlank="1" showInputMessage="1" prompt="aide" sqref="A1"/></dataValidations></worksheet>');
    zip.file('xl/externalLinks/externalLink1.xml', '<externalLink/>');
    expect(await detectLosses(await zip.generateAsync({ type: 'uint8array' }))).toEqual(['inputMessages', 'externalLinks']);
    const list = new JSZip();
    list.file('xl/worksheets/sheet1.xml', '<worksheet><dataValidations><dataValidation type="list" prompt="choisir" sqref="A1"><formula1>"a,b"</formula1></dataValidation></dataValidations></worksheet>');
    expect(await detectLosses(await list.generateAsync({ type: 'uint8array' }))).toEqual([]);
  });
});

describe('feuille qui annonce un dessin absent du fichier', () => {
  it('s’ouvre quand même (sans les images) au lieu de « n.anchors »', async () => {
    const wb = new ExcelJS.Workbook();
    wb.addWorksheet('F').getCell('A1').value = 42;
    const zip = await JSZip.loadAsync(new Uint8Array(await wb.xlsx.writeBuffer()));
    const sheetPath = 'xl/worksheets/sheet1.xml';
    let xml = await zip.file(sheetPath)!.async('string');
    xml = xml.replace('</worksheet>', '<drawing r:id="rId9"/></worksheet>');
    zip.file(sheetPath, xml);
    zip.file('xl/worksheets/_rels/sheet1.xml.rels', '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing7.xml"/></Relationships>');
    const data = await importXlsx(await zip.generateAsync({ type: 'uint8array' }));
    const sheet = data.sheets[data.sheetOrder[0]];
    expect(sheet.cellData![0][0].v).toBe(42);
  });
});
