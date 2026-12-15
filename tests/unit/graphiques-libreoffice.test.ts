import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { formatNumberPattern } from '../../src/charts/format';
import { buildEChartsOption, type ChartSpec } from '../../src/charts/spec';
import { exportXlsx } from '../../src/io/xlsx/export';
import { importXlsx } from '../../src/io/xlsx/import';
import type { IWorkbookData } from '../../src/model/univer-types';
import { chartWorkbook, SCATTER } from '../fixtures/charts';

function chartsOf(wb: IWorkbookData): ChartSpec[] {
  const res = JSON.parse(wb.resources!.find((r) => r.name === 'SHEET_DRAWING_PLUGIN')!.data);
  const sheet = Object.values(res)[0] as { data: Record<string, { data: { spec: ChartSpec } }>; order: string[] };
  return sheet.order.map((id) => sheet.data[id]).filter((d) => d.data?.spec).map((d) => d.data.spec);
}

describe('graphiques écrits par d’autres logiciels (LibreOffice…)', () => {
  it('axe en heures : « hh:mm » donne des heures, pas le code du format', () => {
    expect(formatNumberPattern(46371.4375, 'hh:mm')).toBe('10:30');
    expect(formatNumberPattern(46371.5, 'dd/mm/yyyy')).toBe('15/12/2026');
    expect(formatNumberPattern(1234.5, '#,##0.0')).toMatch(/^1\s234,5$/);
  });

  it('nom de série écrit entre guillemets (<c:f>"T_CEM (gaz)"</c:f>) : lu comme un texte, pas comme une cellule', async () => {
    const zip = await JSZip.loadAsync(await exportXlsx(chartWorkbook([SCATTER])));
    const path = Object.keys(zip.files).find((n) => /^xl\/charts\/chart\d+\.xml$/.test(n))!;
    const xml = (await zip.file(path)!.async('string')).replace(/<c:tx>.*?<\/c:tx>/s, '<c:tx><c:strRef><c:f>&quot;T_CEM (gaz)&quot;</c:f></c:strRef></c:tx>');
    zip.file(path, xml);
    const [spec] = chartsOf(await importXlsx(await zip.generateAsync({ type: 'uint8array' })));
    expect(spec.series[0].name).toBe('T_CEM (gaz)');
    expect(spec.series[0].nameRef).toBeUndefined();
  });

  it('titre de l’axe du bas : sous les graduations et place laissée avant la légende', () => {
    const spec: ChartSpec = { ...SCATTER, legend: 'bottom', xAxisTitle: 'Heure', series: [{ ...SCATTER.series[0], name: 'A' }] };
    const option = buildEChartsOption(spec, [{ spec: spec.series[0], name: 'A', categories: [1, 2], values: [3, 4] }] as never, false) as { grid: { bottom: number }; xAxis: { nameGap: number } };
    expect(option.xAxis.nameGap).toBe(30);
    expect(option.grid.bottom).toBeGreaterThan(12 + 30);
  });
});
