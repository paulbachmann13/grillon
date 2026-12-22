import { expect, test, type Page } from '@playwright/test';
import JSZip from 'jszip';
import type { ChartSpec } from '../../src/charts/spec';
import { exportXlsx } from '../../src/io/xlsx/export';
import { chartWorkbook } from '../fixtures/charts';
import { gotoApp } from './helpers';

/** Balise piégée : si elle devient du vrai HTML, on la retrouve dans la page (et son code s'exécuterait). */
const TRAP = '<img src=x class=piege onerror=window.top.__pwned=1>';

async function trappedWorkbook(): Promise<Uint8Array> {
  const specs = (['waterfall', 'funnel', 'histogram', 'boxWhisker', 'pie', 'column'] as const).map(
    (type) => ({ version: 1, type, title: TRAP, legend: 'bottom', series: [{ nameRef: 'Feuil1!$B$1', categoriesRef: 'Feuil1!$A$2:$A$4', valuesRef: 'Feuil1!$B$2:$B$4' }] }) as unknown as ChartSpec,
  );
  const wb = chartWorkbook(specs);
  const sheet = Object.values(wb.sheets)[0] as unknown as { name: string; cellData: Record<number, Record<number, unknown>> };
  sheet.name = 'Feuil1';
  for (const row of [1, 2, 3]) sheet.cellData[row]![0] = { v: TRAP, t: 1 };
  sheet.cellData[0]![1] = { v: TRAP, t: 1 };
  sheet.cellData[5] = { 0: { v: TRAP, t: 1, s: { ff: `A">${TRAP}` } } };
  const zip = await JSZip.loadAsync(await exportXlsx(wb));
  const path = 'xl/worksheets/sheet1.xml';
  const xml = (await zip.file(path)!.async('string')).replace(/<headerFooter[\s\S]*?<\/headerFooter>/, '');
  const header = `</style>${TRAP}`.replace(/</g, '&lt;').replace(/>/g, '&gt;');
  zip.file(path, xml.replace('<drawing ', `<headerFooter><oddHeader>&amp;C${header}</oddHeader></headerFooter><drawing `));
  return zip.generateAsync({ type: 'uint8array' });
}

const open = (page: Page, name: string, bytes: Uint8Array) =>
  page.evaluate(
    async ([n, s]) => (window as any).grillon.doc.openBytes(n, Uint8Array.from(atob(s!), (c) => c.charCodeAt(0))),
    [name, Buffer.from(bytes).toString('base64')],
  );
const traps = (page: Page) => page.evaluate(() => document.querySelectorAll('.piege').length + ((window as any).__pwned ? 1000 : 0));

test('un classeur piégé ne met pas de HTML dans la page : infobulles des graphiques et aperçu avant impression', async ({ page }) => {
  await page.setViewportSize({ width: 1500, height: 1200 });
  await gotoApp(page);
  await open(page, 'piege.xlsx', await trappedWorkbook());
  const charts = page.locator('.g-chart-canvas');
  await expect(charts.first()).toBeVisible();
  await page.waitForTimeout(1000);
  let tooltips = 0;
  for (let i = 0; i < (await charts.count()); i++) {
    const b = await charts.nth(i).boundingBox();
    if (!b) continue;
    for (let x = 0.1; x < 1; x += 0.1) {
      for (const y of [0.4, 0.6, 0.8]) {
        await page.mouse.move(b.x + b.width * x, b.y + b.height * y);
        tooltips += await page.getByText('<img src=x class=piege').count();
      }
    }
    expect(await traps(page), `graphique ${i}`).toBe(0);
  }
  // Le texte piégé s'est bien affiché, tel quel (sinon le test ne prouverait rien).
  expect(tooltips).toBeGreaterThan(0);

  await page.keyboard.press('ControlOrMeta+p');
  const frame = page.getByTestId('print-preview').locator('iframe');
  await expect(frame).toBeVisible();
  await expect(frame.contentFrame().locator('td').filter({ hasText: 'class=piege' }).first()).toBeAttached();
  await expect(frame.contentFrame().locator('.piege')).toHaveCount(0);
  expect(await traps(page)).toBe(0);
});

test('barrière de la page : ni code ajouté, ni chargement ou envoi vers un autre site', async ({ page }) => {
  await gotoApp(page);
  const res = await page.evaluate(async () => {
    const blocked = new Set<string>();
    document.addEventListener('securitypolicyviolation', (e) => blocked.add(e.effectiveDirective.replace(/-(attr|elem)$/, '')));
    const div = document.createElement('div');
    div.innerHTML = '<img src="data:,x" onerror="window.__pwned=1"><img src="https://exemple.invalid/a.png">';
    document.body.append(div);
    const sent = await fetch('https://exemple.invalid/').then(() => true, () => false);
    await new Promise((r) => setTimeout(r, 500));
    return { pwned: (window as any).__pwned ?? 0, sent, blocked: [...blocked].sort() };
  });
  expect(res).toEqual({ pwned: 0, sent: false, blocked: ['connect-src', 'img-src', 'script-src'] });
});
