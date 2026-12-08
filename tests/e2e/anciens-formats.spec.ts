import { join } from 'node:path';
import { expect, test } from '@playwright/test';
import { display, gotoApp, useFallbackFilePickers } from './helpers';

const LEGACY = join(import.meta.dirname, '..', 'fixtures', 'legacy');

async function open(page: import('@playwright/test').Page, files: Parameters<import('@playwright/test').FileChooser['setFiles']>[0]) {
  const chooser = page.waitForEvent('filechooser');
  await page.getByTestId('file-menu').click();
  await page.getByTestId('file-open').click();
  await (await chooser).setFiles(files);
}

test('ouvrir un .xls d’Excel 97-2003 : formules et dates gardées, enregistré en .xlsx', async ({ page }) => {
  await useFallbackFilePickers(page);
  await gotoApp(page);
  await open(page, join(LEGACY, 'SimpleWithFormula.xls'));
  await expect(page.getByTestId('doc-title')).toHaveText(/^SimpleWithFormula/, { timeout: 60_000 });
  await expect(page.getByText('a été converti')).toBeVisible();
  expect(await display(page, 'A3')).toBe('replacemereplaceme');
  // Le nom proposé est .xlsx : l'original .xls n'est jamais réécrit.
  const download = page.waitForEvent('download');
  await page.evaluate(`void window.grillon.doc.save(); 0`);
  expect((await download).suggestedFilename()).toBe('SimpleWithFormula.xlsx');
});

test('un faux .xls (page HTML d’une banque) s’ouvre comme un tableau', async ({ page }) => {
  await useFallbackFilePickers(page);
  await gotoApp(page);
  const html = '<html><head><meta charset="utf-8"></head><body><table><tr><td>Opération</td><td>Montant</td></tr><tr><td>Boulangerie</td><td>4.5</td></tr></table></body></html>';
  await open(page, { name: 'releve.xls', mimeType: 'application/vnd.ms-excel', buffer: Buffer.from(html) });
  await expect(page.getByTestId('doc-title')).toHaveText(/^releve/, { timeout: 60_000 });
  expect(await display(page, 'A2')).toBe('Boulangerie');
});

test('un faux .xls qui est un CSV passe par l’aperçu d’import', async ({ page }) => {
  await useFallbackFilePickers(page);
  await gotoApp(page);
  await open(page, { name: 'export.xls', mimeType: 'application/vnd.ms-excel', buffer: Buffer.from('Date;Libellé;Montant\n01/02/2025;Courses;-45,20\n') });
  await expect(page.getByTestId('dialog-csv')).toBeVisible();
});
