import { expect, test, type Page } from '@playwright/test';
import { gotoApp } from './helpers';

async function active(page: Page): Promise<[number, number]> {
  return page.evaluate(`(() => { const r = window.grillon.api.getActiveWorkbook().getActiveSheet().getSelection().getActiveRange(); return [r.getRow(), r.getColumn()]; })()`) as Promise<[number, number]>;
}

test('les flèches s\'arrêtent au bord de la feuille (pas de saut de l\'autre côté)', async ({ page }) => {
  await gotoApp(page);
  const box = (await page.locator('canvas[id^="univer-sheet-main-canvas"]').boundingBox())!;
  await page.mouse.click(box.x + 600, box.y + 400);
  await page.waitForTimeout(300);
  await page.evaluate(`window.grillon.api.getActiveWorkbook().setActiveRange(window.grillon.api.getActiveWorkbook().getActiveSheet().getRange(0, 0));`);
  await page.waitForTimeout(200);
  await page.keyboard.press('ArrowLeft');
  await page.waitForTimeout(200);
  expect(await active(page)).toEqual([0, 0]);
  await page.keyboard.press('ArrowUp');
  await page.waitForTimeout(200);
  expect(await active(page)).toEqual([0, 0]);
  await page.keyboard.press('Shift+Tab');
  await page.waitForTimeout(200);
  expect(await active(page)).toEqual([0, 0]);
});
