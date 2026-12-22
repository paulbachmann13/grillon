import { expect, test } from '@playwright/test';
import { gotoApp, waitReady } from './helpers';

test('ce qui est tapé pendant un enregistrement reste « non enregistré »', async ({ page }) => {
  await gotoApp(page);
  const res = await page.evaluate(async () => {
    const { api, doc } = (window as any).grillon;
    const ws = api.getActiveWorkbook().getActiveSheet();
    ws.getRange('A1').setValue('avant');
    let release = () => {};
    const slowDisk = new Promise<void>((r) => (release = r));
    doc.handle = { kind: 'file', name: 'a.xlsx', createWritable: async () => ({ write: () => slowDisk, close: async () => {} }) };
    const saving = doc.save();
    await new Promise((r) => setTimeout(r, 1500));
    ws.getRange('A2').setValue('pendant');
    release();
    await saving;
    const during = doc.dirty;
    await doc.save();
    return { during, after: doc.dirty };
  });
  expect(res).toEqual({ during: true, after: false });
});

test('après une reprise, Grillon avertit toujours avant d’écraser un fichier qu’elle ne garde pas en entier', async ({ page }) => {
  await gotoApp(page);
  await page.evaluate(async () => {
    const { api, doc } = (window as any).grillon;
    api.getActiveWorkbook().getActiveSheet().getRange('A1').setValue('x');
    doc.losses = ['macros'];
    await doc.autosaveNow();
  });
  await page.reload();
  await waitReady(page);
  expect(await page.evaluate(() => (window as any).grillon.doc.losses)).toEqual(['macros']);
});

test('application de bureau : le travail d’une fenêtre supplémentaire arrêtée net est proposé au démarrage suivant', async ({ page }) => {
  await page.addInitScript(() => {
    (window as any).__TAURI_INTERNALS__ = {
      metadata: { currentWindow: { label: 'main' }, currentWebview: { windowLabel: 'main', label: 'main' } },
      transformCallback: () => 0,
      unregisterCallback: () => {},
      convertFileSrc: (p: string) => p,
      invoke: async (cmd: string) => (cmd === 'take_pending_opens' ? [] : null),
    };
  });
  const type = (text: string) =>
    page.evaluate(async (v) => {
      const { api, doc } = (window as any).grillon;
      api.getActiveWorkbook().getActiveSheet().getRange('A1').setValue(v);
      await doc.autosaveNow();
    }, text);
  const drafts = () => page.evaluate(async () => (await (window as any).grillon.doc.draftsInfo()).length);

  await page.goto('./?w=doc-1');
  await waitReady(page);
  await type('fenêtre 2');
  await page.goto('./'); // Grillon redémarre
  await waitReady(page);
  await expect.poll(drafts).toBe(1);
  await page.evaluate(async () => {
    const { doc } = (window as any).grillon;
    await doc.resumeDraft((await doc.draftsInfo())[0].id);
  });
  expect(await page.evaluate(() => (window as any).grillon.api.getActiveWorkbook().getActiveSheet().getRange('A1').getValue())).toBe('fenêtre 2');
});
