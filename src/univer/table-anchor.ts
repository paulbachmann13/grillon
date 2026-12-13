/**
 * Étiquette des tableaux d'Univer (nom + menu), dessinée au-dessus de l'en-tête : elle cachait la ligne du dessus.
 * Comme les outils de tableau d'Excel, on ne la montre que si la cellule active est dans le tableau.
 */
import { IRenderManagerService } from '@univerjs/engine-render';
import type { FUniver } from '@univerjs/presets';

interface AnchorItem {
  range: { startRow: number; endRow: number; startColumn: number; endColumn: number };
}

interface AnchorShape {
  setItems(items: AnchorItem[]): void;
  getAnchorRegion?: unknown;
  setOpenedMenuTableId?: unknown;
}

const patched = new WeakSet<object>();

export function installTableAnchor(api: FUniver): void {
  const injector = (api as unknown as { _injector: { get<T>(id: unknown): T } })._injector;
  const patch = () => {
    const workbook = api.getActiveWorkbook();
    if (!workbook) return;
    const render = injector.get<{ getRenderUnitById(id: string): { scene: { getAllObjects(): unknown[] } } | null | undefined }>(IRenderManagerService).getRenderUnitById(workbook.getId());
    const shape = render?.scene.getAllObjects().find((o) => !!(o as AnchorShape).getAnchorRegion && !!(o as AnchorShape).setOpenedMenuTableId) as AnchorShape | undefined;
    if (!shape || patched.has(shape)) return;
    patched.add(shape);
    const original = shape.setItems.bind(shape);
    let all: AnchorItem[] = [];
    const visible = () => {
      const cell = api.getActiveWorkbook()?.getActiveSheet()?.getSelection()?.getCurrentCell();
      if (!cell) return [];
      return all.filter(({ range }) => cell.actualRow >= range.startRow && cell.actualRow <= range.endRow && cell.actualColumn >= range.startColumn && cell.actualColumn <= range.endColumn);
    };
    shape.setItems = (items) => {
      all = items;
      original(visible());
    };
    original([]);
  };
  // La forme est créée avec le premier rendu de la feuille, puis redessinée à chaque sélection.
  api.addEvent(api.Event.BeforeCommandExecute, patch);
  api.addEvent(api.Event.CommandExecuted, patch);
}
