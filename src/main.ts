import { DocumentController } from './app/document';
import { CHART_COMPONENT, createChartComponent } from './charts/chart-view';
import { createShapeComponent, SHAPE_COMPONENT } from './charts/shape-view';
import { createSlicerComponent, SLICER_COMPONENT } from './univer/slicers';
import { createSparklineComponent, SPARKLINE_COMPONENT } from './charts/sparkline-view';
import { setupPwa } from './app/pwa';
import { autoUpdateEnabled } from './app/settings';
import { installShortcuts } from './app/shortcuts';
import { Topbar } from './app/topbar';
import { t } from './i18n';
import { isTauri, secondaryWindowLabel, takeStartupOpens, takeWindowOpen, tauriHandleFromPath } from './io/tauri-files';
import { clearWindowAutosave, useWindowAutosave } from './storage/autosave';
import { setupUniver } from './univer/setup';
import { ICommandService } from '@univerjs/presets';
import './style.css';
import { guardDesktopClose } from './app/confirm';
import { installFallbackFonts } from './app/fonts';
import { showWhatsNewIfUpdated } from './app/whats-new';

const api = setupUniver(document.getElementById('univer')!);
// Le composant graphique doit exister avant le chargement d'un classeur qui en contient.
api.registerComponent(CHART_COMPONENT, createChartComponent(api) as never);
api.registerComponent(SPARKLINE_COMPONENT, createSparklineComponent(api) as never);
api.registerComponent(SHAPE_COMPONENT, createShapeComponent(api) as never);
api.registerComponent(SLICER_COMPONENT, createSlicerComponent(api) as never);

let topbar: Topbar | undefined;
const doc = new DocumentController(api, {
  onStatus: (message, kind) => topbar?.setStatus(message, kind),
  onChange: () => topbar?.refresh(),
});
topbar = new Topbar(document.getElementById('topbar')!, doc);
installShortcuts(doc);
setupPwa(
  doc,
  (msg, kind) => topbar?.setStatus(msg, kind),
  (msg, onAccept) => topbar?.setAction(msg, onAccept),
);

// Accès pour les tests de bout en bout et le débogage.
const commands = (api as unknown as { _injector: { get<T>(id: unknown): T } })._injector.get<{ hasCommand(id: string): boolean }>(ICommandService);
(window as unknown as { grillon: unknown }).grillon = { api, doc, hasCommand: (id: string) => commands.hasCommand(id), showWhatsNewIfUpdated };

/** Les tests de bout en bout posent ce réglage pour travailler directement sur le classeur vide. */
const homeDisabled = (): boolean => {
  try {
    return localStorage.getItem('grillon-no-home') === '1';
  } catch {
    return false;
  }
};

async function start(): Promise<void> {
  await installFallbackFonts();
  const secondary = isTauri() ? secondaryWindowLabel() : null;
  if (secondary) {
    // Fenêtre supplémentaire (Fichier > Nouveau / Ouvrir, double-clic dans le Finder) : un classeur
    // à elle et sa propre sauvegarde de secours ; la restauration reste à la fenêtre principale.
    useWindowAutosave(secondary);
    const path = await takeWindowOpen(secondary);
    if (path) await doc.openHandle(tauriHandleFromPath(path), true);
    else doc.newWorkbook();
  } else {
    let showHome = false;
    if (homeDisabled()) {
      // Mode des tests de bout en bout : comme avant, on reprend d'office la dernière session.
      if (await doc.restore()) topbar?.setStatus(t('status.restored'), 'success');
      else doc.newWorkbook();
    } else {
      // Toujours l'accueil : le travail non enregistré de la dernière session y est proposé (« Reprendre »).
      await doc.startFromHome();
      showHome = true;
    }
    // Application de bureau : fichiers ouverts depuis le Finder (double-clic) avant le démarrage ;
    // les suivants arrivent dans leur propre fenêtre (côté natif).
    if (isTauri()) {
      const opened = await takeStartupOpens();
      for (const path of opened) await doc.openHandle(tauriHandleFromPath(path));
      if (opened.length) showHome = false;
      // Mise à jour : vérification discrète quelques secondes après le démarrage (désactivable dans Paramètres).
      if (autoUpdateEnabled()) setTimeout(() => void doc.checkForUpdates(true), 5000);
    }
    // Rien à reprendre : écran d'accueil, comme Excel (les tests de bout en bout le désactivent).
    if (showHome) void doc.showHome('home', true);
    // Grillon vient d'être mise à jour : ce qui a changé (les tests de bout en bout le désactivent, comme l'accueil).
    if (!homeDisabled()) void showWhatsNewIfUpdated();
  }

  // Ouverture de fichiers par glisser-déposer.
  window.addEventListener('dragover', (e) => e.preventDefault());
  window.addEventListener('drop', async (e) => {
    const file = e.dataTransfer?.files?.[0];
    if (!file) return;
    e.preventDefault();
    if (!(await doc.confirmDiscard())) return;
    await doc.openBytes(file.name, new Uint8Array(await file.arrayBuffer()));
  });

  // Application de bureau : confirmation avant de fermer un classeur non enregistré.
  void guardDesktopClose(() => doc.dirty, () => {
    if (!secondary) return doc.autosaveNow();
    // Fermée volontairement : ses modifications sont abandonnées (la question vient d'être posée).
    doc.stopAutosave();
    return clearWindowAutosave();
  });

  // Dernière sauvegarde automatique avant de quitter.
  window.addEventListener('pagehide', () => void doc.autosaveNow());
  document.addEventListener('visibilitychange', () => {
    if (document.visibilityState === 'hidden') void doc.autosaveNow();
  });
}

void start();
