# Grillon — consignes pour Claude Code

Grillon est un **tableur local et gratuit**, modelé sur **Excel** (c'est la référence : « le plus proche
possible d'Excel »). PWA + application Mac (Tauri). Interface **en français**.
Dépôt public : paulbachmann13/grillon — site : https://paulbachmann13.github.io/grillon/

## Façon de travailler (préférences de l'utilisateur)

- **Parler français** avec l'utilisateur ; textes de l'interface dans `src/i18n/fr.ts` (jamais en dur ailleurs).
- **Autonomie** : avancer sans poser de questions ; ne demander que si une décision bloque vraiment.
- **Excel est la référence** : s'inspirer du comportement, des noms et des raccourcis d'Excel (pas d'un autre
  logiciel). `docs/EXCEL-COMPARAISON.md` liste les commandes du ruban d'Excel et leur état : c'est la feuille de route.
- **Composants gratuits uniquement**, licences vérifiées (Apache-2.0, MIT…). Jamais de paquet `@univerjs-pro/*`
  (payant) ; HyperFormula exclu (GPLv3).
- Le `CHANGELOG.md` est **lu par l'utilisatrice dans l'application** (fenêtre de mise à jour, Nouveautés, historique) : phrases simples, ce que ça change pour elle, sans jargon (pas de noms de fonctions internes, de commandes ni de fichiers de code). Une entrée `## [X.Y.Z] — AAAA-MM-JJ` pour la version de `package.json` est obligatoire (testée), avec `### Ajouté` / `### Corrigé` / `### Modifié`.
- Après chaque étape : mettre à jour `CHANGELOG.md` et `docs/` (FONCTIONNALITES.md, EXCEL-COMPARAISON.md,
  limites connues), puis un **court résumé avec le lien** du site à l'utilisateur.
- **Commits** : Conventional Commits en français (`feat:`, `fix:`, `docs:`, `ci:`…). Pousser sur `main` :
  la CI déploie sur GitHub Pages si les tests passent.
- Le numéro de version est dans `package.json`, `src-tauri/tauri.conf.json` et `src-tauri/Cargo.toml` (à garder identiques).

## Commandes

```bash
npm install
npm run dev            # http://localhost:5173
npm run typecheck
npm test               # Vitest (tests unitaires, Node)
npm run test:e2e       # Playwright : construit puis sert dist/ ; Chromium + WebKit (iPad)
npm run build          # build de production
npm run tauri dev      # application Mac en développement (Rust requis)
npm run build:mac      # .dmg universel (Mac avec Rust ; sinon via GitHub Actions)
```

Avant de pousser : `npm run typecheck && npm test && npm run test:e2e`.
Les tests e2e tournent sur le **build de production** : un import dynamique de `/src/...` n'y marche pas ;
utiliser `window.grillon.api` et `window.grillon.doc` (exposés par `src/main.ts` pour les tests).
Les tests LibreOffice (`tests/unit/libreoffice.test.ts`) sont ignorés si `soffice` est absent
(`brew install --cask libreoffice` pour les lancer en local) ; ils tournent toujours en CI.

## Architecture (voir docs/ARCHITECTURE.md)

- `src/main.ts` : point d'entrée. `src/app/document.ts` : classeur courant (ouvrir, enregistrer, sauvegarde auto).
- `src/univer/` : configuration d'Univer, ajouts au ruban (`*-ribbon.ts`), protection, plan, format de cellule…
- `src/data/` : **logique pure et testée** (sans DOM) — à privilégier pour toute nouvelle règle métier.
- `src/io/xlsx/` : .xlsx ⇄ modèle Univer (ExcelJS + couche OOXML maison avec JSZip). Sans DOM ni Univer.
- `src/charts/` : graphiques ECharts (+ cascade, entonnoir, histogramme, boîte à moustaches), formes, mini-graphiques.
- `src-tauri/` : application Mac (Tauri 2). `src/io/tauri-files.ts` : fichiers et fenêtres côté JS.
- `tests/unit`, `tests/e2e`, `tests/fixtures`. Chaque fonctionnalité a ses tests, y compris l'aller-retour .xlsx.

## Pièges connus (Univer 1.0.x)

- Les versions d'Univer sont **figées** dans `package.json` (sans `^`) : plusieurs correctifs touchent des services internes. Pour monter de version : changer les 11 paquets `@univerjs/preset*` ensemble, puis lancer tous les tests (surtout `formules-fr`, `tri-filtres`, `excel-reference`).
- Les presets open source seulement. Le moteur de formules est celui d'Univer ; `getFormula().executeFormulas`
  calcule des sous-expressions (utilisé par « Évaluer la formule »).
- Marge du plan : les en-têtes de lignes/colonnes sont agrandis (`setRowHeaderWidth`) ; les boutons sont une
  couche HTML posée sur le canevas (`src/univer/outline-gutter.ts`).
- Protection : `protect()` + `setReadOnly()` bloquent tout, mais l'état n'est pas enregistré dans le snapshot ;
  il est donc gardé dans `sheet.custom.grillon` et réappliqué à l'ouverture. Avec des cellules déverrouillées,
  c'est une garde maison (`installProtectionGuard`, événement `BeforeCommandExecute`) qui protège.
- L'événement `SelectionChanged` ne se déclenche pas pour une sélection programmatique : écouter la commande
  `sheet.operation.set-selections`.
- `sheet.command.set-range-values` fusionne les styles et garde les valeurs ; ne pas écraser `custom.grillon`
  d'une feuille (le fusionner).
- Le calcul manuel met en pause `FormulaCalculationTriggerService` (champs privés) : à revérifier à chaque
  mise à jour d'Univer.
- Formules françaises (`src/univer/french-formulas.ts`) : le classeur garde l'anglais. `next()` des intercepteurs de
  cellule d'Univer ne chaîne pas et l'intercepteur du plugin de formules coupe la chaîne `BEFORE_CELL_EDIT` : on
  enveloppe donc `writeCellInterceptor.fetchThroughInterceptors` (monkeypatch) pour traduire le résultat final ;
  `AFTER_CELL_EDIT` est un intercepteur normal. Autocomplétion et aide : `IDescriptionService` est patché de la même
  façon. À revérifier à chaque mise à jour d'Univer (tests `tests/e2e/formules-fr.spec.ts`).
- Saisie : l'analyse d'Univer (fr) lit « 1.5 » comme 15, « 3/4 » comme le 4 mars et laisse en texte « 1 234,5 », « 31/12 »,
  VRAI. `src/univer/french-entry.ts` (intercepteur `AFTER_CELL_EDIT` prioritaire, logique dans `src/data/french-entry.ts`)
  convertit ces saisies et arrête la chaîne (sinon l'intercepteur des formats relit la valeur). Test : `tests/e2e/saisie.spec.ts`.
- Formules partagées d'Univer : une formule étendue (autoFill, Remplir, collage) n'est portée que par la première cellule du
  groupe (`f` + `si`) ; les autres n'ont que `si` et une valeur. L'export doit les reconstruire (`shiftFormula`,
  `src/data/formula-shift.ts`) sinon elles sont écrites comme des nombres. Tout code qui lit `cell.f` directement doit y penser.
- Tri : Univer réordonne les lignes (`sheet.command.reorder-range`) sans adapter les formules ; `src/univer/sort-formulas.ts`
  ajoute, via `interceptCommand`, les mutations qui décalent chaque formule de sa ligne (comme Excel ; une seule annulation).
- Tri direct (A→Z, Z→A, ruban et menu contextuel) : Univer triait la seule sélection, sans en-tête, et rangeait É après Z.
  `src/univer/sort-ui.ts` annule ces commandes (`BeforeCommandExecute`) et trie le tableau entier avec détection de
  l'en-tête (`src/data/sort-detect.ts`) ; il ajoute une comparaison à la française (`registerCompareFn`). Les commandes
  de tri et de filtre s'enregistrent après le premier rendu : les tests attendent `waitSortFilterReady`. Tests : `tests/e2e/tri-filtres.spec.ts`.
- À l'ouverture, Univer reprend les valeurs enregistrées sans recalculer : `DocumentController.load` lance un calcul complet
  (sinon les formules qui débordent n'affichent que leur 1re valeur). ExcelJS n'écrit pas une ligne sans cellule ni hauteur :
  on donne une hauteur aux lignes masquées. `tests/e2e/persistence.spec.ts` vérifie formules et valeurs après enregistrement.
- Écriture .xlsx : ExcelJS puis post-traitement XML (ordre des éléments : `WORKSHEET_ORDER`). Tableaux croisés,
  mini-graphiques, formes, graphiques chartEx, segments, protection sont écrits à la main.
- Graphiques chartEx : sans parties `style`/`colors` reliées à chaque graphique, Excel supprime tout le dessin ; l'entonnoir
  doit être déclaré `Requires="cx1"` (cx2/cx4 : Excel pour Mac n'affiche que le remplacement).
- Segments (`src/io/xlsx/slicers.ts`) : segment Excel = cache (classeur) + partie de feuille + cadre `sle:slicer`. Un segment de
  plage exige un tableau Excel (créé sans style, retiré à la relecture grâce à l'état gardé dans `customXml/`). Les chronologies
  (pas d'équivalent Excel sur un tableau) ne vivent que dans cette partie customXml.
- Application Mac : WebKit ignore `print()` d'un cadre ; l'impression pose les pages dans la fenêtre (`#grillon-print`, visibles
  seulement à l'impression) et appelle `window.print` (remplacé par Tauri, autorisation `core:webview:allow-print`).
  Barre des menus en français (`french_menu` dans lib.rs) et `src-tauri/Info.plist` (langue fr) pour les fenêtres du système.
- Lecture .xlsx : `src/io/xlsx/normalize.ts` remet les fichiers d'autres logiciels dans la forme qu'attend ExcelJS (balises
  préfixées, feuilles « sheet.xml », lignes sans numéro…) puis retire ce que Grillon lit lui-même et qu'ExcelJS lit mal ou
  lentement (tableaux, filtres, fusions, propriétés). Notes lues dans commentsN.xml (`readNotes`). Corpus de vérification :
  les 353 fichiers de test d'Apache POI (`test-data/spreadsheet`), aller-retour import → export → import.
- Fonctions du moteur corrigées (`src/univer/custom-functions.ts`, logique dans `src/data/french-values.ts`) : un nom déjà connu du moteur remplace sa fonction. SORT triait la plage en mémoire ; TEXT, VALUE, DATEVALUE, FIXED, DOLLAR, SEARCH, CHOOSE, FORMULATEXT, `&`, CONCAT, TEXTJOIN, critères de NB.SI… sont à la française. `NumberValueObject.create` et `StringValueObject.convertToNumberObjectValue` sont enveloppés (formats automatiques, « "1,5"+1 »). Le worker doit garder `locale: FR_FR` (sinon ¥). À revérifier à chaque mise à jour d'Univer : `tests/e2e/excel-reference.spec.ts` compare aux résultats relevés dans Excel.
- Formules dans le fichier (`src/io/xlsx/future-functions.ts`) : `_xlfn.` et `_xlfn._xlws.` (sinon #NOM? ou réparation), `_xlpm.` pour LET/LAMBDA, ajoutés à l'écriture et retirés à la lecture. Un calcul sur plage ou un résultat en tableau est écrit `t="array" cm="1"` + `xl/metadata.xml` (sinon #VALEUR! dans Excel) ; `fullCalcOnLoad` fait recalculer à l'ouverture.
- Largeur de colonne dans le fichier : elle comprend les 5 px de marge (9,14 = 64 px = 8,43 affiché) ; `defaultColWidth="8.43"` vient des anciens Grillon et vaut 64 px.
- Calibri absente (Mac sans Office) : `src/app/fonts.ts` déclare Calibri → Carlito (OFL) avant le premier rendu.

## Application Mac (Tauri)

- Une fenêtre = un classeur (comme Excel). `src-tauri/src/lib.rs` : commandes `take_pending_opens`,
  `take_window_open`, `new_window`. Les fenêtres secondaires (`doc-N`, URL `?w=doc-N`) n'ont qu'une copie
  de secours à elles ; la restauration est réservée à la fenêtre `main`. Autorisations dans `src-tauri/capabilities/default.json`.
- Le .dmg est **non signé** (pas de compte développeur Apple) : « Ouvrir quand même » dans Réglages Système,
  ou `xattr -cr /Applications/Grillon.app`. Il est construit par le workflow GitHub « Application Mac »
  (`gh workflow run mac.yml`), artefact `Grillon-mac`.
- Le code Rust n'a longtemps été écrit sans pouvoir le compiler localement : sur le Mac, lancer
  `npm run tauri dev` pour le vérifier.

## Sécurité

- CSP : balise posée au build par `vite.config.ts` (site et application Mac ; `ipc:` pour Tauri). Pas de script en ligne, pas de réseau extérieur.
  Une nouvelle bibliothèque qui utilise `eval` ou un CDN sera bloquée : ne pas assouplir la CSP, changer de bibliothèque.
- Tout texte du classeur mis dans du HTML (infobulle ECharts avec `formatter`, impression) doit être échappé. Test : `tests/e2e/securite.spec.ts`.
- Actions GitHub tierces de `mac.yml` figées sur un commit (la tâche a la clé de signature).

## Ne pas perdre de données

- Fenêtres supplémentaires : copie de secours sous `window-*` (IndexedDB), transformée en brouillon au démarrage (`collectWindowDrafts`). « Quitter » du menu
  ferme les fenêtres une à une (`close_all_windows`) pour que chacune demande confirmation. `revision` / `savedRevision` : saisie pendant un enregistrement. Test : `tests/e2e/travail-garde.spec.ts`.

- `src/io/xlsx/losses.ts` (`detectLosses`, dans le worker) liste à l'ouverture ce que Grillon ne garde pas ; `DocumentController.save` demande confirmation (`dialog-losses`) avant d'écraser ce fichier. Toute nouvelle limite d'import connue doit y être ajoutée (et dans `losses.kinds` de fr.ts). Test : `tests/e2e/pertes.spec.ts`.
- Application Mac : `writeAtomic` (`src/io/tauri-files.ts`) écrit `<fichier>.grillon-tmp` puis renomme ; jamais de repli en écriture directe (un disque plein tronquerait l'original). Le nom temporaire ne commence pas par un point : les autorisations fs de Tauri refusent les fichiers cachés.

## Anciens formats et dépendances

- `src/io/legacy.ts` : .xls, .ods, XML 2003 et faux .xls (HTML) convertis en .xlsx par SheetJS (`xlsx`, installé depuis cdn.sheetjs.com : la version npm est ancienne et vulnérable). Le contenu du fichier décide, pas l'extension ; un fichier converti n'a pas de handle (jamais réécrit par-dessus).
- `overrides` de package.json (uuid, unzipper, glob) : corrigent npm audit. Le navigateur utilise le bundle pré-assemblé d'ExcelJS (`dist/exceljs.min.js`), qu'ils ne changent pas. Ne pas lancer `npm audit fix --force` (il rétrograde ExcelJS).

## Demander à Claude

- Depuis la 1.15.1, « Demander à Claude » et « Coller la réponse » sont pour tout le monde (onglet Formules, menu Fichier). Il n'y a plus d'interrupteur bêta (il a existé en 1.15.0 : `localStorage['grillon-beta']`, case dans Paramètres, pastille « Bêta » ; retrouvable dans l'historique git si une nouvelle fonction doit être mise à l'essai).
- `src/data/ask-claude.ts` (message à coller et lecture de la réponse, testés) et `src/app/ask-claude.ts` (fenêtres). Aucune requête réseau : copier / coller. Les textes sont masqués par défaut (données d'élèves). La réponse écrite par Claude est un bloc ```grillon (« E2: =MOYENNE(B2:D2) » par ligne) ; l'application passe par une seule commande `sheet.command.set-range-values` (une annulation). Tests : `tests/e2e/demander-claude.spec.ts`.

## Écran d'accueil

- `src/app/start-screen.ts` (interface), `src/data/recent.ts` (logique testée), `src/storage/recent.ts` (liste dans localStorage,
  handles du navigateur dans IndexedDB), `src/app/settings.ts`. Le numéro de version vient de `package.json` (`__APP_VERSION__`, vite.config.ts).
- Il s'affiche **toujours** au démarrage. Les travaux non enregistrés des dernières sessions (cinq au plus) sont mis de côté (`stashDraft`,
  clé `drafts` d'IndexedDB ; l'ancienne clé `draft` est migrée) et proposés en « Reprendre » ; jamais rouverts d'office. Les tests e2e posent
  `localStorage['grillon-no-home']` (dans `gotoApp`) : accueil masqué et ancien comportement (reprise automatique) ;
  `tests/e2e/home.spec.ts` teste le vrai démarrage sans ce réglage.

## Mises à jour automatiques (application Mac)

- Nouveautés : `src/data/changelog.ts` (lecture, testée) et `src/app/whats-new.ts` (fenêtres). Le CHANGELOG est embarqué dans l'application (`?raw`) ; la fenêtre « Installer ? » montre les notes de `latest.json` (`update.body`), et la première ouverture d'une nouvelle version raconte ce qui a changé depuis la dernière version vue (`localStorage['grillon-last-version']`).
- Plugin `tauri-plugin-updater` : `src/app/updater.ts` (logique testée) ; vérification discrète 5 s après le démarrage
  (fenêtre principale seulement) et Fichier → Rechercher les mises à jour. Point d'accès :
  `https://github.com/paulbachmann13/grillon/releases/latest/download/latest.json` (dans `tauri.conf.json`).
- `runUpdateCheck` a un verrou commun à toutes les fenêtres (commandes Rust `update_lock_acquire` / `update_lock_release`, libéré si la fenêtre se ferme) et un panneau de progression qui couvre la fenêtre ; après une installation réussie le verrou reste pris (Grillon redémarre). Le redémarrage est la commande Rust `relaunch_app` (celui du plugin lance `open -n` : 2e instance, 2e icône dans le Dock). Pour tester sans publier : construire une copie avec `--config` (`endpoints` locaux, clé jetable, `dangerousInsecureTransportProtocol`).
- Signature des mises à jour : clé générée avec `npx tauri signer generate`. La clé **privée** est dans
  `~/.tauri/grillon-updater.key` (sauvegarde à garder : sans elle, plus aucune mise à jour possible pour les
  copies déjà installées) et dans le secret GitHub `TAURI_SIGNING_PRIVATE_KEY` ; la clé publique est dans `tauri.conf.json`.
- Le workflow « Application Mac » (étiquette `vX.Y.Z`, qui doit égaler la version de `package.json`) publie le .dmg,
  `Grillon_X.Y.Z_universal.app.tar.gz` et `latest.json` (`scripts/make-latest-json.mjs`).
- Ne jamais changer la clé publique sans prévenir : les versions installées refuseraient les mises à jour suivantes.

## Pas encore vérifié (à tester sur un vrai Mac / avec le vrai Excel)

- Excel sur ce Mac n'a pas de licence : il ouvre et affiche les fichiers mais ne peut pas enregistrer (pas de fichier « créé par
  Excel » possible ici). Captures : outils computer-use (fenêtre d'Excel) ; journaux de réparation dans
  `~/Library/Containers/com.microsoft.Excel/Data/tmp/`.
- Vérifié le 18/10 dans Excel (AppleScript) : un tableau croisé écrit par Grillon s'ouvre et se calcule, 8 graphiques
  classiques s'ouvrent, les sauts de page sont relus. Vérifié le 23/10 : les 4 graphiques chartEx et les segments (tableau,
  tableau croisé) s'ouvrent sans réparation et s'affichent. Vérifié le 24/10 : 326 des 353 fichiers d'Apache POI (dont beaucoup
  créés par Excel) font l'aller-retour sans perte de valeur ni de formule. Vérifié le 30/10 : 635 formules, 274 formats et les propriétés d'un classeur (voir docs/EXCEL-COMPARAISON.md).
  Cet Excel n'a pas les fonctions récentes (XLOOKUP, SORT, IFS…) : `#NOM?` n'y prouve rien. Pas encore vérifié : thèmes, un Excel 365 (débordement des formules matricielles).
- Vérifié dans WebKit (moteur de l'app Mac) : ⌘C / ⌘V / ⌘Z, ⌘B… ; l'app Mac compile et se lance, la mise à jour automatique
  fonctionne (1.12 → 1.13). Vérifié le 23/10 : impression (fenêtre du Mac), menus en français, mise à jour 1.13.3 → 1.13.4. Pas encore vérifié : double-clic dans le Finder, plusieurs fenêtres,
  bouton Coller du ruban (autorisation du presse-papiers de WebKit).

## Idées pour la suite (voir docs/EXCEL-COMPARAISON.md)

Flèches de repérage, chronologies Excel sur les tableaux croisés (x15), autres calculs d’« afficher les valeurs en » dans les tableaux croisés, protection du classeur et plages autorisées,
orthographe, effets de thème, plus de formes, autres types de graphiques (boursier, surface…).
