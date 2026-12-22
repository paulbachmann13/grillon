# Changelog

Format inspiré de [Keep a Changelog](https://keepachangelog.com/fr/1.1.0/).

## [1.17.6] — 2026-12-22

### Corrigé

- Quitter Grillon (⌘Q) demande maintenant confirmation quand un classeur n'est pas enregistré, dans chaque fenêtre.
- Si Grillon s'arrête brutalement, le travail non enregistré de toutes les fenêtres est proposé à la réouverture (« Reprendre »), et plus seulement celui de la première.
- Ce que vous tapez pendant un enregistrement n'est plus considéré comme déjà enregistré.
- Après une reprise, Grillon avertit de nouveau avant d'écraser un fichier dont elle ne garde pas tout (macros…).
- Sécurité : un fichier piégé ne peut plus faire exécuter du code par Grillon (en passant la souris sur certains graphiques ou en ouvrant l'aperçu avant impression).
- Sécurité : Grillon refuse tout programme extérieur et tout envoi de données vers un autre site.

## [1.17.5] — 2026-12-15

### Corrigé

- Graphiques venus d'un autre logiciel (LibreOffice…) : les heures de l'axe s'affichent en heures (10:30) au lieu de « hh:mm », la légende montre le vrai nom des courbes au lieu de « Série 1 », et le titre de chaque axe ne chevauche plus les graduations ni la légende.

## [1.17.4] — 2026-12-15

### Corrigé

- Un fichier Excel dont une feuille annonce des images ou des formes absentes du fichier ne provoque plus le message « Impossible d'ouvrir ce fichier » : il s'ouvre, sans ces images.

## [1.17.3] — 2026-12-13

### Corrigé

Des fichiers Excel s'ouvrent plus fidèlement :

- Les listes déroulantes ne s'affichent plus en noir (le premier choix d'une liste était illisible). Comme dans Excel, on voit le texte de la case et une petite flèche.
- Les dates « automatiques » d'Excel s'affichent en jj/mm/aaaa, et non plus à l'américaine.
- L'en-tête coloré d'un tableau reste écrit en noir quand le fichier le demande, au lieu d'un texte blanc illisible.
- Une note écrite en petits caractères garde sa taille, même quand une partie est mise en gras ou soulignée.

### Modifié

- L'étiquette bleue d'un tableau (son nom et son menu) n'apparaît que lorsqu'on clique dans le tableau : elle ne cache plus le titre au-dessus.
- Avant d'écraser un fichier, Grillon prévient aussi si des bulles d'aide ou des liens vers d'autres classeurs seraient perdus.

## [1.17.2] — 2026-12-09

### Modifié

- La fenêtre « Historique des versions » n'a plus qu'un seul bouton « Fermer » (il y en avait deux).

### Ajouté

- Dans l'application Mac, un bouton « Rechercher les mises à jour… » sous le titre de l'historique des versions, au cas où la mise à jour ne serait pas détectée toute seule.

## [1.17.1] — 2026-12-09

### Corrigé

- Les flèches du clavier s'arrêtent maintenant au bord de la feuille, comme dans Excel : en appuyant sur la flèche gauche dans la colonne A, on ne se retrouve plus tout à droite de la feuille (idem vers le haut en ligne 1).

## [1.17.0] — 2026-12-08

### Ajouté
- **Ouvrir les anciens fichiers** : Grillon ouvre les .xls (Excel 97-2003) et les .ods (LibreOffice), y compris les faux « .xls » que donnent certaines banques. Les valeurs, formules et formats de nombre sont repris, pas les couleurs ni les bordures. L'original n'est jamais modifié : l'enregistrement crée un fichier .xlsx.
- **Tableaux croisés : « Afficher les valeurs en »** pourcentage du total, de la ligne ou de la colonne.
- **Tableaux croisés : dates regroupées** par années, trimestres ou mois, par exemple pour voir un budget mois par mois.
- **Petit triangle vert** sur les nombres écrits comme du texte (ils ne comptent pas dans les sommes), comme dans Excel.

### Corrigé
- Mise à jour de composants internes signalés comme comportant des failles de sécurité.

## [1.16.1] — 2026-11-03

### Corrigé
- **L'avertissement avant d'écraser un fichier ne reste plus d'un classeur à l'autre** : après avoir ouvert un fichier Excel avec des éléments non gardés, puis un nouveau classeur ou une reprise, Grillon ne redemande plus à tort de confirmer.
- **Le titre de la version 1.15.1 s'affichait mal** dans la liste des nouveautés : c'est réparé.

## [1.16.0] — 2026-11-03

### Ajouté
- **Grillon prévient avant d'écraser un fichier Excel qui contient ce qu'il ne sait pas garder** (macros, commentaires en fil de discussion, SmartArt, certains graphiques, noms calculés par une formule, filtres par couleur, plusieurs tableaux croisés sur une feuille, chronologies). Une fenêtre liste ce qui serait perdu ; *Annuler* ne touche pas au fichier, et *Fichier → Enregistrer sous* permet d'en garder une copie intacte.

### Corrigé
- **Enregistrement plus sûr dans l'application Mac** : Grillon écrit d'abord une copie complète à côté du fichier, puis la met à sa place. Si l'ordinateur s'éteint ou si le disque est plein pendant l'enregistrement, l'ancien fichier reste intact.
- **« Demander à Claude » avec « Masquer les textes »** : les noms écrits dans une formule (par exemple `="Léa"`) et le nom de la feuille ne partent plus en clair.

## [1.15.1] — 2026-10-31

### Ajouté
- **« Demander à Claude » et « Coller la réponse » sont maintenant pour tout le monde**, sans rien à activer : onglet Formules et menu Fichier. Vous sélectionnez des cellules, vous écrivez votre question, Grillon prépare un message à coller dans Claude (avec une case pour masquer les noms) ; ensuite vous collez sa réponse, vous voyez « avant / après », et un clic l'écrit dans la feuille (un seul ⌘Z défait tout).

### Modifié
- La case « Fonctions bêta » des Paramètres disparaît : plus rien n'est à l'essai pour l'instant.

## [1.15.0] — 2026-10-31

### Ajouté
- **« Demander à Claude »** (d'abord à l'essai, devenu normal dans la 1.15.1 : rien à activer). Deux boutons apparaissent dans l'onglet Formules (et dans le menu Fichier) :
  - **Demander à Claude** : vous sélectionnez des cellules (ou vous cliquez dans votre tableau), vous écrivez votre question, et Grillon prépare un message à coller dans Claude. Vous voyez en entier ce qui sera copié. Rien n'est envoyé par Grillon : c'est vous qui collez. Une case permet de **masquer les noms et autres textes** (remplacés par « Texte 1 », « Texte 2 »…) avant la copie.
  - **Coller la réponse** : vous collez la réponse de Claude ; Grillon repère les cellules à remplir et vous montre « avant / après ». Un clic sur *Appliquer* les écrit, et un seul ⌘Z défait tout.

## [1.14.4] — 2026-10-30

### Ajouté
- **Nouveautés et historique des versions** dans l'application : après chaque mise à jour, une fenêtre raconte ce qui a été ajouté ou corrigé (une seule fois). On peut aussi relire tout l'historique à tout moment : menu Fichier → « Nouveautés et historique des versions », ou en cliquant sur le numéro de version de l'écran d'accueil.
- **Avant d'installer une mise à jour** (application Mac), la fenêtre montre déjà ce que la nouvelle version apporte.

### Corrigé
- **Mise à jour de l'application Mac : une deuxième icône de Grillon apparaissait dans le Dock** à chaque redémarrage, et pouvait y rester. Grillon attend maintenant d'être bien fermée avant de se rouvrir : une seule icône.

## [1.14.3] — 2026-10-30

Comparaison complète avec le vrai Excel : 635 formules et 274 formats calculés par Excel et par Grillon sur le même fichier, et chaque propriété d'un classeur relue dans Excel. Les résultats d'Excel sont gardés comme test permanent.

### Corrigé
- **Calculs faux à cause de TRIER** : une formule `TRIER` (SORT) triait la colonne en mémoire, et les autres formules du classeur lisaient ensuite les valeurs dans le désordre (`INDEX/EQUIV` renvoyait le mauvais nom, `SOMMEPROD` le mauvais total).
- **Fichiers Grillon dans Excel** :
  - les fonctions récentes (`SI.CONDITIONS`, `ECARTYPE.STANDARD`, `MAX.SI.ENS`, `RECHERCHEX`, `JOINDRE.TEXTE`, `LOI.NORMALE.N`… plus de 200) s'affichaient en `#NOM?` ;
  - `TRIER` et `FILTRE` faisaient réparer le fichier par Excel ;
  - les calculs sur des plages (`=SOMME((A1:A5="x")*B1:B5)`, `=MAX(SI(…))`) donnaient `#VALEUR!` ;
  - les colonnes étaient 5 pixels trop étroites (dates en `########`) ;
  - « Lignes à répéter » tapé `$1:$1` faisait réparer le fichier.
- **Fichiers Excel dans Grillon** : les mêmes fonctions récentes écrites par Excel (`_xlfn.…`) s'affichaient en `#NOM?` ; les colonnes étaient 5 pixels trop larges.
- **Formules à la française**, comme Excel en français :
  - `TEXTE(A1;"jj/mm/aaaa")` donnait n'importe quoi, les mois étaient en anglais, `"# ##0,00"` et `"0,0"` étaient mal lus ;
  - `"a"&VRAI` donnait `aTRUE`, `"Moyenne : "&1,5` donnait `1.5` (idem `CONCAT`, `JOINDRE.TEXTE`) ;
  - `CNUM("12,5")`, `CNUM("1 000")`, `DATEVAL("15/03/2024")`, `"1,5"+1` donnaient `#VALEUR!` ;
  - `NB.SI(A:A;">=12,5")` et `SOMME.SI(A:A;">"&12,5)` ne comprenaient pas la virgule ;
  - `CTXT` et `EURO` écrivaient `1,234.6` et `¥1,234.57` ; `FORMULETEXTE` montrait la formule en anglais.
- **Formats automatiques** : `VPM`, `VC`, `VAN`… s'affichaient en `(¥106,07)` (`-106,07 €` maintenant) ; `DATE`, `MAINTENANT` en `2024/03/01` (`01/03/2024`) ; `TEMPS` en `2:01 AM` (`02:01`).
- `CHOISIR({1;2};…)` (recherche vers la gauche) donnait `#N/A` ; `CHERCHE` ne comprenait pas `?` et `*` ; `SECONDE`, `MINUTE`, `HEURE` n'arrondissaient pas à la seconde comme Excel ; `MOYENNEA`, `ECARTYPEA`, `VARA`… comptaient un texte « 3 » pour 3 au lieu de 0.
- Un logique avec un format de nombre affichait `TRUE` (`VRAI`) ; un texte dans un format `"> "@` s'affichait sans le format.
- **Feuille neuve** : colonnes de 64 px et lignes de 20 px, comme Excel (88 et 24 px avant).
- **Mise à jour de l'application Mac** : un grand panneau montre la progression du téléchargement (un petit texte passait inaperçu, et on recliquait) et bloque la fenêtre ; une seule mise à jour à la fois dans **toute** l'application, même avec plusieurs fenêtres ouvertes.

### Ajouté
- Fonction `AMORDEGRC` (amortissement dégressif).

## [1.14.2] — 2026-10-24

### Corrigé
- **Mise à jour : fenêtre « Installer » qui revient pendant le téléchargement** (application Mac). Cliquer sur « Rechercher les mises à jour » (menu Fichier ou accueil) pendant que la mise à jour se téléchargeait, ou la vérification automatique du démarrage, ouvrait une deuxième fenêtre « Installer et redémarrer » et lançait un deuxième téléchargement. Une seule mise à jour peut maintenant se faire à la fois : un nouveau clic affiche « Une mise à jour est déjà en cours : Grillon redémarrera tout seul quand elle sera installée », et plus rien n'est proposé une fois la mise à jour installée.

## [1.14.1] — 2026-10-24

Vérifié sur les 353 fichiers .xlsx de test d'Apache POI (fichiers d'Excel, de LibreOffice, d'autres logiciels, et fichiers
volontairement abîmés) : 326 s'ouvrent, s'enregistrent et se rouvrent avec exactement les mêmes valeurs et formules ;
les fichiers abîmés sont refusés proprement.

### Corrigé
- **Notes sur une cellule vide** (sur un en-tête, une case libre…) : elles disparaissaient à l'ouverture d'un fichier Excel.
- **Feuilles graphiques** (« Déplacer le graphique → Nouvelle feuille » dans Excel) : la feuille disparaissait ; elle s'ouvre
  maintenant comme une feuille qui porte le graphique, à sa place parmi les onglets.
- **Tableaux croisés faits à partir d'un tableau** (ou d'un nom) : ils n'étaient pas relus ; ils le sont, et s'actualisent.
- **Tableau croisé sur des colonnes entières** (source « A:F ») : l'enregistrement plantait et l'actualisation pouvait figer
  Grillon (un million de lignes parcourues) ; seules les lignes remplies sont lues, comme dans Excel.
- **Beaucoup de cellules fusionnées** : un fichier de 50 000 fusions mettait 95 s à s'ouvrir et une minute à s'enregistrer ;
  moins d'une seconde maintenant.
- **Nombre avec un lien hypertexte** (numéro de dossier pointant vers une page…) : le nombre était remplacé par l'adresse
  du lien.
- **En-têtes de tableau** : une espace en fin d'en-tête était supprimée (et la colonne pouvait être renommée « …2 ») ; un
  saut de ligne dans un en-tête est maintenant écrit comme Excel l'attend.
- **Jeu d'icônes par défaut** (mise en forme conditionnelle) : les feux tricolores ne s'affichaient pas.
- **Fichiers d'autres logiciels** (générateurs de rapports, Hancom, ONLYOFFICE…) qui ne s'ouvraient pas : balises préfixées,
  feuilles sans numéro, lignes sans numéro, propriétés du document inhabituelles, tableaux avec filtres par icône, noms de
  feuille trop longs, validations sur une plage « #REF! », références de graphique avec `xml:space`.

## [1.14.0] — 2026-10-23

### Ajouté
- **Segments dans le .xlsx** : un segment sur un tableau ou sur un tableau croisé dynamique est écrit comme un vrai segment d'Excel (vérifié dans Excel pour Mac : le segment s'affiche avec ses choix, le tableau ou le tableau croisé est filtré). Une plage ordinaire filtrée par un segment devient, dans le fichier, un tableau sans style (Excel l'exige) ; Grillon la rouvre comme une simple plage. Les segments d'un fichier créé dans Excel sont relus.
- **Chronologies** gardées dans le .xlsx pour Grillon (Excel ne connaît pas de chronologie sur un tableau ; il conserve cette information sans l'afficher).

### Corrigé
- **Graphiques cascade, entonnoir, histogramme et boîte à moustaches** : Excel « réparait » le fichier en supprimant tous les graphiques de la feuille. Il manquait le style et la palette qu'Excel exige pour ces graphiques ; l'entonnoir s'affichait aussi comme « non disponible ». Vérifié dans Excel pour Mac : les quatre s'ouvrent sans réparation et s'affichent.
- **Impression dans l'application Mac** : « Imprimer… » montrait l'aperçu mais la fenêtre d'impression du Mac ne s'ouvrait pas. Elle s'ouvre maintenant (imprimante, PDF…), avec la seule feuille.
- **Application Mac en français** : la barre des menus (Grillon, Fichier, Édition, Présentation, Fenêtre) et les fenêtres du système (impression, Dictée, Emoji…) étaient en anglais.
- **Police Calibri** : sur un Mac sans Office (ou un iPad), les cellules s'affichaient en Times. Grillon fournit maintenant Carlito, police libre aux mêmes dimensions que Calibri, utilisée quand Calibri manque (comme LibreOffice).
- **Tableaux croisés d'un fichier Excel** : un filtre de rapport ne gardait que le premier élément du cache (les autres choix étaient perdus).

## [1.13.4] — 2026-10-23

### Corrigé
- **Saisie à la française**, comme Excel en français :
  - « 1.5 » valait 15 (le point était lu comme séparateur de milliers) : il vaut maintenant 1,5 ;
  - « 1 234,5 », « 1 000 000 », « -1 234 » (espace des milliers) restaient du texte, ignoré par les sommes : ce sont des nombres ;
  - « -12,50 € », « 1 250 € » : montants en euros ;
  - « 3/4 » était le 4 mars : c'est le 3 avril ; « 31/12 », « 13/1 » (date sans année) sont des dates de l'année en cours ;
  - VRAI / FAUX tapés (toutes casses) sont des valeurs logiques.
  Une cellule déjà au format Texte, ou une saisie commençant par une apostrophe, reste du texte.
- **Tri de A à Z / de Z à A** (Accueil → Trier et filtrer, menu contextuel), comme Excel :
  - avec une seule cellule sélectionnée, rien n'était trié : tout le tableau l'est maintenant ;
  - avec une seule colonne sélectionnée, seule cette colonne était triée et **les notes ne correspondaient plus aux élèves** : les lignes restent maintenant entières (tout le tableau est trié) ;
  - la ligne d'en-tête était triée avec les données : elle est reconnue (texte en gras ou au-dessus de nombres) et reste en haut ;
  - les noms accentués étaient rangés après Z (« Éloïse » après « Zoé ») : ordre alphabétique français (É avec E, sans tenir compte de la casse, des tirets ni des apostrophes), aussi pour le tri personnalisé et le tri du filtre.

## [1.13.3] — 2026-10-22

### Corrigé
- **Formules étendues perdues à l'enregistrement** : quand on étendait une formule (poignée de recopie, Remplir, copier-coller), seule la première cellule gardait sa formule dans le .xlsx ; les autres étaient écrites comme de simples nombres, et à la réouverture les formules avaient disparu. Chaque cellule est maintenant écrite avec sa propre formule (références décalées comme à la recopie). « Afficher les formules » (Ctrl+`) montre aussi la formule des cellules étendues. Les fichiers déjà enregistrés avec ce défaut ne peuvent pas être réparés : les cellules concernées contiennent des nombres, il faut y remettre la formule.
- **Tri avec des formules** : les lignes étaient réordonnées sans adapter les formules, et les résultats devenaient faux (après un tri, « 8 » gardait « =A3*10 » et affichait 30). Comme dans Excel, chaque formule suit maintenant sa ligne ; un seul Ctrl+Z annule le tri et les formules.
- **Formules qui débordent** (SEQUENCE, TRIER, FILTRE…) : à la réouverture, seule la première valeur s'affichait ; le classeur est recalculé à l'ouverture (sauf en calcul manuel).
- **Volets figés** : « Figer la ligne supérieure » (ou la première colonne seule) n'était pas enregistré dans le .xlsx.
- **Lignes masquées vides** : une ligne masquée sans contenu redevenait visible à la réouverture.
- Bordures posées par certains scripts (style en texte) : elles sont maintenant enregistrées.

## [1.13.2] — 2026-10-18

### Modifié
- **Jusqu'à cinq travaux non enregistrés** sont gardés (au lieu d'un seul) et proposés en haut des récents, le plus récent d'abord, chacun avec « Reprendre : nom », sa date et son ✕. Le brouillon unique des versions 1.13.0 et 1.13.1 est repris dans la liste.
- Reprendre un travail pendant qu'un autre, non enregistré, est ouvert ne perd plus ce dernier : il passe dans la liste.

## [1.13.1] — 2026-10-18

### Modifié
- Grillon s'ouvre **toujours sur l'écran d'accueil**, au lieu de rouvrir le dernier classeur. Le travail non enregistré de la dernière session apparaît en haut des récents (« Reprendre : … », ✕ pour le supprimer après confirmation) ; un classeur enregistré se rouvre depuis les récents.

## [1.13.0] — 2026-10-18

### Ajouté
- **Écran d'accueil**, comme celui d'Excel : au démarrage (quand il n'y a rien à reprendre) et par Fichier → Accueil. Menu vert à gauche (Accueil, Nouveau, Ouvrir, Paramètres), tuiles « Classeur vide », « Ouvrir un classeur » et « Importer un fichier CSV », liste des **fichiers récents** (nom, dossier, date ; ✕ pour retirer un fichier) et **numéro de version**.
- **Paramètres** (Fichier → Paramètres) : apparence (automatique, clair, sombre), débordement du texte, recherche des mises à jour au démarrage (désactivable) et « Rechercher maintenant », À propos avec la version.
- Une session déjà enregistrée n'est plus rouverte automatiquement derrière l'accueil ; un travail non enregistré, lui, est toujours repris.

## [1.12.2] — 2026-10-18

### Corrigé
- Mise à jour automatique : quand Grillon est lancé depuis le .dmg ou le dossier Téléchargements, macOS l'exécute en lecture seule (« App Translocation ») et la mise à jour échouait avec « Read-only file system ». Grillon explique maintenant qu'il faut le glisser dans Applications, éjecter le disque et le relancer depuis Applications.

## [1.12.1] — 2026-10-18

### Corrigé
- Barre de formule : les flèches gauche / droite déplacent le curseur dans la formule (comme Excel). Avant, elles déplaçaient la plage de cellules de la formule (`A1:A3` devenait `Y1000`). Maj + flèche sélectionne du texte.

## [1.12.0] — 2026-10-18

### Ajouté
- **Mises à jour automatiques** de l'application Mac : quelques secondes après le démarrage, Grillon regarde s'il existe une Release GitHub plus récente et propose de l'installer (un clic, redémarrage automatique). Aussi dans Fichier → Rechercher les mises à jour…. Les mises à jour sont signées (clé de Grillon, sans rapport avec Apple).
- Chaque Release contient maintenant `latest.json` et l'archive `.app.tar.gz` utilisés par la mise à jour, en plus du .dmg.

**Cette version doit être installée à la main** (.dmg) ; les suivantes se mettront à jour toutes seules.

## [1.11.0] — 2026-10-18

### Ajouté
- **Formules en français**, comme Excel en français : on tape `=SOMME(A1:A10;B1)`, `=SI(A1>10;"grand";"petit")`, `=RECHERCHEV(A2;B:C;2;FAUX)`, avec « ; » entre les arguments et la virgule décimale (`0,196`). Environ 400 fonctions ont leur nom français ; la barre de formule, l'autocomplétion, l'aide de fonction, « Insérer une fonction » et la fenêtre Espion affichent les noms français.
- Une formule saisie en anglais (`=SUM(A1,B1)`) fonctionne toujours. Le classeur et le fichier .xlsx gardent la forme anglaise, donc rien ne change pour Excel.

## [1.10.1] — 2026-10-18

### Corrigé
- Application Mac : un clic droit sur la grille colorait tout le fond en bleu (sélection de texte de la page par WebKit) ; la grille n'est plus sélectionnable comme du texte, les zones de saisie le restent.

## [1.10.0] — 2026-10-18

### Ajouté
- **Segments** et **chronologies** (Insertion) : des boutons posés sur la feuille qui filtrent un tableau (lignes masquées) ou un tableau croisé dynamique (filtre du champ). Clic : un seul élément ; Ctrl / ⌘ / Maj : ajouter ou retirer ; ✕ : effacer le filtre. Les éléments sans donnée (selon les autres filtres) sont grisés.
- Chronologie : années, trimestres, mois ou jours ; un clic choisit une période, Maj étend la plage.
- Plusieurs segments et chronologies se combinent (ET) ; supprimer un segment rend les lignes masquées et retire son filtre du tableau croisé. Les segments sont enregistrés avec le classeur.

## [1.9.0] — 2026-10-18

### Ajouté
- **Sauts de page manuels** (Vue → Sauts de page) : Insérer un saut de page (au-dessus et à gauche de la cellule active, ou ligne / colonne entière), Supprimer le saut de page, Rétablir tous les sauts de page. Lus et écrits dans le .xlsx (`rowBreaks`, `colBreaks`).
- **Aperçu des sauts de page** (Vue) : zone imprimée encadrée, sauts manuels en bleu plein, sauts automatiques en pointillés, « Page n » en filigrane.
- L'impression et l'aperçu avant impression suivent le même découpage en pages : sauts manuels, sauts automatiques, lignes de titre répétées ; une feuille plus large que la page est imprimée en plusieurs bandes de colonnes (de haut en bas, puis de gauche à droite). Comme dans Excel, « Ajuster à la largeur » ignore les sauts manuels.
- L'aperçu avant impression montre le contenu réel de chaque page.

## [1.8.0] — 2026-10-18

### Ajouté
- **Thèmes, Couleurs et Polices** (Vue) : 8 thèmes (Office 2013 – 2022, Office, Office 2007 – 2010 et cinq thèmes Grillon), couleurs et polices personnalisables. Les cellules qui utilisent une couleur du thème (avec ses teintes plus claires / plus foncées) ou la police du thème prennent celles du nouveau thème.
- Le thème est lu dans le .xlsx (`theme1.xml`) et réécrit à l'enregistrement.

### Corrigé
- Les fichiers enregistrés par Grillon contenaient le thème Office 2007 (Cambria/Calibri) au lieu du thème Office 2013 – 2022 : le thème du classeur est maintenant toujours écrit.
- Tests e2e « annuler » et « copier/coller » sous macOS (touches Ctrl/⌘ de Chromium).

## [1.7.0] — 2026-10-17

### Ajouté
- **Fenêtre Espion** (Formules) : surveille la valeur et la formule de cellules choisies, même sur d'autres feuilles ; tri par colonne, double-clic pour atteindre la cellule.

## [1.6.0] — 2026-10-17

### Ajouté
- **Plusieurs fenêtres** (application Mac) : Fichier → Nouveau et Fichier → Ouvrir, ou un double-clic dans le Finder, ouvrent un classeur dans sa propre fenêtre sans fermer celui en cours.
- CLAUDE.md (consignes du projet pour Claude Code) et guide « Développer sur Mac » dans le README.

## [1.5.0] — 2026-10-17

### Ajouté
- **Plan dans la marge**, comme Excel : boutons de niveau 1, 2, 3… et − / + pour replier ou développer chaque groupe (lignes et colonnes).
- **Cellules déverrouillées** (Format de cellule → Protection) : sur une feuille protégée, seules ces cellules restent modifiables ; enregistrées dans le .xlsx.
- **Galerie des styles de tableau** (Mettre sous forme de tableau, aussi dans Accueil) : 21 styles d'Excel, « Mon tableau comporte des en-têtes », changement de style ; le style est écrit et relu dans le .xlsx.
- **Vérification des erreurs** et **Évaluer la formule** (Formules) ; erreurs affichées avec les codes français d'Excel (#NOM?, #VALEUR!…).
- Graphiques **cascade**, **entonnoir**, **histogramme** de répartition et **boîte à moustaches**, enregistrés au format chartEx d'Excel.
- **Aperçu avant impression** dans la boîte Imprimer.
- **Options de calcul** : Automatique / Manuel, **Calculer maintenant** (F9).

## [1.4.0] — 2026-10-17

### Ajouté
- **Vrais tableaux croisés dynamiques dans le .xlsx** : cache, enregistrements et définition (lignes, colonnes, valeurs, filtres) ; Excel les actualise à l'ouverture, LibreOffice les reconnaît. Les tableaux croisés des fichiers Excel sont relus et peuvent être actualisés dans Grillon.
- **Styles de cellule** (galerie d'Excel) et boîte **Format de cellule** (Ctrl+1 / ⌘1) : Nombre, Alignement, Police, Bordure, Remplissage.
- **Protéger la feuille** avec mot de passe facultatif (hachage SHA-512 d'Excel), enregistré dans le .xlsx.
- Application Mac : boîtes de confirmation natives, confirmation avant de fermer un classeur non enregistré, ⌘⇧T (somme automatique).
- docs/EXCEL-COMPARAISON.md : inventaire du ruban d'Excel et état de Grillon.

### Corrigé
- Police par défaut Calibri 11 (comme Excel) au lieu d'Arial.
- Un tableau croisé ne remplace plus la mise en page de sa feuille.

## [1.3.0] — 2026-10-15

### Ajouté
- **Graphiques façon Excel** : boîte « Tous les graphiques » (sous-types, aperçu en direct) et boîte « Format du graphique » à six onglets (Type, Données, Éléments, Axes, Séries, Mise en forme). Nouveaux types : anneau, bulles, radar, courbes empilées, secteurs, nuage lissé… ; étiquettes de données, quadrillage secondaire, tableau de données, axes (minimum, maximum, unité, logarithmique, ordre inverse, format de nombre), courbes de tendance (équation, R²), barres d'erreur, marqueurs, lissage, couleurs de points, palettes, arrière-plan, taille du texte. Tout est enregistré dans le .xlsx et relu.
- **Mise en page** (Fichier, Vue) : papier, orientation, échelle / ajustement, marges, centrage, zone d'impression, lignes à répéter, quadrillage, en-têtes et pieds de page ; appliquée à l'impression et lue / écrite dans le .xlsx.
- **Mini-graphiques** (courbes, histogramme, positif/négatif), **formes et zones de texte**, **Analyse rapide** et **Symbole**.

### Corrigé
- Les cellules de lignes masquées ne sont plus tracées dans les graphiques (comme Excel).

## [1.2.0] — 2026-10-15

### Ajouté
- **Somme automatique** (Démarrer et Formules, **Alt+=**) : Somme, Moyenne, Nb, Max, Min ; comme dans Excel, additionne les nombres au-dessus (sinon à gauche), ou ajoute un total sous chaque colonne d'une sélection.
- **Remplir** vers le bas, la droite, le haut et la gauche.
- **Afficher les formules** (Formules, Vue, Ctrl+`).
- Raccourcis : Ctrl+Espace / Maj+Espace (colonne / ligne entière), Ctrl+Origine / Ctrl+Fin, Ctrl+Maj+1 à 6 (formats), Ctrl+Maj++ et Ctrl+- (boîte Insérer / Supprimer des cellules).

### Corrigé
- La documentation annonçait Alt+= alors qu'il ne marchait pas : c'est maintenant le cas.

## [1.1.0] — 2026-10-15

### Ajouté
- **Grille extensible** : au-delà de la ligne 1000 et de la colonne Z, des lignes et des colonnes s'ajoutent quand on défile ou qu'on déplace la sélection, jusqu'à 1 048 576 lignes et 16 384 colonnes (XFD) comme Excel.
- **Assistant d'import CSV** (Fichier → Ouvrir / Importer un CSV, Données → À partir d'un CSV) : origine du fichier (UTF-8 ou Windows/ANSI), séparateur, séparateur décimal, première ligne en en-têtes (gras et figée), aperçu.
- Vue → **Texte qui déborde** : par défaut, un texte trop long est coupé au bord de sa cellule ; ce bouton rétablit le débordement sur les cellules vides (comme Excel).

- **Application Mac** (Tauri) : .dmg universel construit par GitHub Actions (workflow « Application Mac »), Cmd+S réécrit le fichier d'origine, ouverture par double-clic dans le Finder. Non signée.

### Corrigé
- Les CSV enregistrés par Excel sous Windows (encodage ANSI) s'ouvrent avec leurs accents.

## [1.0.0] — Phase 5 : finitions — 2026-10-15

### Ajouté
- **Mode sombre** (Vue → Mode sombre ; suit le réglage du système par défaut, choix mémorisé).
- **Impression / export PDF** (Fichier → Imprimer, Ctrl/⌘+P, ou Vue) : feuille active ou sélection, portrait/paysage, quadrillage, ajustement à la largeur ; mise en forme, fusions, graphiques et images inclus. Le PDF s'obtient avec « Enregistrer au format PDF ».
- **Images** et **notes** (commentaires) enregistrées dans le .xlsx et relues depuis Excel.
- Raccourcis **Ctrl+;** (date du jour) et **Ctrl+:** (heure) ; les autres raccourcis Excel (Ctrl+C/V/X/Z/Y/B/I/U, F2, F4, Ctrl+flèches, Ctrl+Maj+flèches, Ctrl+E, Ctrl+S/O/P…) sont vérifiés par des tests.
- **Performances** : ouverture et enregistrement des .xlsx dans un Web Worker (100 000 lignes sans figer l'interface) ; grille virtualisée et calcul des formules en arrière-plan (Univer).

### Corrigé
- Les commandes d'interface (mode sombre, audit…) ne marquent plus le classeur comme modifié.

## [0.4.0] — Phase 4 : formules et analyse — 2026-10-15

### Ajouté
- **Graphiques** (ECharts, Apache-2.0) : histogramme, barres, courbes, aires (groupés ou empilés), secteurs, nuage de points, **graphique combiné** et **axe secondaire** ; insertion depuis la sélection (Insérer → Graphique), déplacement et redimensionnement à la souris, mise à jour en direct, boîte « Modifier le graphique » (type, titre, légende, titres d'axes, couleur et type de chaque série, axe secondaire, suppression).
- Graphiques **enregistrés dans le .xlsx** (DrawingML : s'ouvrent dans Excel et LibreOffice) et **relus** depuis les fichiers Excel.
- **Tableau croisé dynamique** simple : lignes, colonnes, valeurs (somme, nombre, moyenne, min, max), filtres, totaux et total général, dans une nouvelle feuille ; Actualiser et Modifier (Données → Tableau croisé dynamique).
- **Valeur cible** (Données).
- Formules : **Gestionnaire de noms**, **Repérer les antécédents / les dépendants** (liste cliquable).
- Fonctions **ISO.CEILING** et **TRIMRANGE** ; documentation de la couverture des fonctions (docs/FONCTIONS.md).

### Corrigé
- Serveur de développement sous Windows : le worker de calcul n'était pas trouvé dans certains dossiers redirigés.

## [0.3.0] — Phase 3 : onglet Données — 2026-10-14

### Ajouté
- Données : **Supprimer les doublons** (choix des colonnes, en-têtes, insensible à la casse), **Convertir** (texte en colonnes avec séparateurs, guillemets, nombres et dates reconnus), **Remplissage instantané** (bouton et Ctrl+E), **Filtre avancé** (zone de critères ET/OU, jokers, sur place ou copie, sans doublon) et « Afficher tout ».
- Données : **Plan** (grouper/dissocier lignes et colonnes, masquer/afficher le détail) et **Sous-total** (à chaque changement de…, fonctions Somme/Nombre/Moyenne/Max/Min/Produit, total général, niveaux de plan).
- **Tableaux structurés** (plugin Univer open source) : « Mettre sous forme de tableau », **ligne de totaux** (SUBTOTAL), références structurées dans les formules (`Ventes[Prix]`).
- Données : « À partir d'un CSV ».
- Import/export .xlsx : **validations de données** (liste, nombre entier/décimal, date, longueur de texte, formule, messages d'aide et d'erreur, listes pointant vers une plage, format x14 d'Excel), **filtres automatiques avec leurs critères** (lignes filtrées masquées comme dans Excel), **tableaux** (nom, style, ligne de totaux), **niveaux de plan**, option « Interrompre si vrai » des MFC.
- Une couche de lecture/écriture XML (JSZip + fast-xml-parser, MIT) complète ExcelJS ; les validations sur des colonnes entières ne sont plus dépliées cellule par cellule.

### Corrigé
- Format Standard : au plus 11 caractères, comme Excel (10/3 → 3,333333333).

## [0.2.0] — Phase 2 : onglet Démarrer complet — 2026-10-14

### Ajouté
- Ruban en grille (deux rangées, groupes), plus proche du ruban d'Excel.
- Démarrer : boutons Couper / Copier, « Coller les formules » dans le menu Coller, Augmenter / Diminuer le retrait.
- Démarrer : menus Insérer, Supprimer (cellules, lignes, colonnes, feuille), Format (ajustement automatique de la hauteur et de la largeur, masquer, renommer la feuille), Effacer (tout, formats, contenu).
- Démarrer : raccourcis Mise en forme conditionnelle, Trier et filtrer, Rechercher.
- Import/export .xlsx des **mises en forme conditionnelles** : règles de valeurs, texte, dates, doublons/valeurs uniques, top/bottom, moyenne, formule, barres de données, nuances de couleurs, jeux d'icônes.
- Import/export du **texte enrichi** (plusieurs styles dans une cellule, sauts de ligne).
- Annuler/rétablir sans limite (Univer en gardait 50).

### Corrigé
- Téléchargements plus fiables : le lien temporaire n'est plus retiré immédiatement.

## [0.1.0] — Phase 1 : fondations et import/export — 2026-10-14

### Ajouté
- Application Vite + TypeScript avec Univer (presets open source uniquement), interface en français.
- Menu Fichier : nouveau, ouvrir, enregistrer, enregistrer sous, importer/exporter CSV ; raccourcis Ctrl/⌘+O, Ctrl/⌘+S, Ctrl/⌘+Maj+S ; glisser-déposer.
- Convertisseur .xlsx ⇄ modèle Univer (ExcelJS) : valeurs, formules, types, dates, styles, couleurs de thème, bordures, alignements, formats de nombre, fusions, tailles, volets figés, feuilles masquées, noms définis, liens.
- Import/export CSV au format Excel français (« ; », virgule décimale, BOM UTF-8), détection automatique à l'import.
- Affichage à la française des nombres au format Standard et des booléens.
- Sauvegarde automatique dans IndexedDB et restauration au démarrage.
- PWA : manifeste, icônes, service worker, fonctionnement hors ligne, ouverture de fichiers depuis le système.
- Tests : Vitest (convertisseurs, round-trip, CSV, ouverture LibreOffice), Playwright (UI, round-trip via l'interface, hors-ligne, WebKit iPad).
- CI GitHub Actions (tests + déploiement GitHub Pages).
