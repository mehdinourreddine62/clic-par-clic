# Clic par clic

Leçons animées pour apprendre Excel, publiées avec GitHub Pages :
https://mehdinourreddine62.github.io/clic-par-clic/

## Plusieurs logiciels

Le site accueille plusieurs logiciels, déclarés dans `content/logiciels.json` :
- `id` : le dossier de contenu (`content/<id>/`) et l'adresse (`/<id>/`) ;
- `disponible` : `false` affiche le logiciel sur l'accueil général avec la mention « Bientôt disponible », sans page ;
  `"apercu"` génère ses pages pour les relire en ligne, sans lien depuis l'accueil, sans indexation (`noindex`) et hors du sitemap ;
- `lecteur` : le script d'animation utilisé par ses leçons, dans `src/` (`player.js` imite un tableur) ;
- `fichiers` : `true` pour générer des fichiers Excel à télécharger ;
- textes de son accueil : `accroche`, `titreHero`, `intro`, `titreSeo`, `descSeo`, `exemplesRecherche`.

Pages générées : l'accueil général (`/`, choix du logiciel et recherche dans toutes les leçons), l'accueil de chaque logiciel (`/<id>/`, rubriques et parcours), puis les leçons (`/<id>/<leçon>/`) et les parcours (`/<id>/parcours/<parcours>/`). Les identifiants de leçon doivent être uniques sur tout le site.

## Organisation

| Dossier ou fichier | Rôle |
|---|---|
| `content/accueil.json` | Ce qui est mis en avant sur l'accueil général : parcours (`logiciel/parcours`), leçons et cas pratiques (identifiants) |
| `content/logiciels.json` | La liste des logiciels et les textes de leur accueil |
| `content/excel/` | Les leçons Excel : un dossier par rubrique, un fichier `.json` par leçon |
| `content/excel/parcours.json` | Les parcours guidés : titre, public, couleur, résumé et liste ordonnée des leçons. Chaque parcours a sa page sous `/excel/parcours/…` |
| `content/excel/categories.json` | Les rubriques : nom, couleur, icône, famille (le groupe affiché sur l'accueil) et ordre d'affichage |
| `src/` | Le style (`style.css`) et les scripts : `app.js` (commun), `root.js` (accueil général), `home.js` (accueil d'un logiciel), `player.js` (lecteur tableur) |
| `site.json` | Adresse du site, nom, balise de validation Google |
| `build.mjs` | Le script qui génère le site |
| `src/xlsx.mjs` | Génère les fichiers Excel à télécharger : traduction des formules en anglais, consignes, exercice, solution |
| `index.html`, `excel/` (et un dossier par logiciel), `assets/`, `fichiers/`, `sitemap.xml`, `404.html` | **Pages générées : ne pas modifier à la main** |

## Générer le site

```bash
node build.mjs
```

Aucune dépendance à installer, Node 18 ou plus suffit. À chaque modification poussée sur `main` dans `content/`, `src/`, `build.mjs` ou `site.json`, GitHub régénère aussi les pages automatiquement.

Sitemaps : `sitemap.xml` et `sitemap.txt` (même liste, une adresse par ligne, ajoutée le 20 décembre 2026 parce que Search Console n'arrivait pas à lire le XML), copiés aussi dans `racine/` et déclarés dans `racine/robots.txt`.

Pour vérifier les liens internes de toutes les pages et le sitemap : `python3 outils/verifier_liens.py` (après `node build.mjs`). Dernier passage le 4 décembre 2026 : 386 pages, 11 327 liens, aucun lien cassé.

## Ajouter une leçon

1. Copier un fichier existant dans le dossier du thème, par exemple `content/excel/04-calc/01-somme.json`.
2. Le renommer avec un numéro d'ordre et un identifiant : `12-ma-fonction.json`. Le numéro fixe la position dans le thème.
3. Modifier le contenu, puis lancer `node build.mjs`.

L'`id` devient l'adresse de la page (`/excel/ma-fonction/`) : minuscules, chiffres et tirets seulement, et unique sur tout le site.

### Champs d'une leçon

| Champ | Contenu |
|---|---|
| `id` | Identifiant et adresse de la page |
| `titre` | Nom affiché |
| `niveau` | 1 débutant, 2 intermédiaire, 3 avancé |
| `resume` | Une phrase : à quoi sert la leçon |
| `motsCles` | Mots pour la recherche de l'accueil |
| `syntaxe`, `arguments` | La fiche repliable sous l'animation |
| `grille` | Le contenu de départ de la feuille, ligne par ligne |
| `etapes` | Les étapes de l'animation |
| `ruban` | `true` pour afficher les boutons du ruban |
| `titreSeo` | Facultatif : le titre affiché par Google, calqué sur les recherches réelles |
| `guide` | Facultatif : texte visible sous l'animation (`question`, `intro`, `exemple`, `erreurs`, `faq`) |
| `voirAussi` | Facultatif : identifiants des leçons proposées en « Voir aussi ». Sinon, trois leçons de la même rubrique |
| `sansEnTete` | `true` pour ne pas mettre la ligne 1 en gras |

### Champs d'une étape

| Champ | Effet |
|---|---|
| `t` | La phrase affichée (une seule, courte) |
| `c` | La cellule active |
| `f` | Ce qui est tapé dans la cellule (formule ou valeur) |
| `v` | Le résultat affiché après validation |
| `fill` | Recopie vers le bas : `{"D3": "14,00 €", "D4": "11,80 €"}` |
| `set` | Autres cellules modifiées |
| `mark` | Cellules mises en évidence : `"B2 B4"` |
| `sel`, `drag` | Plage sélectionnée (`"A1:C4"`, `"col:B"`, `"row:3"`), avec glissement du curseur si `drag` vaut 1 |
| `keys`, `kb` | Touche affichée (`"Ctrl + C"`) ; `kb: 1` l'affiche avant l'action |
| `tab`, `btn` | Onglet du ruban ouvert et bouton cliqué |
| `menu`, `rule` | Chemin de menu affiché dans le ruban |
| `spot` | Zone illuminée : `ribbon`, `namebox`, `formula`, `tabs`, `cols`, `rows`, `cell` |
| `fmt` | Mise en forme : `{"A1:C1": "b"}` avec b gras, i italique, u souligné, f fond, c centré, d bordures |
| `hide` | Lignes masquées par un filtre : `[4, 5]` |
| `spill` | Zone propagée d'une formule dynamique |
| `bad` | Cellules colorées par une mise en forme conditionnelle |
| `w` | Largeur de colonnes : `{"A": 170}` |
| `sheets`, `copy`, `chart`, `bar` | Onglets de feuilles, pointillés de copie, graphique, contenu forcé de la barre de formule |

### Tableaux croisés, listes déroulantes, volets figés

| Champ d'étape | Effet |
|---|---|
| `pivot` | Liste des champs d'un tableau croisé : `{"fields": [...], "filt": [], "cols": [], "rows": [], "vals": [], "pick": "Région"}`. Le résultat se place dans la feuille avec `set` |
| `dd` | Liste déroulante : `{"at": "B2", "items": [...], "open": 1, "pick": 1}` |
| `msg` | Message d'alerte affiché au centre de la feuille |
| `freeze` | Volets figés : `{"r": 1, "c": 1}` trace un trait sous la ligne 1 et à droite de la colonne A |
| `hide`, `hidec` | Lignes et colonnes masquées, pour simuler un défilement : `[2, 3]`, `["B", "C"]` |
| `preview` | Aperçu avant impression : `{"pages": [[colonnes, lignes, titres], …], "land": 1}` |
| `note` | Commentaire sur une cellule : `{"at": "C3", "text": "…", "reply": "…", "closed": 1}` |
| `peer` | Cellule d'un collègue en coédition : `{"at": "C4", "name": "Léa"}` |
| `retry` | Avec `msg` : affiche les boutons Réessayer et Annuler au lieu de OK |
| `dlg` | Fenêtre de dialogue au centre de la feuille : `{"titre": "…", "liste": [...], "hot": 3, "coche": [0], "lignes": [["Plage d'entrée", "$B$1:$B$11"]], "cases": [["Rapport détaillé", true]], "ok": "OK"}` |
| `slicer` | Segment ou chronologie d'un tableau croisé : `{"at": "F7:G10", "title": "Région", "items": [...], "on": [0], "kind": "time"}` |
| `bars`, `scale`, `icons` | Mise en forme conditionnelle : barres de données (`"B2:B6"`), nuances de couleurs (`{"r": "B2:E5", "inv": 1}`), jeux d'icônes (`{"r": "B2:B6", "hi": 0.001, "lo": 0}`) |
| `unbad` | Retire la couleur posée par `bad` |
| `arrows` | Flèches d'audit entre cellules : `[["C2", "E2"], ["D2", "E2"]]` |
| `nb` | Texte affiché dans la zone Nom, pour nommer une plage |
| `spark` | Mini-graphiques dans des cellules : `{"F2": {"r": "B2:E2", "type": "line"}}` |
| `fmt` | En plus des lettres déjà listées : h en-tête de tableau, z ligne à bande, g surbrillance verte |

### Graphiques

Une leçon avec graphique déclare un champ `graphique` (réglages de départ), puis chaque étape peut le modifier avec `chart`.

| Réglage | Effet |
|---|---|
| `type` | `col` histogramme, `bar` barres horizontales, `line` courbe, `pie` secteurs, `stack` empilé, `combo` combiné (`line`, `axis2`), `scatter` nuage de points, `box` boîte à moustaches (une boîte par plage de `series`, nom tiré de la cellule au-dessus ; quartiles calculés comme QUARTILE.INCLUS, croix = moyenne) |
| `eq` | Avec `trend` sur un nuage de points : affiche l'équation de la droite et le R² |
| `trend`, `names` | Courbe de tendance ; noms des séries (cellules ou textes) |
| `labels`, `series` | Plage des catégories et liste des plages de valeurs : `"A2:A5"`, `["B2:B5", "C2:C5"]` |
| `at` | Emplacement sur la feuille : `"D2:H8"`, ou `"all"` pour toute la feuille |
| `title`, `legend`, `axis`, `dlabels` | Titre, légende, axe, étiquettes de données |
| `min`, `max`, `step` | Échelle de l'axe |
| `hi` | Numéro de la catégorie mise en évidence (0 pour la première) |
| `color` | Couleur de la série : `r0` à `r5` |
| `selected` | Affiche les poignées de sélection |
| `panel`, `pick`, `spot` | Liste « Éléments de graphique », ligne cochée, zone illuminée (`title`, `legend`, `axis`, `plot`) ; valables pour une seule étape |

Dans une étape, `"chart": 1` affiche le graphique et `"chart": {"type": "line"}` change un réglage. Sur téléphone, le graphique se place automatiquement sous le tableau.

## Ajouter un logiciel

1. Ajoutez une entrée dans `content/logiciels.json`, avec `disponible: false` tant qu'il n'a pas de leçons.
2. Créez `content/<id>/categories.json` et les dossiers de leçons.
3. Écrivez son lecteur dans `src/` s'il ne ressemble pas à un tableur, et indiquez-le dans `lecteur`.
4. Passez `disponible` à `true` : l'accueil général, son accueil, le sitemap et la recherche le prennent en compte.

## Fichiers à télécharger

Chaque leçon qui contient au moins une formule reçoit un fichier `fichiers/excel/<id>.xlsx`, avec trois feuilles :
- **Consignes** : la cellule, la fonction à utiliser, le résultat attendu et un indice ;
- **Exercice** : les données de départ (`grille`) ;
- **Solution** : les mêmes données avec les formules, recopies comprises.

Sont exclues les rubriques Erreurs, Feuilles et noms et Formules dynamiques, ainsi que LAMBDA. Une fonction absente de la table de traduction de `src/xlsx.mjs` arrête la génération avec un message : il suffit de l'y ajouter.

## Leçons Word

Le lecteur `src/player-word.js` affiche des pages. Une leçon Word remplace `grille` par `document` : `{"pages": [[bloc, …], …], "nav": false, "tocAuto": false, "footer": null, "entete": null, "marques": false, "marges": {}, "sections": [], "numerotation": null, "styles": {}}`. Un bloc vaut `{"id": "h1", "s": "titre1", "txt": "Introduction"}` ; styles disponibles : `normal`, `titre`, `sous`, `manuel` (gras posé à la main), `titre1`, `titre2`, `titre3`, `toc` (sommaire, calculé à partir des titres), `vide` (ligne vide, ¶ si les marques sont affichées), `saut` (saut de page ou de section, visible seulement avec les marques ; libellé dans `txt`), `tableau` (lignes dans `lignes`, la première sert d'en-tête ; `tstyle` : `grille`, `accent`, `fonce` ; `ajuste` : ajusté au contenu), `image` (`img` : `stand`, `graphique` ou `plan`, dessins définis dans `IMG` du lecteur ; `largeur` en % ; `habillage` : `aligne` ou `carre`), `legende` (numérotée « Figure n : » automatiquement), `tof` (table des figures), `biblio` (bibliographie construite à partir des sources). Un paragraphe peut porter des notes et des citations dans `ins` : `{"t": "note", "id": "n1", "apres": "mot", "txt": "…"}` ou `{"t": "cit", "id": "c1", "src": "kotler", "apres": "mot"}`, placées après le mot `apres` ; les notes sont numérotées dans l'ordre du document. Une page dont un bloc porte `"orient": "paysage"` s'affiche en paysage ; une page vide disparaît. `numerotation` numérote les titres : `{"1": "I.", "2": "1)", "3": "a)"}` (le premier caractère donne le type : `I`, `i`, `1`, `a`, `A`). `styles` change l'apparence de départ d'un style : `{"titre1": {"taille": 24, "couleur": "#1c7a43", "gras": true, "majuscules": true}}` (taille en points).

| Champ d'étape | Effet |
|---|---|
| `at`, `sel` | Bloc visé par le curseur ; blocs sélectionnés (`"h2 h4"`). `at: "footer"` avec `page` vise un pied de page |
| `tab`, `btn`, `menu`, `rule`, `keys` | Comme pour Excel, avec le ruban de Word |
| `style` | Change le style de blocs : `{"h1": "titre1"}` |
| `add` | Insère des blocs : `[{"after": "p4", "block": {…}}]` |
| `show` | Affiche des blocs masqués (`"toc"` construit le sommaire) |
| `tocUpdate` | Met à jour le sommaire (sinon il reste figé, comme dans Word) |
| `nav` | Affiche ou masque le volet de navigation |
| `footer` | Numéros de page : `{"num": true, "first": true}` (pas de numéro sur la première page) |
| `edit` | Mode d'édition de l'en-tête et du pied de page |
| `entete` | Texte de l'en-tête : `{"txt": "à gauche", "droite": "à droite"}` (absent de la première page si `footer.first`) |
| `footer` (suite) | `{"txt": "…"}` ajoute un texte à gauche du numéro |
| `section` | Section qui commence à une page : `{"page": 3, "lien": false, "debut": 1}` (`lien` : « Lier au précédent » ; `debut` : « À partir de »). `footer.num` règle la première section |
| `marques` | Affiche ou masque les marques (¶, sauts) |
| `texte` | Change le texte d'un bloc : `{"sp": "Saut de section (page suivante)"}` |
| `ajoutPage` | Insère une page déjà remplie : `[{"page": 1, "blocs": [{…}, …]}]` (page de garde, par exemple) |
| `remove`, `move`, `insererPage`, `orient` | Supprime des blocs ; déplace un bloc (`{"id": "h5", "before": "x"}` ou `{"id": "h5", "page": 4}`) ; insère des pages vides (`[4, 5]`) ; oriente la page d'un bloc (`{"tbl": "paysage"}`) |
| `marges` | Marges en centimètres : `{"gauche": 3}` |
| `props`, `lignes` | Change des propriétés d'un bloc (`{"img": {"largeur": 45}}`) ; remplace les lignes d'un tableau |
| `insAjout`, `insSuppr` | Ajoute une note ou une citation (`[{"bloc": "p4c", "t": "note", …}]`) ; en retire une par son `id` |
| `sources` | Ajoute des sources : `{"kotler": {"court": "(Kotler, 2019)", "long": "Kotler, P. (2019)…"}}` (aussi dans `document.sources`) |
| `tofUpdate` | Met à jour la table des figures (`show: "tof"` l'insère) |
| `grille` | Avec `btn: "Tableau"`, anime la grille d'insertion : `[colonnes, lignes]` |
| `poignee` | Anime le redimensionnement d'une image par sa poignée d'angle |
| `groupe` | Groupe du ruban du bouton `btn`, quand deux boutons portent le même nom |
| `spot` | Met en évidence une zone : `onglets`, `ruban`, `doc`, `statut`, `nav`, `groupe:Police`, `onglet:Fichier` |
| `mot` | Avec `at`, sélectionne un mot ou une expression dans le paragraphe |
| `insAjout` (suite) | Aussi `{"t": "fmt", "mot": "…", "gras": true}` (`italique`, `souligne`, `faute`, `surligne`), `{"t": "rempl", "mot": "ancien", "par": "nouveau"}` (suivi des modifications), `{"t": "com", "mot": "…", "auteur": "…", "txt": "…"}` (commentaire dans la marge) |
| `forme` (suite) | Aussi `police`, `align` (`justify`, `center`), `interligne` (1,5 → `1.5`), `italique`, `apres` et `avant` (espacement en points), `retrait` (première ligne) et `retraitG` (gauche), en centimètres ; mêmes propriétés dans `modifStyle` et `document.styles`, y compris pour `normal` |
| `accepter`, `suivi` | Accepte toutes les modifications suivies ; état du bouton Suivi des modifications |
| `ensuite` | Bloc sur lequel la souris clique après le bouton (pinceau, par exemple) |
| `pdf`, `toast` | Affiche le document comme un PDF ouvert (`document.pdfNom`) ; petite notification |
| `dialog.okLabel` | Texte du bouton de validation (« Publier »…) |
| `voir` | Bloc à garder visible à l'écran en plus de la cible (page voisine) |
| `at: "header"` | Avec `page`, vise un en-tête |
| `couleur1` | Nouvelle couleur du style Titre 1 (raccourci de `modifStyle`) |
| `coauteurs` | Coédition : `[{"ini": "HB", "nom": "Hugo Bernard", "c": "#c2410c"}]` (aussi dans `document`) ; affiche les initiales et le bouton Partager (cible `partager`) à droite des onglets. Même champ dans PowerPoint |
| `presence` | Drapeau de couleur d'un coauteur sur un paragraphe : `{"p2": "HB"}` (`null` le retire). Dans PowerPoint, sur une miniature : `{"s3": "HB"}` |
| `versions` | Volet Historique des versions : `{"liste": [["Aujourd'hui, 16:42", "Hugo Bernard"]], "hot": 1, "restaurer": true}` (cibles `ver-1`, `ver-restaurer`) ; reste ouvert jusqu'à `"versions": null` |
| `insAjout` (commentaires) | `assigne` (« Attribué à … ») et `resolu` ; un `@Prénom Nom` dans le texte est mis en évidence |
| `modifStyle` | Modifie un style, donc tous ses blocs : `{"titre2": {"couleur": "#1c7a43", "taille": 18}}` |
| `forme`, `effacerForme` | Mise en forme posée à la main sur un bloc (`{"h3": {"couleur": "…"}}`) ; l'effacer (`"h3"`) |
| `numerotation` | Applique (ou retire avec `null`) la numérotation des titres |
| `ctx` | Menu affiché sous le bouton `btn` : `{"items": ["…", "Modifier…"], "hot": 1}` ; le curseur clique sur l'élément `hot` |
| `dialog` | Fenêtre de dialogue : `{"titre": "…", "lignes": [["Taille", "24"]], "hot": [0], "apercu": [[1, "I. Titre 1"]], "ok": true}`. Le curseur clique sur chaque ligne `hot` (la valeur passe de celle de l'étape précédente, ou de la troisième valeur de la ligne, à la nouvelle) ; `plus` : nombre de dernières lignes cachées derrière le bouton « Plus », puis sur OK si `ok`. Sans `ok`, la fenêtre reste ouverte pour l'étape suivante |

## Accessibilité

Vérifiée le 29 novembre 2026 avec axe-core (normes WCAG 2 A et AA), sans défaut sur 14 pages types, en mode clair et sombre. À conserver :
- lien « Aller au contenu » en tête de page (`.skip`, cible `#contenu`), en-tête `<header class="topbar">`, contenu dans `<main>` ;
- lien « Lire cette leçon en version texte » (`[data-open-text]`, visible au clavier seulement), qui ouvre `#etapes-texte` (toutes les étapes en texte) ;
- couleur de rubrique en texte : `var(--kt)` (assombrie en mode clair pour le contraste), jamais `var(--k)` seule pour du texte ;
- zones qui défilent (`#ribpanel`, `#wdoc`, `#wnav`) avec `tabindex="0"` et `aria-label` ;
- texte masqué pour les lecteurs d'écran : classe `.sr-only` ;
- bouton « Texte agrandi » (`#lisible`, `src/app.js`) : `data-lisible="1"` sur la racine, texte de base à 115 %, lettres et mots plus espacés, interlignes plus hauts ; mémorisé (`cpc-lisible`, lu dès l'en-tête de la page) ; activations comptées dans GoatCounter (`lisible-oui`) ;
- le sens ne repose jamais sur la seule couleur : ✓ et ✗ dans les cellules et les messages des exercices, coche sur les exercices réussis.

Nouvel audit le 4 décembre 2026 sur les 39 pages ajoutées ou touchées depuis le 1er décembre (axe-core, WCAG 2 A et AA, modes clair et sombre ; CLS sur ordinateur et téléphone) : contrastes corrigés dans les fenêtres Zotero et Google Forms et dans les noms de groupes du ruban (`.rg small`, pour tout le site), zone de formulaire Google Forms rendue focalisable (`.fbody`). Les libellés écrits de mémoire sont listés dans `outils/libelles-a-verifier.md` (produit par un script à partir des leçons) : à confronter aux vrais logiciels.

## Leçons « Bases de l'informatique »

Lecteur `src/player-pc.js` (même moteur que PowerPoint : ruban, menus `ctx`, fenêtres `dialog`, `keys`, `toast`, `spot`, `at`). Il dessine un bureau Windows avec une fenêtre et la barre des tâches (cibles `tache-explorateur`, `tache-navigateur`, `tache-word`). `document` : `app` (`word`, `explorateur`, `navigateur`, `gmail`), `titre` (fenêtre Word), `texte` (paragraphes Word), `chemin` (explorateur, ex. `["Ce PC","Documents","Stage"]`), `fichiers` (`{id, nom, t: docx|pdf|xlsx|pptx|zip|jpg|dossier, date, type}`), `web` (`{onglet, url, html}`), `mails` (boîte Gmail : `{de, objet, date, lu}`). Champs d'étape en plus : `app`, `titre`, `texte`, `chemin`, `fichiers`, `fichierAjout`, `mail` (fusionné dans le message en cours : `a`, `objet`, `corps`, `pj` ; `null` le ferme), `envoye`. Cibles Gmail : `g-nouveau`, `g-a`, `g-objet`, `g-corps`, `g-pj` (trombone), `g-fichier`, `g-envoyer` ; `spot` : `pv:titre`, `pv:page`, `pv:chemin`, `pv:liste`, `pv:url`, `pv:compose`. Les vues navigateur et Gmail masquent le ruban. App `onedrive` (site onedrive.live.com, bouton `o-nouveau`, colonne Partage tirée de `type`) ; `document.onedrive: true` ajoute « OneDrive - Personnel » dans l'explorateur et un nuage dans la barre des tâches (`tache-onedrive`). Un fichier peut porter `sync` (`nuage`, `local`, `toujours`) ; champs d'étape `sync` (`{"o2": "toujours"}`) et `partage` (`{"o1": "Partagé"}`).

## Leçons Zotero (Word, rubrique « Zotero pour le mémoire »)

Les leçons 1 à 4 (`installer-zotero`, `enregistrer-une-source-zotero`, `ajouter-un-livre-zotero`, `classer-ses-sources-zotero`) sont rangées dans Word mais jouées par le lecteur des bases de l'informatique : une leçon peut déclarer `"lecteur": "player-pc.js"`, qui remplace celui du logiciel (le générateur copie ce script dans `assets/`). Les leçons 5 et 6 (`citer-avec-zotero`, `bibliographie-avec-zotero`) utilisent le lecteur Word : `document.zotero: true` ajoute l'onglet Zotero au ruban (boutons Ajouter/modifier une citation, la bibliographie, Préférences du document, Actualiser). Un changement de style de citation se simule avec `sources` (nouveaux `court` et `long`, ex. « [1] »).

Application `zotero` du lecteur `player-pc.js` : `document.zotero` = `{"collections": [{"id","nom"}], "items": [{"id","type": livre|web|article,"titre","auteur","annee","source","isbn","url","tags","coll"}], "sel", "cur", "filtre"}`. Champs d'étape : `zot` (`cur` collection ouverte, `sel` document sélectionné, `filtre` étiquette, `collAjout`, `ajout` (documents), `modif` (`{id: {…}}`), `ranger` (`{"coll","items"}`)). Cibles : `z-item-<id>`, `z-coll-lib`, `z-coll-<id>`, `z-tag-<mot>`, `z-ident`, `z-connecteur` (icône du navigateur : `web.connecteur` = `article`, `livre`, `web` ou `defaut`, et `web.popup` = `[titre, ligne]`), `spot` : `pv:z-liste`, `pv:z-fiche`, `pv:z-coll`, `pv:z-tags`. Les sources des leçons sont fictives (Dumont 2024, Garnier 2022, Lumen).

## Site installable

`manifest.webmanifest` et `sw.js` sont générés à la racine du site par build.mjs (le script ne met rien en cache : pas de mode hors connexion, le site reste toujours à jour). Icônes : `favicon-192.png` et `icon-512.png` (produite par `outils/images_site.js`). Chaque page déclare le manifeste (`head()`). Le pied de page contient le lien caché « Installer l'application » (`[data-install]`) et son aide pour iPhone (`.inst-hint`) ; `src/app.js` les affiche quand le navigateur propose l'installation (événement `beforeinstallprompt`) ou sous Safari iPhone. Comptés dans GoatCounter : `installer-clic/navigateur` ou `installer-clic/iphone`, `app-installee`, et `app-ouverte` (une fois par session ouverte depuis l'icône). Le mode hors connexion n'est pas fait : il demande une stratégie de cache (réseau d'abord) pour ne pas servir d'anciennes leçons.

## Leçons Google Forms (Bases de l'informatique, rubrique « Questionnaires Google Forms »)

Application `forms` du lecteur `player-pc.js` : `document.forms` = `{"titre","desc","questions": [{"id","q","type": choix|cases|liste|echelle|courte|longue|section,"options","obl","valid","aller": {"Oui": "Section 2…"},"min","max"}], "onglet": questions|reponses|parametres, "sel", "params": [{"id","label","aide","val"}], "reponses", "resume": [{"id","q","data": [[libellé, nombre]]}], "accepte", "sheets", "envoi": {"lien","court"}}`. Champ d'étape `fo` : mêmes clés, plus `qAjout` (questions ajoutées à la fin), `qModif` (`{id: {…}}`), `params` (`{id: valeur}`), `envoi` (`null` ferme la fenêtre Envoyer). Cibles : `f-titre`, `f-desc`, `f-q-<id>`, `f-type-<id>`, `f-obl-<id>`, `f-plus-<id>`, `f-aller-<id>-<n>`, `f-ajout`, `f-section`, `f-envoyer`, `f-raccourcir`, `f-copier`, `f-tab-<onglet>`, `f-param-<id>`, `f-sheets`, `f-accepte`, `f-r-<id>` ; `spot` : `pv:f-questions`, `pv:f-resume`, `pv:f-params`, `pv:f-envoi`. La question sélectionnée (`sel`) est ramenée à l'écran. Page liée : `/questions/questionnaire-memoire-rgpd/` (points de vigilance RGPD, pas un avis juridique). Fil conducteur : le questionnaire de Léa (heures d'écran et notes), le même que la rubrique Statistiques d'Excel.

## Fenêtre générique, téléphone, fusion de cellules, filigrane (1er décembre 2026)

- Lecteur `player-pc.js`, application `fenetre` : `document.fen` = `{"titre","ico","bg","barre": [[id, libellé]], "html"}` (logiciel quelconque, par exemple Adobe Acrobat Reader) ; champ d'étape `fen` (clés remplacées). Classes utiles dans `html` : `pdfpg` (page PDF), `pdfsig` (cases de signature), `sig` (signature manuscrite), `pdftxt`, `pdfthumb` (vignette), `acbtn` (bouton). Les éléments portant `data-e` sont des cibles.
- Application `telephone` : `document.tel` (HTML de l'écran), champ d'étape `tel` ; classes `ph-top`, `ph-list`, `ph-row`, `ph-fab`, `ph-sheet`, `ph-dim`, `ph-cam`, `ph-doc`, `ph-shut`, `ph-bar`, `ph-save`, `ph-form`.
- Lecteur Excel : `fmt` accepte `w` (renvoyer à la ligne ; un `\n` dans la valeur va à la ligne) et `n` (fond bleu, barres d'un Gantt) ; champ d'étape `merge` (`["A1:D1"]`, `[]` pour annuler) affiche des cellules fusionnées ; boutons « Renvoyer à la ligne automatiquement » et « Fusionner et centrer ».
- Fichier Excel téléchargeable : une leçon peut déclarer `mfcXlsx` (`{"plage","formule","couleur"}`) pour écrire une mise en forme conditionnelle dans les feuilles Exercice et Solution ; `largeurs` est reporté dans le fichier (pixels ÷ 7).
- Lecteur Word : bloc `equation` (`eq` : HTML de la formule, classes `mfrac` fraction, `mbig` grand opérateur, `mbar` barre, `mph` case vide ; modifié par `props`), onglet Équation et bouton Insertion › Équation (4 décembre 2026).
- Lecteur PowerPoint : images `lampe`, `lampe-mode` (fond violet de suppression) et `lampe-sans` (sans fond), onglet « Suppression de l'arrière-plan » (4 décembre 2026).
- Lecteur Word : `insAjout` fmt accepte `exposant` et `indice` ; boutons x₂ et x² (Police) ; `document.filigrane` ou champ d'étape `filigrane` (texte, `null` pour retirer), bouton Conception › Filigrane.

## Questions fréquentes

`content/questions.json` : une page par question, publiée à `/questions/<id>/`, plus la page `/questions/` qui les regroupe par logiciel ; quatre questions sont mises en avant sur l'accueil (la première de chaque logiciel). Champs : `id`, `logiciel` (`informatique`, `word`, `excel`, `powerpoint` ou `multi`), `question` (titre), `titreSeo`, `reponse` (encadré « En bref », sert aussi de description pour Google), `blocs` (intertitre `h`, puis `p`, `liste` et/ou `etapes` : `[titre, texte, "logiciel/id-de-leçon" ou null]`), `conseil`, `parcours` (`"word/rediger-un-rapport"`), `lecons` (cartes en bas de page). Une leçon ou un parcours introuvable arrête la génération. Viser des questions qu'aucune leçon ne traite seule : sinon, la page ferait double emploi avec le `guide` de la leçon.

## Vitesse et stabilité de l'affichage

Vérifiées le 29 novembre 2026 : la stabilité visuelle (CLS, ce qui « saute » au chargement) est sous 0,1 sur 53 pages types, sur ordinateur et téléphone. À conserver :
- le bouton « Mode sombre » est écrit dans la page (pas seulement par le script) ;
- la grille Excel réserve sa hauteur (`sheetRows` dans build.mjs, variables `--rows-d` et `--rows-m`) ; le ruban aussi (`#ribwrap` : 103 px s'il est affiché, 35 sinon) ;
- sur téléphone, le fil d'Ariane tient sur une ligne et les boutons du haut n'affichent que leur icône ;
- les deux polices principales sont préchargées (`<link rel="preload">` dans `head()`) ;
- `assets/app.css` est publié sans commentaires ni retours à la ligne (la source reste `src/style.css`).
Tout nouvel élément dessiné par un script après le chargement doit avoir sa place réservée.

## Téléphone (8 décembre 2026)

57 % des visites se font sur téléphone (GoatCounter, 10 novembre – 8 décembre). Sous 640 px de large : en-tête de leçon resserré (titre plus petit, « Garder dans Mes leçons » réduit à l'étoile) ; barre de lecture (`.win .bar`) collée en bas de l'écran tant que la leçon est visible (`.win{overflow:clip}` pour que `position:sticky` fonctionne) ; au premier clic sur Lecture, `src/app.js` fait défiler la page pour faire entrer la fenêtre et sa phrase ; hauteur de la zone Word ramenée à 340 px et des leçons des bases de l'informatique à 420 px. Zones à toucher : liens du fil d'Ariane et points de progression (`.seg`) hauts de 24 px. Les points de progression restent étroits quand une leçon a beaucoup d'étapes : les boutons précédent et suivant, de taille suffisante, donnent la même fonction (exception « équivalent » de la règle WCAG 2.5.8). Le bouton « Par où commencer ? » des accueils ouvre la première leçon dans son parcours (`?parcours=…`). Pages Word sur téléphone : `zoom` de 0,92 (texte d'environ 10,5 px, contre 8 px avant), 0,72 quand le volet de navigation est ouvert ; la page défile vers la cible de chaque étape (vérifié sur les 39 leçons Word jouées par le lecteur Word : cible visible à au moins 85 % à chaque étape).

## Liens entre logiciels

`content/liens-logiciels.json` liste des paires de leçons de logiciels différents (`["word/exporter-en-pdf", "powerpoint/exporter-en-pdf-powerpoint"]`). Chaque leçon de la paire affiche l'autre dans « Voir aussi », avec la mention « Dans Word », « Dans PowerPoint »… Une leçon d'un logiciel non publié n'est pas affichée ; un identifiant introuvable arrête la génération.

## Leçons PowerPoint

Le lecteur `src/player-ppt.js` reprend celui de Word (ruban, menus `ctx`, fenêtres `dialog`, `spot`, `keys`, `toast`) et affiche des diapositives 16:9 avec leurs miniatures. Une leçon PowerPoint a un `document` : `{"theme": "office", "slides": [diapositive, …], "pied": null, "logo": false, "notesVue": false}`. Thèmes : `office`, `facette`, `ion` (définis dans `src/style.css`, classes `th-…`). Une diapositive vaut `{"id": "s2", "layout": "titre-contenu", "notes": "…", "trans": "Fondu", "el": [élément, …]}` ; dispositions : `titre`, `titre-contenu`, `deux`, `titre-seul`, `section`, `vide`. Un élément vaut `{"id": "s2-t", "k": "titre", "txt": "…"}` ; types : `titre`, `sous`, `texte`, `puces` (`items`, un sous-niveau s'écrit `["texte"]`), `image` (`img` : dessin de `IMG`), `tableau` (`lignes`). Sans texte, l'élément affiche « Cliquez pour ajouter… ». `anim` : numéro d'animation (avec `par: true` sur des puces, une animation par ligne : `anim`, `anim`+1…). Mise en forme d'un élément : `gras`, `couleur` (code couleur), `taille` (multiplicateur, 1.2), `puce` (`rond`, `carre`, `coche`, `num`). Image : `cropMode` (poignées de rognage), `crop: "carre"`, `style: "ombre"`. Autres types : `graph` (`barres`: `[["Mars", 2150], …]`), `smart` (SmartArt processus, `items`, `multi: true` pour des couleurs vives).

Champs d'étape propres à PowerPoint : `at` (id d'un élément ou d'une diapositive, cliqué par le curseur ; devient la diapositive en cours ; `notes` vise le bouton Notes de la barre d'état), `cur` (diapositive affichée), `theme`, `textes` (`{"s2-t": "texte"}` ou une liste pour des puces), `props` (champs à fusionner dans un élément ou une diapositive), `ajout` (`[{"slide": {…}, "after": "s1"}]` ou `[{"copie": "s3", "id": "s4", "after": "s3"}]`), `suppr` (ids de diapositives), `move` (`[{"id": "s4", "before": "s2"}]`), `dispo` (`{"s2": "deux"}`), `elAjout` (`[{"slide": "s2", "el": {…}}]`), `elSuppr`, `vue` (`normal`, `masque` : masque et dispositions, ids `m`, `m-t`, `m-c` ; `diaporama` ; `noir` ; `presentateur` ; `pdf`), `build` (nombre d'animations déjà jouées en diaporama), `pied` (`{"txt": "…", "num": true, "saufTitre": true}`), `logo`, `police` (`georgia`, `trebuchet`, `arial`), `couleurs` (`vert`, `violet`), `chrono` (minuteur du mode Présentateur), `notesVue`, `poignee` (glisser une poignée de l'image). Autres champs : `impr` (vue `impression` : `pleine`, `3`, `6`, `notes`), `gris` (nuances de gris), `coach` (conseil du Coach de l'orateur affiché en diaporama). Élément `forme` : bloc positionné librement (`x`, `y`, `w`, `h` en % de la diapositive, `txt`, `sous`) ; une diapositive avec `guides: true` affiche les repères d'alignement rouges. Dans la vue `impression`, les cibles cliquables sont `impr-mise`, `impr-couleur` et `impr-go`. `spot` accepte aussi `miniatures` et, en mode Présentateur, `pv:cur`, `pv:minuteur`, `pv:suivante`, `pv:notes`. Les vues plein écran masquent le ruban.

## Compteur de visites

`site.json` peut contenir `"goatcounter": "<code>"`, le code du compte GoatCounter (gratuit, sans cookies, donc sans bandeau de consentement). Chaque page générée charge alors le compteur. Sans ce champ, aucun compteur. Les statistiques se consultent sur `https://<code>.goatcounter.com`.

Traducteur de formules anglais ↔ français (`/excel/traduire-une-formule-anglais-francais/`, fonction `tradPage` de build.mjs, moteur `src/traducteur.js`) : traduit dans le navigateur les noms de fonctions, `,` ↔ `;`, le point décimal, VRAI/FAUX, les valeurs d'erreur (#VALEUR!…), `Sheet1!` ↔ `Feuil1!`, `Table1[…]` ↔ `Tableau1[…]` et ses mots-clés (#En-têtes…), les codes de format de TEXTE (aaaa, jj). Le sens est détecté automatiquement (boutons pour le forcer). Les fonctions viennent de `fonctions.json` (avec lien vers la leçon) et de `content/excel/traduction.json` (fonctions en plus, sans leçon ; un doublon arrête la génération). Les exemples de la page sont traduits au moment de la génération par le même moteur. Compté dans GoatCounter : `traduction-formule` (une fois par visite) et `traduction-copiee`. Lien depuis l'accueil Excel, la page des fonctions en anglais et la ligne « En anglais » des leçons.

« Quelle fonction utiliser ? » (`/excel/quelle-fonction-utiliser/`, fonction `besoinPage` de build.mjs, filtre `src/besoins.js`) : `content/excel/besoins.json` liste des thèmes (`id`, `titre`, `items`), chaque besoin valant `[phrase, fonction, formule d'exemple, explication, id de la leçon, mots pour la recherche]`. Une leçon introuvable arrête la génération. La recherche de la page utilise `cpcMatch` ; une recherche sans résultat est comptée `recherche-vide/quelle-fonction/<recherche>`. Lien en tête des « Outils gratuits » de l'accueil et sur l'accueil Excel.

Avis sous chaque leçon (`#avis`, `src/app.js`) : « Oui » compte `avis-oui/<page>` ; « Non » compte `avis-non/<page>` puis demande la raison (Trop rapide, Pas clair, Pas ce que je cherchais), comptée `avis-raison-<raison>/<page>`. « Trop rapide » rappelle le bouton de vitesse. La réponse est mémorisée dans le navigateur (`cpc-avis`).

Recherche (`src/app.js`, utilisée par `src/root.js` et `src/home.js`) : `cpcMatch(q, texte)` accepte les accents absents, les synonymes (liste `SYN` : « table des matières » = sommaire, « page vide » = page blanche, « recherche v » = RECHERCHEV…), une faute de frappe (une lettre pour un mot de 5 lettres ou plus, deux à partir de 8), et ignore les petits mots (`STOP`). Les mots de 2 lettres ou moins doivent être entiers (« si » ne trouve pas « simple »). `cpcScore` classe les résultats : titre identique, puis titre qui commence par la recherche, titre qui la contient, tous les mots trouvés, description. Pour un nouveau synonyme, l'ajouter dans `SYN`. Une recherche de 3 lettres ou plus sans résultat est comptée une fois dans GoatCounter, 1,5 s après la frappe : `recherche-vide/<lieu>/<recherche>` (`accueil`, `excel`, `word`…). Ces recherches disent quelles leçons manquent.

« Mes leçons » (favoris, `src/app.js`) : bouton étoile « Garder dans Mes leçons » sous le titre de chaque leçon (`[data-fav]`). La liste est gardée dans le navigateur (`cpc-favoris`, 30 leçons au plus) et affichée en haut de l'accueil général (toutes) et de l'accueil de chaque logiciel (les siennes), par `favBlock` de build.mjs : un petit script écrit dans la page l'affiche avant le premier rendu, pour que rien ne saute. Chaque ajout est compté dans GoatCounter (`favori-ajout/<logiciel>/<id>`).

## Exercices interactifs

`content/<logiciel>/exercices.json` liste les exercices, dans l'ordre. Chaque exercice génère `/<logiciel>/<id>/` (l'id commence par `exercice-`), et la page `/<logiciel>/exercices/` les regroupe. Champs : `id`, `titre`, `resume`, `lecon` (leçon liée, qui affiche « Entraînez-vous »), `consigne`, `grille`, `cible` (cellule où taper la formule), `recopie` (cellules où la formule est recopiée pour vérification), `solution` (formule de référence : les résultats attendus sont calculés à partir d'elle), `format` (`€`, `%`, `0,00` ou rien), `indice`, `bravo`, `explication` (corrigé visible), `fonction`, `dollar` (conseiller les $ si la recopie échoue), `exige` et `exigeMsg` (motif obligatoire dans la formule, par exemple `F\\$2`).

Le moteur `src/exercices.js` calcule les formules en français. Fonctions connues : SOMME, MOYENNE, MIN, MAX, NB, NBVAL, ABS, ARRONDI, SI, ET, OU, NB.SI, SOMME.SI, MOYENNE.SI, RECHERCHEV. Pour un exercice avec une autre fonction, ajoute-la dans `FN` et dans `call`. Chaque réussite est comptée dans GoatCounter (`exercice-reussi/<id>`) et mémorisée dans le navigateur (`cpc-ex`).


## Modèles à télécharger

Pages `/modeles/` (liste) et `/modeles/<id>/`, décrites dans `content/modeles.json` : `logiciel`, `fichier` (dans `src/modeles/`), `titre`, `court` (nom court pour la tuile de l'accueil), `titreSeo`, `resume`, `apercus` ([image de `src/modeles/images/`, légende, `"large"` facultatif pour une image sur toute la largeur]), `contenu` ([texte, `logiciel/idLeçon` ou null] : chaque réglage renvoie à sa leçon), `etapes`, `lien` (parcours conseillé ou null), `faq`. Le générateur copie les fichiers et les images dans `fichiers/modeles/`, relie les pages par une tuile (fonction `modTile`) : sur l'accueil général, sous le choix du logiciel, avec tous les modèles ; sur l'accueil de chaque logiciel, avec ses seuls modèles (un seul : lien direct vers sa page) et l'accueil du logiciel, et compte chaque téléchargement dans GoatCounter (`telechargement-modele/<id>`).

Les fichiers sont produits par des scripts Python, à relancer après une modification puis à publier (ils ne tournent pas dans le workflow) :
- `python3 outils/modele_rapport.py` → `src/modeles/rapport-de-stage.docx` (python-docx) : section 1 sans numéro (page de garde, remerciements, sommaire, table des figures), section 2 numérotée à partir de 1, titres I. 1) a) liés aux styles Titre 1 à 3, consignes en style de caractère « Consigne » (gris italique). Attention à l'ordre des éléments XML : Word refuse un fichier où il n'est pas respecté.
- `python3 outils/modele_memoire.py` → `src/modeles/memoire.docx` : même base que le rapport, avec les règles retenues après lecture de guides universitaires (en tête du script) : Times New Roman 12, interligne 1,5, notes de bas de page en 10 (partie `footnotes.xml` ajoutée, avec une note d'exemple), style Citation pour les citations longues, légende des tableaux au-dessus et des figures au-dessous, engagement de non-plagiat, résumé et abstract, sigles, listes des figures et des tableaux.
- `python3 outils/modele_lettre.py` → `src/modeles/lettre-de-motivation-stage.docx` : une page (le script des aperçus s'arrête si elle déborde), disposition classique, paragraphes vous / moi / nous / conclusion.
- `python3 outils/modele_compte_rendu.py` → `src/modeles/compte-rendu-de-reunion.docx` : une page, tableaux à largeurs fixées (grille + `cantSplit`), pied de page « page X sur Y ».
- `python3 outils/modele_soutenance.py` → `src/modeles/soutenance-de-stage.pptx` (python-pptx) : 10 diapositives 16:9, masque réglé (thème « Clic par clic », bandeau, titres verts), pied de page et numéro copiés des espaces réservés de la disposition, conseils d'oral dans les notes.
- `python3 outils/modele_candidatures.py` → `src/modeles/suivi-candidatures-stage.xlsx` (openpyxl) : tableau `Candidatures`, liste déroulante, mise en forme conditionnelle, nom `DelaiRelance` (Bilan!B12), formules écrites en anglais.
- `python3 outils/apercus_modeles.py` → images d'aperçu (LibreOffice pour le Word et le PowerPoint ; feuille dessinée en HTML avec un exemple pour l'Excel).
Les modèles sont vides, avec des consignes en gris (choix du propriétaire).

Accueil général : sous la tuile des modèles, une section « Outils gratuits » (fonction `toolsTile` de build.mjs) relie le traducteur de formules, la page des fonctions en français et en anglais et les exercices Excel. Pour un nouvel outil, ajoute-le dans cette fonction.

## Glossaire

`content/glossaire.json` : une entrée par mot (`id`, `mot`, `logiciel` parmi excel, word, powerpoint, informatique, `court` (une phrase, sert de description et dans la recherche), `definition`, `exemple`, `lies` (ids d'autres mots), `lecons` (`logiciel/idLeçon`, au moins une), `motsCles` (synonymes pour la recherche)). Le générateur produit `/glossaire/<id>/` et l'index `/glossaire/` (avec un filtre), ajoute les mots en tête des résultats de la recherche de l'accueil, une carte dans « Outils gratuits », et une ligne « Glossaire : … » sous le guide de chaque leçon citée dans `lecons`. Un mot lié ou une leçon introuvable arrête la génération.

## Nouveautés

`content/nouveautes.json` : liste de nouveautés écrite à la main, du plus récent au plus ancien ou dans le désordre (la page trie par date). Champs : `date` (`AAAA-MM-JJ`), `titre`, `texte` (une ou deux phrases), `liens` (facultatif : `["texte", "adresse/depuis/la/racine/"]`). Un lien vers une page inexistante arrête la génération. Le générateur produit `/nouveautes/` (groupée par date) et une carte « Nouveautés » dans « Outils gratuits » de l'accueil général. À mettre à jour après chaque ajout important.

## Demander une leçon

`askLink` et `askLine` de build.mjs : lien « Demandez-la » vers une nouvelle issue GitHub préremplie (titre « Demande de leçon : … », corps avec deux questions). Placé sous « Outils gratuits » de l'accueil général, sous les modèles de chaque accueil de logiciel, et après « Aucune leçon ne correspond à votre recherche » (le texte cherché est alors ajouté au titre, au clic, par `src/app.js`). Il faut un compte GitHub gratuit. Clics comptés dans GoatCounter : `demande-lecon/<lieu>` (`accueil`, `excel`, `word`…). Les demandes se lisent sur https://github.com/mehdinourreddine62/clic-par-clic/issues.

## Identité visuelle (29 novembre 2026)

Direction « bleu nuit » choisie par le propriétaire : couleur du site `--accent` #2f4b7c (clair) / #8fb0da (sombre), fonds gris-bleu (`--bg`, `--line`, `--muted` dans `src/style.css`). Les fenêtres des leçons (`.win`) et les feuilles d'exercice (`.xsheet`) gardent le vert d'Excel : elles redéfinissent `--accent` pour imiter le logiciel ; ne pas les rattacher à la couleur du site.
Logo : curseur de souris avec onde de clic dans un carré bleu nuit (`LOGO` dans build.mjs, `src/favicon.svg`), nom « Clic par <span>clic</span> ». Accroche : « Vos logiciels, clic par clic. » et « Excel, clic par clic. »… (`titreHero` dans `content/logiciels.json`).
Accueil : démonstration animée en CSS seul (`DEMO` dans build.mjs, styles `.hdemo` / `hd-*`), décorative (`aria-hidden`), à l'arrêt si l'utilisateur réduit les animations, masquée sous 380 px. Léa Martin y apparaît en avatar (`LEA`). Pas de mention « créé par un enseignant » (choix du propriétaire).
Icônes PNG et images de partage : `node outils/images_site.js` les redessine (`src/favicon-48.png`, `favicon-192.png`, `apple-touch-icon.png`, `src/og/og-*.png`).
