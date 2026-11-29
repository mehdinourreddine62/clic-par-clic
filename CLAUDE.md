# Clic par clic

Site gratuit de leçons Excel animées, pour des étudiants. Publié avec GitHub Pages :
https://mehdinourreddine62.github.io/clic-par-clic/

Le `README.md` décrit l'organisation des fichiers et tous les champs d'une leçon. Lis-le avant de modifier quoi que ce soit.

## Le propriétaire

- Il crée le site pour ses étudiants, avec l'ambition de le faire connaître plus largement.
- Il préfère des réponses directes, claires et factuelles, en français, sans fioritures.
- En cas de doute sur ce qu'il veut, pose-lui la question avant de te lancer.
- Avant une série de leçons, propose-lui d'abord la liste ; il répond oui ou non par élément.

## Le public

- Des étudiants, tous sur **Excel Microsoft 365 ou la dernière version**, en français, sur Windows. Les fonctions récentes (RECHERCHEX, SI.CONDITIONS, LET…) sont donc utilisables.
- Lire beaucoup de consignes les démotive : l'animation doit porter l'explication.

## Règles de rédaction des leçons

- **Une seule phrase courte par étape** (environ 125 caractères au plus), sans abréviation, au vouvoiement.
- Noms de fonctions et de menus **en français**, séparateur `;`, virgule décimale.
- Des données réalistes et cohérentes ; les résultats affichés doivent être exacts (calcule-les).
- Montrer le geste : `drag`, `btn`, `keys`, `fill`, `mark` plutôt que du texte.
- Pas de nombre de leçons écrit en dur dans les textes de l'accueil : il évolue.
- Les leçons les plus recherchées (toutes, depuis le 29 novembre 2026 : Excel, Word, PowerPoint et Bases de l'informatique) ont un `titreSeo`, un `guide` (texte visible pour Google) et des `voirAussi`. Fais de même pour toute leçon qui vise une recherche fréquente.

## Organisation

- **Plusieurs logiciels** : `content/logiciels.json` les déclare (voir le README). L'accueil général (`/`) est neutre, sans nom de logiciel limitant : il propose le choix du logiciel et une recherche globale. Chaque logiciel a son accueil (`/excel/`, `/word/`…).
- **Ne change jamais les adresses existantes** : `/excel/<id>/` doit rester stable. Les anciens liens de l'accueil (`#theme-…`, `#routes`, `#<id>`) sont redirigés par `src/root.js` vers `/excel/`.

- Rubriques Excel : `content/excel/categories.json` (nom, couleur, icône, famille affichée sur l'accueil).
- Leçons : `content/excel/<NN-rubrique>/<NN-id>.json`. L'`id` devient l'adresse `/excel/<id>/` et ne doit jamais changer une fois publié (référencement, liens partagés).
- Parcours guidés : `content/excel/parcours.json`.
- Lecteur animé : `src/player.js` ; accueil : `src/home.js` ; commun : `src/app.js` ; style : `src/style.css`.
- Fichiers Excel à télécharger : générés par `src/xlsx.mjs` pour chaque leçon contenant une formule (hors rubriques Erreurs, Feuilles et noms, Formules dynamiques, et LAMBDA). Une fonction absente de la table de traduction FN arrête la génération : ajoute-la.
- **Ne modifie jamais à la main** `index.html`, `excel/`, `word/`, `assets/`, `fichiers/`, `sitemap.xml`, `404.html`, `favicon.ico`, `racine/`, `dates.json`, `mentions-legales/` : ils sont générés. `dates.json` garde l'empreinte de chaque page pour dater le sitemap (`lastmod`) : une page modifiée prend la date du jour. L'icône du site vient de `src/favicon.svg` et des PNG de `src/`.

## Générer, vérifier, publier

1. `node build.mjs` (Node 18 ou plus, aucune dépendance).
2. Vérifie avec Playwright (préinstallé) en ouvrant les pages en `file://…/excel/<id>/index.html` :
   - appelle `showStatic(i)` pour chaque étape, sans erreur JavaScript ;
   - regarde des captures de chaque nouvelle étape, sur ordinateur (1280 px) et téléphone (400 px), sans débordement horizontal ;
   - pour une page ouverte avec `?parcours=…`, utilise le chemin complet `…/index.html?parcours=…`.
3. Pour les fichiers Excel : LibreOffice est souvent installé. Convertis la feuille Solution en CSV et compare les résultats aux valeurs de la leçon. Écarts connus et normaux : AUJOURDHUI et MAINTENANT, RECHERCHEX et TEXTE.AVANT/APRES inconnus de LibreOffice 24.2, codes de format français (`jjjj`) lus en anglais.
4. Publie sur `main` : un workflow GitHub régénère le site puis GitHub Pages le déploie. Vérifie que les deux exécutions réussissent (`gh run list --repo mehdinourreddine62/clic-par-clic`).
5. Rends compte simplement : ce qui a été ajouté, ce qui a été vérifié et comment, ce qui n'a pas pu l'être.

## Référencement

- Titres : `fitTitle` (build.mjs) les ramène à 60 caractères au plus ; garde les `titreSeo` courts.
- Bouton « Partager » (en haut de chaque page, et sous chaque leçon, mis en évidence à la dernière étape) : menu de partage du téléphone, sinon lien copié ; chaque partage est compté dans GoatCounter comme événement `partage/…`.
- Avis « Cette leçon vous a aidé ? Oui / Non » dans l'encadré sous chaque leçon : compté dans GoatCounter comme `avis-oui/…` ou `avis-non/…` ; après « Non », la raison est demandée (Trop rapide / Pas clair / Pas ce que je cherchais), comptée comme `avis-raison-trop-rapide/…`, `avis-raison-pas-clair/…` ou `avis-raison-pas-ce-que-je-cherchais/…` (fait le 29 novembre 2026 ; « Trop rapide » rappelle le bouton de vitesse) ; mémorisé dans le navigateur (`cpc-avis`). Consulter ces chiffres avec le propriétaire pour choisir les leçons à améliorer.
- Polices hébergées sur le site (`src/fonts/`, licence SIL OFL, jeux latins), déclarées en tête de `src/style.css` : plus aucun appel à Google Fonts.
- Lecture à voix haute : bouton haut-parleur dans la barre des leçons (Excel et Word), code commun dans `src/app.js` (`cpcSay`, `cpcSayText` qui adapte la prononciation : Ctrl, ›, B2:B6, ;, $…). Voix française installée sur l'appareil seulement (`localService`), bouton masqué sinon ; choix mémorisé (`cpc-voix`) ; en lecture automatique, l'étape suivante attend la fin de la phrase. Activations comptées dans GoatCounter (`voix-oui`). Une phrase mal prononcée : corriger `cpcSayText`.
- Accessibilité (29 novembre 2026, voir le README) : lien « Aller au contenu », version texte des leçons au clavier, bouton « Texte agrandi » (`lisible-oui` dans GoatCounter), ✓/✗ en plus des couleurs ; audit axe-core sans défaut sur 14 pages types. Garder ces règles pour toute nouvelle page.
- Stabilité de l'affichage (29 novembre 2026, voir le README) : CLS sous 0,1 sur 53 pages types ; places réservées pour la grille Excel et le ruban, polices préchargées, CSS allégée. PageSpeed (mobile, accueil, 29 novembre 2026) : 100 en performances, accessibilité, bonnes pratiques et SEO ; FCP et LCP 1,1 s ; seule remarque : 15 Kio de CSS inutilisée par page (feuille commune à tout le site, à laisser ainsi).
- Vitesse : bouton « 1× » dans la barre des leçons (0,75×, 1×, 1,5×), mémorisé (`cpc-vitesse`). `wait()` de `src/app.js` divise toutes les attentes par la vitesse, et les déplacements de la souris animée utilisent `--mv` / `--mv2` : garde ces deux règles si tu ajoutes une animation. La voix suit (débit 0,9 à 1,2).
- Noms anglais des fonctions : `content/excel/fonctions.json` (français, anglais, description, groupe). Le générateur affiche « En anglais : … » sous le titre des leçons de fonctions, ajoute les noms anglais à la recherche, et produit la page `/excel/fonctions-francais-anglais/`. Pour une nouvelle fonction, ajoute-la dans ce fichier.
- Traducteur de formules anglais ↔ français (29 novembre 2026) : `/excel/traduire-une-formule-anglais-francais/`, moteur `src/traducteur.js`, fonctions en plus dans `content/excel/traduction.json` (voir le README). Mis en avant sur l'accueil général dans la section « Outils gratuits » (`toolsTile`), avec les fonctions en anglais et les exercices, à la demande du propriétaire (il le trouvait difficile à trouver).
- Modèles à télécharger (29 novembre 2026, voir le README) : `/modeles/`, `content/modeles.json`, fichiers produits par `outils/*.py` dans `src/modeles/`. Faits : rapport de stage Word (revu le 29 novembre 2026 face à des guides de rapport de stage : sigles et glossaire, résumé facultatif, notes, citations, tableau légendé), mémoire Word (normes tirées de guides universitaires, voir le script), lettre de motivation de stage Word (une page, ouverte sans erreur dans Word), soutenance de stage PowerPoint, suivi des candidatures de stage Excel. Modèles vides avec consignes en gris (choix du propriétaire). Les fichiers ont été ouverts sans erreur par le propriétaire dans Word, Excel et PowerPoint (29 novembre 2026), après correction des noms de colonnes du tableau Excel (openpyxl écrivait « Column1… », Excel proposait alors de réparer le fichier) ; mémoire et nouveau rapport de stage (avec notes de bas de page) ouverts sans erreur dans Word. Reste validé mais pas fait : compte rendu de réunion. Exposé de groupe PowerPoint écarté par le propriétaire le 29 novembre 2026 (« pas intéressant pour le moment »).
- Dans une leçon Excel, `largeurs` est en pixels : `{"B": 120}`.
- Les pages appellent `assets/*.css|js?v=<empreinte>` (fonction `write` de build.mjs) : le navigateur recharge les scripts après chaque publication.
- Images de partage : `src/og/og-<logiciel>.png` et `og-site.png` (1200 × 630), dessinées en HTML puis capturées avec Playwright. Pour un nouveau logiciel, ajoute son image.
- Search Console est configuré sur l'adresse ci-dessus (balise de validation dans `site.json`). Le sitemap est généré automatiquement.
- Le propriétaire ne veut **pas de nom de domaine payant**.
- Mentions légales : page générée par build.mjs (`/mentions-legales/`), liée dans le pied de chaque page. Éditeur anonyme (choix du propriétaire, site non professionnel), contact par les issues GitHub du dépôt, hébergeur GitHub, GoatCounter sans cookie, polices hébergées sur le site. À mettre à jour si le site change (publicité, formulaire, nouveau service tiers).
- Après un ajout important, rappelle-lui de renvoyer `sitemap.xml` dans Search Console et propose quelques adresses à soumettre via « Inspection de l'URL ».

- **Nom et icône dans Google** : Google lit le nom du site et l'icône sur `https://mehdinourreddine62.github.io/`. Cette page vient du dépôt séparé `mehdinourreddine62/mehdinourreddine62.github.io` (propriété Search Console validée le 17 novembre 2026). Son contenu est généré ici dans `racine/` : copie de l'accueil, avec `<base>` vers `/clic-par-clic/`, une adresse canonique propre et un `robots.txt` qui indique le sitemap. Ce dépôt-là a son propre workflow (`.github/workflows/accueil.yml`) qui recopie chaque jour vers 6 h (heure de Paris), sans clé, le dossier `racine/` de clic-par-clic, qui est public. On peut aussi le lancer à la main (onglet Actions). Attention : GitHub suspend les tâches programmées d'un dépôt resté 60 jours sans activité ; il envoie alors un courriel, et il suffit de réactiver le workflow.

## État et suite

Pause sur Excel depuis novembre 2026 pour mesurer l'audience. Le site accueille désormais plusieurs logiciels ; Word est le prochain. Excel compte 170 leçons, 23 rubriques, 5 parcours, 4 cas pratiques et 66 fichiers Excel ; Word, 19 leçons en 5 rubriques et 1 parcours ; PowerPoint, 18 leçons en 4 rubriques et 1 parcours ; Bases de l'informatique, 15 leçons en 3 rubriques et 1 parcours.

Reste à faire, dans l'ordre envisagé :
1. Référencement (27 novembre 2026) : Google ne connaissait que 14 pages sur 225 au 23 novembre (sitemap pas encore lu, envoyé correctement le 27). Fait : descriptions raccourcies, liens entre logiciels (`content/liens-logiciels.json`), `guide` pour 90 leçons Excel de plus en trois lots de 30. Les 18 dernières leçons Excel ont reçu leur `guide` le 29 novembre 2026 : toutes en ont un. Reste : analyser Search Console quand il y aura des données (requêtes en page 2 ou 3), liens entrants (texte de présentation à rédiger pour le propriétaire). Fait le 29 novembre 2026 : 18 pages de questions fréquentes, dont 6 sur les bases de l'informatique (`content/questions.json`, `/questions/`, voir le README), en lien sur l'accueil. Certificat de fin de parcours écarté par le propriétaire le 29 novembre 2026 (le site n'est pas encore une référence de formation) : ne pas le reproposer avant qu'il en reparle.
2. Compteur de visites : fait le 17 novembre 2026, GoatCounter, compte `clicparclic` (`site.json`), statistiques sur https://clicparclic.goatcounter.com. Le consulter avec le propriétaire avant de décider de la suite (dons, contenus payants : il y pense à long terme, sans publicité de préférence).
3. Fait le 18 novembre 2026 : cas pratiques « Facture » (`cas-facture`, en fin du parcours formules-indispensables) et « Analyse de ventes » (`cas-analyse-de-ventes`, en fin du parcours analyser-des-donnees), mis en avant sur l'accueil.
4. (fusionné avec le point 3)
5. Exercices interactifs : fait le 18 novembre 2026, 10 exercices Excel (`content/excel/exercices.json`, moteur `src/exercices.js`, page `/excel/exercices/`, voir le README). Réussites comptées dans GoatCounter (`exercice-reussi/…`). Pour en ajouter, proposer d'abord la liste au propriétaire.
6. **Word (priorité du propriétaire, pour ses étudiants : rapport de stage, mémoire et CV ; lettres et comptes rendus secondaires)** : publié (`disponible: true`) depuis le 17 novembre 2026, chaque leçon avec `guide` et `voirAussi`. Rubrique Découvrir Word (lot 3, famille Débuter, en tête) : écran et ruban, mettre en forme le texte, raccourcis clavier. Rubrique Structurer : styles de titres, modifier un style, numéroter les titres I. 1) a), sommaire automatique. Rubrique Paginer (lot 1) : numéroter les pages, numéroter à partir de la page 3, sauts de page et de section, en-têtes et pieds de page, marges et orientation. Rubrique Contenu (lot 2) : insérer un tableau, insérer une image, légendes et table des figures, notes de bas de page, citations et bibliographie. Rubrique Relire et finaliser (lot 3) : suivi des modifications et commentaires, exporter en PDF. Deux d'entre elles sont mises en avant dans `content/accueil.json`. Lecteur : `src/player-word.js` (pages, ruban, styles et leur modification, Titre 3, numérotation des titres, volet de navigation, sommaire, pieds de page, menus contextuels, fenêtres de dialogue avec bouton « Plus », sections, en-têtes, marques ¶, sauts, tableaux simples, pages en paysage, marges, tableaux avec styles, images avec habillage, légendes, table des figures, notes, citations, bibliographie, zones mises en évidence, mise en forme d'un mot, suivi des modifications, commentaires, aperçu PDF). Parcours Word « Rédiger un rapport ou un mémoire » (`content/word/parcours.json`, id `rediger-un-rapport`, 18 leçons, mis en avant sur l'accueil) fait le 17 novembre 2026. La leçon CV a été abandonnée par le propriétaire (« pas très utile ») : la liste Word validée est terminée. Pour la suite de Word, lui proposer d'abord une liste. Le nom « Clic par clic » a été choisi pour convenir à tous les logiciels.
7. **PowerPoint** : publié (`disponible: true`) le 27 novembre 2026. 18 leçons en 4 rubriques (Découvrir PowerPoint, Concevoir les diapositives, Transitions et animations, Présenter et partager), toutes avec `guide` et `voirAussi` ; le 29 novembre, ajout de : diapositives à partir d'un plan Word, aligner et répartir, Coach de l'orateur, imprimer des documents. Parcours « Préparer sa soutenance » (`content/powerpoint/parcours.json`, id `preparer-sa-soutenance`, 18 leçons, mis en avant sur l'accueil). `mode-presentateur` et `masque-des-diapositives` mises en avant ; image `src/og/og-powerpoint.png`. Lecteur `src/player-ppt.js` (voir le README). Fil conducteur : la soutenance de Léa Martin (stage chez Lumen), comme pour Word. Non retenus le 29 novembre : cas pratique « Soutenance en 8 diapositives », Concepteur, icônes, zoom de résumé, Morphose, vidéo, raccourcis PowerPoint.
8. **Bases de l'informatique** : publié (`disponible: true`) le 29 novembre 2026, 15 leçons en 3 rubriques (Fichiers, dossiers et PDF ; Messagerie Gmail ; Windows au quotidien), toutes avec `guide` et `voirAussi`. Messagerie : Gmail (choix du propriétaire, ses étudiants l'utilisent). `content/informatique/`, adresse `/informatique/<id>/`, lecteur `src/player-pc.js` (voir le README), image `src/og/og-informatique.png`. `faire-un-pdf` et `joindre-un-fichier-gmail` mises en avant sur l'accueil. Parcours « Bien démarrer sur ordinateur » (`content/informatique/parcours.json`, id `bien-demarrer-sur-ordinateur`, 15 leçons, mis en avant sur l'accueil). Fil conducteur : Léa Martin (BTS Communication, stage chez Lumen).

Idées proposées le 29 novembre 2026, en attente (le propriétaire a fait une pause) : mode « À vous de jouer » (refaire le geste, test sur 5 leçons) ; test chronométré Excel d'entretien ; quiz de 3 questions (Word, PowerPoint, informatique) ; 10 exercices Excel de plus ; bilan GoatCounter et Search Console mi-décembre ; textes pour obtenir des liens (service communication de l'établissement, sites disciplinaires académiques) ; Google Docs et Sheets. Fait : 18 dernières leçons Excel sans `guide` ; raison du « Non ». Textes pour les liens : en attente, le propriétaire doit d'abord en parler à sa faculté. Idées nouvelles du 29 novembre 2026 : traducteur de formules (fait), modèles à télécharger (5 faits sur 7 proposés) ; fait : glossaire de 40 mots (`content/glossaire.json`, `/glossaire/`, voir le README) ; en attente : parcours « Décrocher son stage », test de niveau Excel, fiches mémo, espace enseignant (QR code, mode projection), vidéos courtes pour les réseaux. Recommandé ensuite : « À vous de jouer ». Version anglaise : déconseillée pour l'instant (essai de 10 leçons Excel sous `/en/` à envisager après le bilan, si la demande se confirme).
