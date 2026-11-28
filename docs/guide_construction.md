# Guide de construction – « Carnet de commandes – Pilotage »

La page à reproduire est la maquette de référence `docs/reference_dashboard.png`, dont la source est `docs/reference_dashboard.html`. Les chiffres attendus avec les données fictives sont dans `docs/valeurs_attendues.md`. Comptez environ 1 h 30 la première fois.

---

## Voie rapide (recommandée) : ouvrir le projet PBIP prêt à l'emploi

Le dossier `powerbi/Carnet_PMC/` contient le rapport complet : le modèle (requêtes, relation, 111 mesures) et les 3 pages déjà construites. Ces pages sont « Carnet PMC » (172 visuels placés comme sur la maquette), « Paramètres » et « Contrôle ».

1. Copiez `modele/Carnet_Modele.xlsx` dans `C:\Carnet\`.
2. Copiez **tout le dossier** `powerbi/Carnet_PMC/` sur votre PC, sans séparer les fichiers.
3. Double-cliquez sur `Carnet_PMC.pbip`. Power BI Desktop doit être une version récente, d'octobre 2025 ou après. Sur une version plus ancienne, activez *Fichier › Options › Fonctionnalités en préversion › « Format de projet Power BI (PBIP) »* et *« Format de rapport amélioré (PBIR) »*.
4. Le rapport s'ouvre sans données. Cliquez sur **Accueil › Actualiser**. Si Power BI demande des **niveaux de confidentialité**, choisissez *Organisationnel* pour les deux fichiers, ou cochez *Ignorer les niveaux de confidentialité*.
5. Si vos fichiers ne sont pas dans `C:\Carnet\`, passez par *Accueil › Transformer les données › Modifier les paramètres* (`CheminParametres`, `CheminDonnees`), puis cliquez sur **Actualiser**.
6. Recette : comparez les cartes avec `docs/valeurs_attendues.md`.
7. Enregistrez votre travail. Pour un fichier unique, utilisez *Fichier › Enregistrer sous › .pbix*.

**Si le projet refuse de s'ouvrir**, notez le message exact et envoyez-le pour correction. En attendant, utilisez la voie manuelle ci-dessous (étapes 1 à 11), avec le script `powerbi/modele_carnet.tmdl`.

**Fonctionnement de la page** :
- Chaque visuel porte un **filtre de niveau visuel masqué** `Segments[Ordre]` (1 = Pôle … 6 = BtoB). Les mesures « (col) » appliquent le périmètre de cette colonne.
- Pour changer le périmètre d'un visuel, modifiez ce filtre. Pour renommer une colonne, modifiez la feuille `Colonnes_Cartes` du classeur.
- Les titres des visuels de détail sont dynamiques, par exemple « Carnet par catégorie · Moderne ».
- Les logos s'affichent via un visuel **Image** relié aux mesures `Logo société 1` et `Logo société 2`. Si l'image ne s'affiche pas, choisissez *Format › Image › URL d'image › fx › Logo société 1*, ou insérez directement l'image.
- Dans les tableaux de détail, la barre bicolore de la maquette est remplacée par des colonnes Carnet / Échu, une pastille % échu et une courbe de tendance.

---

# Voie manuelle

## Étape 1 – Fichiers
1. Créez le dossier `C:\Carnet\` et copiez-y `modele/Carnet_Modele.xlsx`.
2. Le classeur contient les feuilles suivantes :
   - **Parametres_Generaux** : bandeau, sociétés SM et RB, logos, seuils, horizon « livrable », nombre de magasins, familles et catégories détaillés.
   - **Parametres_Colonnes** : nom de vos colonnes d'export.
   - **Statuts** : codes, libellés, affichage ou regroupement en « Autres », couleurs.
   - **Colonnes_Cartes** : les 6 colonnes de cartes (Pôle, DAS, Réseaux).
   - **Carnet** : données fictives sur 9 extractions hebdomadaires.

## Étape 2 – Modèle (vue TMDL, en une fois)
1. Ouvrez Power BI Desktop (version récente) et créez un **rapport vide**.
2. Allez dans **Fichier › Options et paramètres › Options › Fichier actif › Confidentialité** et cochez **« Ignorer les niveaux de confidentialité »**. Sinon, l'erreur *Formula.Firewall* apparaît, parce que la requête Carnet lit le classeur de paramètres et le fichier de données.
3. Ouvrez la **vue TMDL** (icône `</>` à gauche), collez tout le contenu de `powerbi/modele_carnet.tmdl`, puis cliquez sur **Appliquer**.
4. Si vos fichiers ne sont pas dans `C:\Carnet\`, passez par **Accueil › Transformer les données › Modifier les paramètres** et changez `CheminParametres` et `CheminDonnees`.
5. Cliquez sur **Accueil › Actualiser**.
6. Recette : une carte `Carnet total` doit afficher **48,2 M** et `% échu` **13,2 %** (voir `docs/valeurs_attendues.md`).

| Table | Rôle |
|---|---|
| `Carnet` | Lignes renommées et typées. Colonnes calculées : échu, livrable (échus + mois), livrable 3 j, retard, âge, bloqué, statut affiché, groupes magasin / famille / catégorie |
| `Extraction` | Dates d'extraction (axe des tendances, comparaison vs M-1), reliée à `Carnet` |
| `Segments` | Les 6 colonnes de cartes (table indépendante, sans relation) |
| `Colonnes_Matrice` | Colonnes de la matrice magasin × famille : familles, Total, Échu, % échu |
| `Parametres`, `Param_Liste`, `Param_Colonnes`, `Statuts` | Paramètres, et affichage de la page Paramètres |
| `Mesures` | 93 mesures réparties en dossiers 0 à 7 |

> **Plan B, si la vue TMDL refuse le script** :
> 1. Créez une *Requête vide* par table et collez dans l'*Éditeur avancé* le bloc M situé sous `source =`.
> 2. Créez les paramètres texte `CheminParametres` et `CheminDonnees`.
> 3. Créez une table `Mesures` avec **Entrer des données**.
> 4. Collez `powerbi/mesures.dax` dans la **vue Requête DAX**, exécutez-le, puis cliquez sur **Mettre à jour le modèle**.
> 5. Ajoutez la relation `Carnet[Date_Extraction]` → `Extraction[Date_Extraction]`.

## Étape 3 – Page
1. **Affichage › Thèmes › Parcourir les thèmes** : choisissez `powerbi/theme_carnet.json`.
2. **Format de la page › Paramètres de la toile** : choisissez *Personnalisé*, **1600 × 2240**.
3. Renommez la page **« Carnet PMC »**. Ajoutez deux pages, **« Paramètres »** et **« Contrôle »**.
4. Les positions ci-dessous sont en pixels (x, y, largeur, hauteur) et reprennent la maquette. Activez **Aligner sur la grille**.

Règle d'affichage des montants : utilisez les **unités d'affichage « Millions »** avec 1 décimale, ce qui donne « 48,2 M ».

## Étape 4 – Bandeau (0, 0, 1600, 88)
| Élément | Position | Contenu / réglages |
|---|---|---|
| Rectangle | 0, 0, 1600, 88 | Fond `#13233B`, sans bordure |
| Logo 1 | 24, 18, 130, 52 | Carte (nouvelle), mesure `Logo société 1` (catégorie *URL d'image*) en image |
| Société 1 | 165, 22, 160, 44 | Carte : `Libellé société 1` en gras blanc, avec `Nom société 1` en dessous |
| Titre | 500, 10, 600, 40 | Carte : `Titre page`, police 22 gras blanche, centrée |
| Sous-titre | 500, 50, 600, 24 | Carte : `Bandeau`, police 11 grise claire `#CBD5E1` |
| Mise à jour | 1180, 22, 110, 44 | Carte : `Libellé mise à jour`, police 10 |
| Société 2 | 1295, 22, 140, 44 | `Libellé société 2` / `Nom société 2` |
| Logo 2 | 1446, 18, 130, 52 | `Logo société 2` |

## Étape 5 – 6 colonnes de cartes (24, 106, 1552, 321)
La table `Segments` fournit les 6 colonnes. Chaque **ligne de cartes** est donc **un seul visuel**, qui répète automatiquement la carte pour chaque colonne.

**5.1 En-têtes de colonnes** (24, 106, 1552, 30)
- Visuel **Carte (nouvelle)**, avec la catégorie `Segments[Libelle]` et sans valeur affichée. Une autre possibilité est un **tableau** à une ligne.
- Fond de chaque tuile en *Valeur du champ* `Couleur en-tête colonne` (vert pour le pôle, bleu ailleurs). Texte blanc gras, taille 11.
- Disposition : **6 tuiles sur une ligne**, espacement 13 px.

**5.2 Quatre lignes d'indicateurs**
Pour chaque ligne, créez une **Carte (nouvelle)** avec `Segments[Libelle]` en catégorie, réglée sur 6 tuiles par ligne, sans libellé de catégorie.

| Ligne (y, hauteur) | Valeur | Libellé de référence | Couleur du libellé de référence | Fond de tuile |
|---|---|---|---|---|
| Carnet total (136, 70) | `Carnet total (col)` | `Tendance Carnet total (col)` | `Couleur tendance Carnet total (col)` | blanc |
| Livrable échus + mois (206, 82) | `Carnet livrable (échus + mois) (col)` | `Tendance Carnet livrable (échus + mois) (col)` | `Couleur tendance … (col)` | blanc |
| Livrable 3 jours (288, 70) | `Livrable 3 jours (col)` | `Tendance Livrable 3 jours (col)` | `Couleur tendance … (col)` | blanc |
| Carnet échus (358, 69) | `Carnet échus (col)` | 1) `% échu (col)` en pastille ; 2) `Tendance Carnet échus (col)` | 1) police `Couleur % échu (col)`, fond `Fond % échu (col)` ; 2) `Couleur tendance Carnet échus (col)` | **`#FEF3C7`** |

**Courbes de tendance** : pour chaque ligne, superposez à droite des tuiles un **graphique en courbes** sans axes, avec :
- **Petits multiples** `Segments[Libelle]` sur 1 ligne × 6 colonnes ;
- axe X `Extraction[Date_Extraction]` (type catégoriel) ;
- valeur : la mesure `(col)` de la ligne.

Couleurs des courbes : `#1E5AA8` pour le total, `#0F766E` pour les livrables, `#B45309` pour les échus. Réglez la taille et la position pour que chaque petit multiple tombe dans le coin droit de sa tuile, soit environ 70 × 26 px. Masquez les titres des petits multiples.

> **Variante plus simple** : construisez la colonne « Pôle PMC » avec des cartes classiques, regroupez-les, puis copiez-collez le groupe 5 fois. Changez ensuite le filtre de niveau visuel de chaque copie : `Carnet[DAS]` = …, ou `Carnet[Reseau]` = …. Les mesures sans « (col) » suffisent dans ce cas.

## Étape 6 – Bandeau d'indicateurs (y = 442, hauteur 93, 6 cartes de 210 px, x = 24, 247, 471, 694, 918, 1141)
| Carte | Valeur | Couleur de la valeur | Libellé de référence | Fond de la carte | Courbe (petit graphique en courbes) |
|---|---|---|---|---|---|
| Taux d'échu | `% échu` | `Couleur % échu` | `Libellé seuil échu` | `Fond % échu` | `% échu` par `Extraction[Date_Extraction]` |
| Retard moyen des échus | `Retard moyen des échus (j)` (suffixe « j », 0 décimale) | `Couleur retard` | `Libellé seuil retard` | `Fond retard` | idem |
| Âge moyen du carnet | `Âge moyen du carnet (j)` | `Couleur âge` | `Libellé seuil âge` | `Fond âge` | idem |
| Commandes en carnet | `Nb commandes` | `#1E5AA8` | `Libellé commandes échues` | blanc | `Nb commandes` |
| Carnet bloqué | `Carnet bloqué` (M) ; titre : `Titre carte bloqué` | `#B91C1C` | `Libellé bloqué` | `Fond bloqué` | `Carnet bloqué` |
| Part livrable | `Part livrable 3 jours` | `#15803D` | « Part livrable / carnet total » | `#DCFCE7` | `Part livrable 3 jours` |

## Étape 7 – Visuels de détail
**Modèle commun « barres + pastille + tendance »**, utilisé pour le type de client et les catégories. Choisissez un **tableau** avec les colonnes suivantes :
1. Dimension (par exemple `Carnet[Type_Client]` ou `Carnet[Categorie_Groupe]`).
2. `Carnet total` : unités *Millions*, 1 décimale, **barres de données** bleues `#1E5AA8` sur fond `#E2E8F0`.
3. `% échu` : **couleur d'arrière-plan** en *Valeur du champ* `Fond % échu`, **couleur de police** en `Couleur % échu`.
4. **Graphique sparkline** sur `Carnet total`. Pour l'ajouter, faites un clic droit sur la valeur, choisissez *Ajouter un graphique sparkline* et prenez l'axe X `Extraction[Date_Extraction]`, en couleur `#1E5AA8`.

Réglez ensuite :
- le tri par `Carnet total` décroissant, ou par `Ordre_Categorie` pour les catégories ;
- le sous-titre : « M€ · carnet et % échu » ;
- une légende en zone de texte : « ■ Échu ■ Reste du carnet · Pastille : % échu ».

> Pour obtenir exactement la barre bicolore « échu / reste » de la maquette, placez à gauche du tableau un **graphique à barres empilées** sans axes : valeurs `Carnet échus` (`#B45309`) et `Reste du carnet` (`#1E5AA8`), même dimension, même tri.

| Visuel | Position | Dimension | Filtre de niveau visuel |
|---|---|---|---|
| Carnet par type de client · Classique | 24, 548, 508, 307 | `Type_Client` | `Reseau` = Classique |
| Carnet par statut d'expédition · Revente | 24, 870, 508, 310 | `Statut_Affiche` | `DAS` = Distribution revente |
| Matrice magasin / famille · Distribution revente | 24, 1194, 1031, 316 | voir ci-dessous | `DAS` = Distribution revente |
| Carnet par catégorie · Revente | 1068, 1194, 508, 316 | `Categorie_Groupe` | `DAS` = Distribution revente |
| Matrice magasin / famille · Classique | 24, 1525, 1031, 316 | voir ci-dessous | `Reseau` = Classique |
| Carnet par catégorie · Moderne | 1068, 1525, 508, 316 | `Categorie_Groupe` | `Reseau` = Moderne |
| Carnet par catégorie · BtoB | 24, 1855, 508, 316 | `Categorie_Groupe` | `Reseau` = BtoB (Artisans & ind.) |

**Statut d'expédition.** Le tableau est le même que le modèle commun, à quelques différences près :
- la pastille utilise `% du carnet (statut)`, avec un fond gris `#E2E8F0` ;
- les barres de données prennent la couleur `Couleur statut` (en rouge pour Bloqué), ou bien on utilise un graphique à barres coloré par *Valeur du champ* `Couleur statut` ;
- la ligne « Autres statuts (regroupés) » arrive en dernier grâce à son ordre (99).

**Matrices magasin usine × famille.** Créez une **matrice** avec :
- Lignes : `Carnet[Magasin_Groupe]` (M011, M021, M031, puis « Autres ») ;
- Colonnes : `Colonnes_Matrice[Colonne]` (Famille 1 à 4, Autres familles, Total, Échu, % échu) ;
- Valeurs : `Valeur matrice`, déjà en M€, au format dynamique (le % pour la colonne « % échu »).

Désactivez les sous-totaux de colonnes et gardez le **total des lignes**, renommé « Total ».

Mise en forme conditionnelle sur `Valeur matrice` :
- **couleur d'arrière-plan** : *Valeur du champ* `Fond matrice`, pour obtenir le dégradé bleu, la pastille % échu et la ligne Total grisée ;
- **couleur de police** : *Valeur du champ* `Couleur police matrice` (orange pour Échu, couleur de pastille pour % échu).

Ajoutez enfin la note en zone de texte : « Dégradé de bleu : poids du carnet (M€) par famille. Pastille : % échu par magasin. »

**Zone libre** (545, 548, 1031, 632). Elle est vide sur la maquette. Si vous le souhaitez, vous pouvez y placer l'évolution du carnet et des échus : une courbe `Carnet total` et `Carnet échus` par `Extraction[Date_Extraction]`.

## Étape 8 – Pied de page (24, 2185, 1552, 30)
Placez une carte avec la mesure `Pied de page`, police 9, gris `#64748B`.

## Étape 9 – Pages « Paramètres » et « Contrôle »
- **Paramètres** :
  - les tableaux `Param_Liste` (Parametre, Valeur, Description), `Param_Colonnes`, `Statuts` et `Segments` ;
  - une zone de texte : « Les paramètres se modifient dans Carnet_Modele.xlsx puis Accueil › Actualiser. »
- **Contrôle** :
  - les cartes `Nb extractions`, `Nb lignes`, `Nb lignes sans date d'origine`, `Montant sans date d'origine`, `Nb lignes DAS vide`, `Nb lignes statut inconnu` et `Nb lignes montant nul ou négatif` ;
  - un tableau `Carnet[DAS]` × `Carnet[Reseau]` × `Carnet total`.

## Étape 10 – Brancher les données réelles
1. Déposez votre export (Excel ou CSV) dans `C:\Carnet\`.
2. Dans `Parametres_Colonnes`, saisissez le nom **exact** de chaque colonne. Laissez vides les colonnes facultatives absentes.
3. Dans `Parametres_Generaux`, renseignez `Feuille_Donnees` (ou `Separateur_CSV`). Dans `Colonnes_Cartes`, indiquez les valeurs réelles de vos DAS et réseaux. Dans `Statuts`, saisissez vos codes.
4. Faites pointer le paramètre `CheminDonnees` vers votre export, puis cliquez sur **Actualiser**.
5. **Historique** : empilez chaque nouvel export sous le précédent, avec la colonne de date d'extraction. Cet historique alimente « vs M-1 » et les courbes.

## Étape 11 – Export
Utilisez **Fichier › Exporter › PDF**. Masquez les pages Paramètres et Contrôle si elles ne doivent pas figurer dans le PDF.
