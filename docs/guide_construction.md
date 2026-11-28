# Guide de construction – rapport « Carnet de commandes »

Durée estimée : 45 à 60 minutes la première fois. La maquette cible est dans `docs/maquette_page.png`.

---

## Étape 1 – Préparer les fichiers

1. Créez le dossier `C:\Carnet\` et copiez-y `modele/Carnet_Modele.xlsx`.
2. Ouvrez le classeur et parcourez les feuilles :
   - **Parametres_Generaux** : titre, pôle, direction, plateforme, sociétés, logos, seuils.
   - **Parametres_Colonnes** : correspondance entre les champs du modèle et les colonnes de votre export.
   - **Perimetres** : DAS1, DAS2, RESEAU1, RESEAU2, RESEAU3, avec leur libellé, leur ordre et leur couleur.
   - **Carnet** : données fictives de démonstration, sur 4 extractions hebdomadaires.

## Étape 2 – Créer le modèle en une fois (vue TMDL)

1. Ouvrez Power BI Desktop (version récente) et créez un **rapport vide**.
2. Allez dans **Fichier › Options › Fichier actif › Confidentialité**, puis cochez **« Ignorer les niveaux de confidentialité »**. Sans ce réglage, Power BI bloque la requête Carnet, qui lit à la fois le fichier de paramètres et le fichier de données (erreur *Formula.Firewall*).
3. Dans la barre de gauche, ouvrez la **vue TMDL** (icône `</>`).
4. Copiez tout le contenu de `powerbi/modele_carnet.tmdl`, collez-le, puis cliquez sur **Appliquer**.
5. Revenez à la vue Rapport, puis cliquez sur **Accueil › Actualiser**. Si le fichier n'est pas dans `C:\Carnet\`, ouvrez d'abord **Accueil › Transformer les données › Modifier les paramètres** et changez `CheminParametres` et `CheminDonnees`.

Le modèle contient alors :

| Table | Rôle |
|---|---|
| `Carnet` | Lignes de carnet renommées et typées, avec les colonnes calculées : échu, livrable M, livrable court terme, tranches d'échéance et de retard, bloqué, revente |
| `Perimetres` | Dimension des périmètres (libellé, ordre, couleur) |
| `Extraction` | Dates d'extraction disponibles, pour l'historique et la courbe d'évolution |
| `Parametres` | Une ligne avec tous les paramètres généraux, lue par les mesures |
| `Param_Colonnes`, `Param_Liste` | Affichage des paramètres sur la page « Paramètres » |
| `Mesures` | 54 mesures réparties en dossiers : 0. Contexte · 1. Carnet · 2. Ratios · 3. Volumes et délais · 4. Évolution · 5. Mise en forme · 6. Contrôle |

> **Plan B, si la vue TMDL refuse le script** : pour chaque table, créez une *Requête vide* dans Power Query, puis collez dans l'*Éditeur avancé* le bloc M situé sous `source =` dans le fichier `.tmdl`. Créez les deux paramètres texte `CheminParametres` et `CheminDonnees`. Ajoutez ensuite les mesures depuis la vue Requête DAX (`DEFINE MEASURE Mesures[...] = ...`, puis « Mettre à jour le modèle »).

Après l'actualisation, vérifiez dans la vue Modèle les **relations** suivantes, et ajoutez-les si besoin :
- `Carnet[Perimetre]` → `Perimetres[Code]` (plusieurs à un)
- `Carnet[Date_Extraction]` → `Extraction[Date_Extraction]` (plusieurs à un)

## Étape 3 – Mise en page

1. **Affichage › Thèmes › Parcourir les thèmes** : choisissez `powerbi/theme_carnet.json`.
2. Ouvrez **Format de la page › Paramètres de la toile**, choisissez le type **Personnalisé** et saisissez **1600 × 1720**.
3. Renommez la page **« Carnet »**. Créez ensuite deux autres pages, **« Paramètres »** et **« Contrôle »**.
4. Conseil : activez **Affichage › Grille et Aligner sur la grille**. Les positions ci-dessous sont en pixels (x, y, largeur, hauteur).

## Étape 4 – Page « Carnet », visuel par visuel

### 4.1 En-tête (y = 18, hauteur 118)
| Visuel | Position | Contenu |
|---|---|---|
| Forme rectangle (fond `#1F3A5F`, coins arrondis 12) | 22, 18, 1556, 118 | – |
| Image ou carte (nouvelle) : logo 1 | 60, 30, 220, 90 | Mesure `Logo société 1` (catégorie *URL d'image*), avec l'étiquette `Nom société 1` |
| Carte (nouvelle) : titre | 420, 26, 760, 50 | `Titre page`, police 32, blanc, sans libellé de catégorie |
| Carte : bandeau | 420, 74, 760, 26 | `Bandeau en-tête`, police 15, blanc |
| Carte : badge | 620, 102, 360, 26 | `Libellé extraction`, fond blanc, texte `#1F3A5F` |
| Image ou carte : logo 2 | 1320, 30, 220, 90 | `Logo société 2` et `Nom société 2` |

> Une mesure de catégorie *URL d'image* s'affiche comme une image dans un **tableau** ou dans la **carte (nouvelle)**, sous *Image*. Elle accepte un lien `https://` ou une donnée `data:image/...`.

### 4.2 Vue pôle : 6 cartes (y = 160, hauteur 132)
Utilisez un seul visuel **Carte (nouvelle)** avec 6 valeurs, ou 6 cartes séparées de 248 px de large.

| Carte | Valeur | Libellé de référence (sous la valeur) | Mise en forme |
|---|---|---|---|
| Carnet total pôle | `Carnet total` (unités : millions, 2 décimales) | `Tendance carnet` | Couleur du libellé : **Valeur du champ** `Couleur tendance carnet` |
| Carnet livrable M | `Carnet livrable M` | `% livrable M` | – |
| Livrable à 3 jours | `Carnet livrable court terme` | `% livrable court terme`, avec le titre `Libellé livrable court` | – |
| Carnet échu | `Carnet échu` | `Tendance échu` | Couleur : `Couleur tendance échu` |
| % échu | `% échu` | texte fixe « Seuils : vert ≤ 5 % · orange ≤ 15 % » | Couleur de la valeur : `Couleur % échu` |
| Retard moyen pondéré | `Retard moyen pondéré (j)` | `Nb commandes` | – |

Accent : choisissez une bordure supérieure de 4 px de la couleur indiquée sur la maquette.

### 4.3 Par périmètre : 5 tuiles (y = 335, hauteur 212)
- Visuel **Carte (nouvelle)**. Placez `Perimetres[Libelle]` en **Catégories** : une tuile est créée par périmètre, triée selon `Ordre`.
- Valeurs : `Carnet total` (valeur principale), `Carnet livrable M`, `Carnet livrable court terme`, `Carnet échu`, `% échu`.
- Pour `Carnet échu` et `% échu`, réglez la couleur de la police en **Valeur du champ** `Couleur % échu`, et le fond de `% échu` sur `Fond % échu`.
- Accent de tuile : couleur `Couleur périmètre`.
- *Variante* : 5 cartes multi-valeurs, chacune avec un filtre de niveau visuel `Perimetre = DAS1`, `DAS2`, etc.

### 4.4 Tendances (y = 590, hauteur 270)
| Visuel | Type | Champs | Réglages |
|---|---|---|---|
| Échéancier du carnet | Histogramme empilé | Axe : `Carnet[Tranche_Echeance]`. Légende : `Perimetres[Libelle]`. Valeur : `Carnet total` | Étiquettes de total activées, en milliers |
| Évolution du carnet | Graphique en courbes | Axe : `Extraction[Date_Extraction]` (type catégoriel). Valeur : `Carnet total`. Axe secondaire : `Carnet échu` | Marqueurs et étiquettes activés. **Interactions** : ne pas filtrer par la date d'extraction |
| Vieillissement de l'échu | Barres groupées | Axe : `Carnet[Tranche_Retard]`. Valeur : `Carnet échu` | Filtre visuel : `Tranche_Retard` différent de « Non échu ». Couleurs en dégradé rouge. Sous-titre : `Retard moyen pondéré (j)` |

### 4.5 Ventilations (blocs DAS 1, DAS 2 et revente, Réseaux)
Le modèle est le même pour chaque **barre** : un graphique à **barres empilées**.
- Axe : la colonne de ventilation.
- Valeurs : `Carnet échu` (rouge `#DC2626`), puis `Carnet non échu` (bleu clair `#93B4D8`).
- Info-bulles : `Carnet total`, `% échu`, `Nb commandes`.
- Étiquettes de total activées ; tri par `Carnet total` décroissant ; Top 6 via un filtre *N premiers* si la liste est longue.
- **Filtre de niveau visuel** sur `Carnet[Perimetre]` (ou `Est_Revente`), comme indiqué ci-dessous.

| Bloc | Visuel | Axe / lignes | Filtre visuel |
|---|---|---|---|
| DAS 1 | **Matrice** magasin / famille | Lignes : `Magasin_Usine`, puis `Famille_Produit` (repliable). Valeurs : `Carnet total`, `Carnet échu`, `% échu` | Perimetre = DAS1 |
| DAS 1 | Barres | `Categorie` | Perimetre = DAS1 |
| DAS 1 | Barres | `Zone` | Perimetre = DAS1 |
| DAS 1 | Barres | `Statut_Expedition` | Perimetre = DAS1 |
| DAS 2 | Barres | `Reseau` | Perimetre = DAS2 |
| Revente | Barres | `Societe` | Est_Revente = Vrai |
| Réseaux | **Matrice** magasin / famille | comme pour DAS 1 | Perimetre = RESEAU1 |
| Réseaux | Barres | `Type_Client` | Perimetre = RESEAU1 |
| Réseaux | Barres | `Categorie` | Perimetre = RESEAU2 |
| Réseaux | Barres | `Categorie` | Perimetre = RESEAU3 |

**Mise en forme conditionnelle des matrices** :
- `Carnet total` : **barres de données**, bleu `#BFD3EA`.
- `% échu` : **couleur d'arrière-plan** en *Valeur du champ* `Fond % échu`, et **couleur de police** en *Valeur du champ* `Couleur % échu`.
- `Carnet échu` : couleur de police `Couleur % échu`.

Sur chaque visuel de ventilation, ajoutez une petite **pastille** de périmètre dans le titre, par exemple le sous-titre « DAS1 », pour que la capture reste compréhensible.

### 4.6 Pied de page (y = 1690)
Ajoutez une carte avec la mesure `Pied de page`, police 11, gris `#64748B`, centrée.

## Étape 5 – Page « Paramètres »
- Un **tableau** `Param_Liste` (Parametre, Valeur, Description), trié par Ordre.
- Un **tableau** `Param_Colonnes` (Champ_Modele, Colonne_Source, Type, Obligatoire). Mise en forme conditionnelle : fond jaune si Colonne_Source est vide.
- Un **tableau** `Perimetres` (Code, Libelle, Ordre, Couleur).
- Une zone de texte qui rappelle que les paramètres se modifient dans `Carnet_Modele.xlsx`, puis s'appliquent avec **Actualiser**.

## Étape 6 – Page « Contrôle »
Créez des cartes pour `Nb extractions`, `Nb lignes`, `Nb lignes sans date de livraison`, `Montant lignes sans date`, `Nb lignes périmètre inconnu` et `Nb lignes montant nul ou négatif`. Ajoutez un tableau `Carnet[Perimetre]` × `Nb lignes` pour repérer les codes absents de la feuille Perimetres.

## Étape 7 – Filtres du rapport
Placez dans le volet Filtres, au niveau du rapport : `Extraction[Libelle_Extraction]` (sélection unique facultative), `Carnet[Societe]` et `Carnet[Commercial]`. La page ne comporte pas de segment visible, pour que l'export reste propre.

## Étape 8 – Brancher vos vraies données
1. Déposez votre export (Excel ou CSV) dans `C:\Carnet\`, par exemple `C:\Carnet\export_carnet.xlsx`.
2. Dans `Parametres_Colonnes`, saisissez pour chaque champ le **nom exact** de la colonne de votre fichier. Laissez vides les champs facultatifs absents.
3. Dans `Parametres_Generaux`, renseignez `Feuille_Donnees` (nom de l'onglet), ou `Separateur_CSV` pour un fichier CSV.
4. Dans Power BI, modifiez le paramètre `CheminDonnees` pour qu'il pointe vers votre export, puis cliquez sur **Actualiser**.
5. Si une colonne est introuvable, l'actualisation s'arrête avec le message « Colonnes absentes du fichier de données : … ».

**Historique et courbe d'évolution** : ajoutez une colonne de date d'extraction à votre export, puis **empilez** chaque nouvel export sous les précédents dans le même fichier. Sans cette colonne, toutes les lignes reçoivent la date du jour, ou `Date_Reference`, et la courbe ne montre qu'un seul point.

## Étape 9 – Export PDF / capture
Utilisez **Fichier › Exporter › Exporter au format PDF**, ou bien, dans le service Power BI, **Exporter › PDF**. Avant d'exporter, masquez les pages « Paramètres » et « Contrôle » si elles ne doivent pas figurer dans le PDF.
