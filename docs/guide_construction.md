# Mode d'emploi – Carnet de commandes PMC

## 1. Première installation (une seule fois)

1. Décompressez le zip dans un dossier de votre choix.
2. Ouvrez `powerbi\Carnet_PMC\Carnet_PMC.pbip` avec Power BI Desktop.
3. Allez dans **Accueil › Transformer les données (petite flèche) › Modifier les paramètres** et collez les 3 chemins, **sans guillemets** :

| Paramètre | Fichier |
|---|---|
| **CheminParametres** | `...\modele\Carnet_Modele.xlsx` |
| **CheminDonnees** | votre export du carnet (Excel ou CSV) |
| **CheminReferentiel** | le classeur qui contient la feuille **PMC CA 2026** |

   Astuce : dans l'Explorateur Windows, faites un clic droit sur le fichier, puis **« Copier en tant que chemin d'accès »**. Retirez ensuite les guillemets.

4. Cliquez sur **OK**, puis sur **Appliquer les modifications**. Si une question de confidentialité s'affiche, choisissez **Organisationnel**.
5. Faites **Fichier › Enregistrer sous › .pbix**. Ensuite, vous travaillez dans ce .pbix.

> Pour tester sans vos fichiers, prenez `modele\demo\Export_Carnet.xlsx` comme CheminDonnees et `modele\demo\PMC_CA_2026.xlsx` comme CheminReferentiel. Ce sont des données fictives.

## 2. Chaque mise à jour

1. Remplacez votre export par le nouveau, sous le même nom et au même endroit.
2. Dans Power BI, cliquez sur **Accueil › Actualiser**.
3. Ouvrez la page **Contrôle** : toutes les cartes rouges et orange doivent être à **0**. Sinon, voir le point 4.

## 3. Règles de calcul (date de référence = jour de l'actualisation)

| Indicateur | Lignes prises en compte (selon la **Date D'Origi**) |
|---|---|
| **Échus** | date d'origine **avant aujourd'hui** |
| **Livrable (échus + mois)** | échus + date d'origine **dans le mois en cours** |
| **Livrable 3 jours** | échus + date d'origine dans les 3 prochains jours |
| **Carnet total** | échus + mois M + **mois M+1** |
| Hors carnet | date d'origine après la fin de M+1, ou absente : ces lignes sont **visibles dans la page Contrôle** |

Les DAS sont déduits du **Réseau** (feuille `Reseaux`). Les catégories, familles, univers et marques viennent de **PMC CA 2026** : la liaison se fait entre la colonne `Article` de l'export et la colonne `CodeArticle` du référentiel.

## 4. Que faire si la page Contrôle signale un problème

| Carte | Action dans `Carnet_Modele.xlsx` (puis **Actualiser**) |
|---|---|
| Réseau non affecté | Feuille **Reseaux** : ajoutez le réseau et son DAS (REVENTE / RETAIL) |
| Article non référencé | Ajoutez l'article dans **PMC CA 2026**. Le tableau de droite de la page Contrôle donne la liste |
| Statut inconnu | Feuille **Statuts** : ajoutez le code, son libellé, Afficher Oui/Non et une couleur |
| Sans date d'origine / hors horizon | Information seulement : ces lignes sont exclues du carnet total |

**Message d'erreur à l'actualisation** :
- « Colonnes absentes de l'export » : dans la feuille **Parametres_Colonnes**, corrigez le nom indiqué. Il doit être identique à l'en-tête de votre export.
- « Colonnes absentes de PMC CA 2026 » : dans **Parametres_Generaux**, corrigez le paramètre `Ref_…` concerné.

## 5. Les pages du rapport

| Page | Contenu |
|---|---|
| **Carnet PMC** | Cartes (Pôle, DAS, réseaux), indicateurs à seuils, type de client, statuts d'expédition |
| **Carnet par produit** | Un tableau par périmètre (PMC, REVENTE, CLASSIQUE, MODERNE, BTOB, RETAIL) : lignes produit catégorie › famille › sous-famille, **CA carnet (M€)**, part du CA, **qté carnet**, **qté échue**, % qté échue |
| **Paramètres** | Rappel de tous les réglages du classeur |
| **Contrôle** | Qualité des données après chaque actualisation |

## 6. Réglages courants (`Carnet_Modele.xlsx`, feuille Parametres_Generaux)

| Besoin | Paramètre |
|---|---|
| Titre, pôle, direction, plateforme, sociétés, logos | `Titre_Page`, `Pole`, `Direction`, `Plateforme`, `Societe_…` |
| Couleurs des pastilles % échu | `Seuil_Echu_Vert`, `Seuil_Echu_Orange` |
| Couleurs retard et âge | `Seuil_Retard_…`, `Seuil_Age_…` |
| Définition du bloqué | `Code_Statut_Bloque` (20) et `Bloque_Si_Code_Blocage` (Oui = un code blocage compte aussi) |
| Nombre de magasins, familles, catégories, sous-familles et marques détaillés (le reste → « Autres ») | `Nb_Magasins_Principaux`, `Nb_Familles_Principales`, `Nb_Categories_Principales`, `Nb_Sous_Familles_Principales`, `Nb_Marques_Principales` |
| Colonne famille ou catégorie utilisée dans le référentiel | `Ref_Famille` (FAMILLE_EXT), `Ref_Categorie` (Categorie) |
| Onglet de l'export | `Feuille_Donnees` (vide = premier onglet) |
| Calculer à une autre date qu'aujourd'hui | `Date_Reference` |

**Lignes produit affichées (page « Carnet par produit »)** : feuille **Lignes_Produit**. Une ligne = un produit à afficher pour un périmètre : `Perimetre` (PMC, REVENTE, RETAIL, CLASSIQUE, MODERNE, BTOB), `Ordre`, `Libelle` (texte affiché), `Colonne_Source` (Categorie, FAMILLE_EXT ou SS_FAMILLE_EXT) et `Valeur` (valeur exacte dans PMC CA 2026, = Libelle par défaut). Ajoutez, retirez ou réordonnez les lignes, puis **Actualiser**. La page **Contrôle** signale les lignes sans correspondance (valeur mal orthographiée).

Le périmètre de chaque colonne de cartes (Pôle, Distribution revente, BU Retail, Classique, Moderne, BtoB) se règle dans la feuille **Colonnes_Cartes**.
