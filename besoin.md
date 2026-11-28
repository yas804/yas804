# Fiche de besoin – Rapport Power BI « Carnet de commandes »

> Statut : **v1 – à valider**. Rédigée à partir de l'entretien du 28/11/2026.
> Les points marqués ⚠️ sont des hypothèses à confirmer (voir la section « Points à clarifier » à la fin).

## 1. Public et objectif

| Lecteur | Décision aidée |
|---|---|
| Direction / pôle | Mesurer le niveau du carnet et son évolution, voir où le retard (échu) se concentre |
| Commerciaux / ADV | Repérer les commandes échues ou bloquées et les relancer |
| Production / logistique | Planifier la charge : ce qui est livrable dans 3 jours et dans le mois |

**Livrable** : une page Power BI unique, dense mais lisible, conçue pour être **exportée en PDF ou capturée en image**. Elle s'accompagne d'une page « Paramètres » et d'une page « Contrôle des données ».

**Périmètre des données** : uniquement le **carnet en cours**, c'est-à-dire les lignes de commande non facturées. Aucune ligne facturée n'est chargée, donc aucun indicateur ne repose sur le chiffre d'affaires facturé.

## 2. Indicateurs

Date de référence : la **date d'extraction** du fichier (colonne `Date_Extraction`). Si cette colonne n'existe pas, on prend le paramètre `Date_Reference`, et à défaut la date du jour.

### 2.1 Indicateurs demandés (conservés)

| Indicateur | Formule en mots | Colonnes source |
|---|---|---|
| Carnet total | Somme du montant HT de toutes les lignes ouvertes | `Montant_HT` |
| Carnet livrable (M) | Montant des lignes **échues** + des lignes dont la date de livraison prévue tombe **au plus tard le dernier jour du mois en cours** | `Montant_HT`, `Date_Livraison_Prevue` |
| Carnet livrable à 3 jours | Montant des lignes échues + des lignes à livrer dans les **3 prochains jours** (le nombre de jours est un paramètre) ⚠️ | idem |
| Carnet échu | Montant des lignes dont la date de livraison prévue est **antérieure** à la date de référence | idem |

Ces 4 cartes sont affichées pour le **pôle** (total), puis dupliquées pour **DAS1, DAS2, RESEAU1, RESEAU2, RESEAU3**.

### 2.2 Indicateurs ajoutés (carnet uniquement, sans facturation)

| Indicateur | Formule en mots | Colonnes source |
|---|---|---|
| % échu | Carnet échu ÷ carnet total | – |
| % livrable M | Carnet livrable M ÷ carnet total | – |
| Carnet au-delà de M | Carnet total − carnet livrable M | – |
| Carnet échu > 30 jours | Montant des lignes en retard de plus de 30 jours | `Date_Livraison_Prevue` |
| Retard moyen pondéré (jours) | Moyenne des jours de retard des lignes échues, pondérée par le montant | idem |
| Ancienneté moyenne du carnet (jours) | Moyenne de (date de référence − date de commande), pondérée par le montant | `Date_Commande` |
| Carnet bloqué / % bloqué | Montant des lignes dont le statut d'expédition vaut « Bloqué » (libellé paramétrable) | `Statut_Expedition` |
| Nb commandes / Nb lignes / Nb clients | Comptages distincts | `N_Commande`, `Code_Client` |
| Nb commandes échues | Commandes ayant au moins une ligne échue | – |
| Valeur moyenne d'une commande | Carnet total ÷ nb commandes | – |
| Concentration top 10 clients | Part du carnet portée par les 10 premiers clients | `Code_Client` |
| Variation vs extraction précédente | Carnet (et échu) comparé à la date d'extraction précédente, en valeur et en % | `Date_Extraction` (historique) |

### 2.3 Tendances (sans facturation)

1. **Échéancier du carnet** : répartition du montant par tranche d'échéance (Échu, M, M+1, M+2, M+3, au-delà, sans date), empilée par périmètre. Ce visuel fonctionne **dès le premier fichier**.
2. **Évolution du carnet et de l'échu** : courbe par date d'extraction. Elle ne s'affiche que si le fichier contient **plusieurs extractions empilées**. Voir le README pour la méthode d'empilement.
3. **Vieillissement de l'échu** : montant échu réparti en tranches de retard (1-7 j, 8-30 j, 31-90 j, plus de 90 j).

## 3. Ventilations (visuels de détail)

| # | Ventilation | Filtre de périmètre | Colonnes |
|---|---|---|---|
| 1 | Par type de client | RESEAU1 | `Type_Client` |
| 2 | Par magasin usine / famille de produit | DAS1 | `Magasin_Usine`, `Famille_Produit` |
| 3 | Par magasin usine / famille de produit **(nouveau)** | RESEAU1 | idem |
| 4 | Par catégorie | DAS1 | `Categorie` |
| 5 | Par catégorie **(nouveau)** | RESEAU2 | `Categorie` |
| 6 | Par catégorie **(nouveau)** | RESEAU3 | `Categorie` |
| 7 | Par société | lignes « Revente » ⚠️ | `Societe`, `Type_Flux` |
| 8 | Par zone | DAS1 | `Zone` |
| 9 | Par réseau | DAS2 | `Reseau` |
| 10 | Par statut d'expédition | DAS1 | `Statut_Expedition` |

Chaque ventilation montre le **carnet échu** et le **non échu** empilés, avec le total en étiquette. Les tableaux matriciels (magasin/famille) ajoutent le % échu en **mise en forme conditionnelle** (vert / orange / rouge selon des seuils paramétrables) et des barres de données.

## 4. Disposition de la page principale (de haut en bas)

Format : **1600 × 1720 px** (taille de page personnalisée), prévu pour l'export PDF et la capture d'écran.

1. **En-tête** : logo et nom de la société 1 à gauche ; au centre, le titre de la page et la ligne « Pôle · Direction · Plateforme » ; logo et nom de la société 2 à droite ; badge « Carnet au JJ/MM/AAAA ».
2. **Vue pôle** : 6 cartes (carnet total, livrable M, livrable 3 j, échu, % échu, retard moyen pondéré), avec la variation par rapport à l'extraction précédente et une flèche colorée.
3. **Par périmètre** : 5 tuiles (DAS1, DAS2, RESEAU1, RESEAU2, RESEAU3), chacune avec ses 4 montants et son % échu coloré.
4. **Tendances** : échéancier, évolution et vieillissement de l'échu.
5. **Bloc DAS1** : magasin/famille (matrice), catégorie, zone, statut d'expédition.
6. **Bloc DAS2 et Revente** : réseau (DAS2), société (revente).
7. **Bloc Réseaux** : type de client (R1), magasin/famille (R1), catégorie (R2), catégorie (R3).
8. **Pied de page** : source, date d'extraction et rappel « carnet hors lignes facturées ».

La maquette se trouve dans `docs/maquette_page.png`.

## 5. Filtres

- La page est conçue pour l'**export statique**, donc elle ne contient **pas de segment visible** qui encombrerait l'impression.
- Les filtres disponibles dans le volet Filtres sont la date d'extraction (par défaut la dernière), la société et le commercial.
- Chaque visuel de détail porte un **filtre de périmètre fixe** au niveau du visuel.

## 6. Règles de gestion

- Une ligne = une ligne de commande non facturée. Les montants sont HT, en euros.
- Est **échue** une ligne dont `Date_Livraison_Prevue < Date_Extraction`.
- Les lignes **sans date de livraison prévue** vont dans la tranche « Sans date ». Elles comptent dans le carnet total, mais pas dans le livrable ni dans l'échu.
- Le paramètre `Jours_Livrable_Court` (3 par défaut) fixe l'horizon du « livrable court terme ».
- Seuils de couleur du % échu : vert si ≤ `Seuil_Echu_Vert` (5 %), orange si ≤ `Seuil_Echu_Orange` (15 %), rouge au-delà.
- Si le fichier contient plusieurs extractions, tous les indicateurs portent sur la **dernière** extraction (ou sur celle choisie dans le filtre), sauf la courbe d'évolution.
- Les **noms de colonnes** du fichier source sont saisis dans la feuille `Parametres_Colonnes` du classeur de paramètres. Le modèle renomme automatiquement les colonnes et signale celles qui manquent.

## 7. Fréquence de mise à jour

⚠️ Hypothèse : **quotidienne ou hebdomadaire**, à partir d'un export Excel ou CSV de l'ERP déposé à un emplacement fixe, puis un clic sur « Actualiser ».

## 8. Points à clarifier

1. **Livrable 3 jours** : faut-il inclure l'échu (hypothèse retenue, cohérente avec « livrable M = échu + M ») ? Faut-il compter en jours calendaires (retenu) ou en jours ouvrés ?
2. **« Par société (revente) »** : l'hypothèse retenue est un filtre sur les lignes dont `Type_Flux` vaut « Revente », tous périmètres confondus. Faut-il plutôt limiter ce visuel à un périmètre ?
3. **Réseau (DAS2)** : `Reseau` est-elle bien une colonne distincte des périmètres RESEAU1/2/3 (par exemple un sous-canal de vente) ?
4. **Statuts d'expédition** : quel libellé exact correspond à « bloqué » ?
5. **Historique** : pouvez-vous conserver les extractions successives (un fichier par jour ou par semaine) pour alimenter la courbe d'évolution ?
6. **Logos** : sous quelle forme seront-ils fournis (lien web ou image à convertir) ?
7. **Montant** : HT, devise unique en euros ?
