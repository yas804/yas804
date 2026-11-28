# Fiche de besoin – « Carnet de commandes – Pilotage » (Power BI)

> **v2 du 28/11/2026.** Elle est refaite à partir de la maquette fournie par l'utilisateur (`docs/reference_dashboard.html`, capture `docs/reference_dashboard.png`), qui fait référence.
> Les points marqués ⚠️ sont à confirmer (voir la section 8).

## Mise à jour v3 (données réelles) – prioritaire sur le reste de la fiche
- **Source** : export ERP réel (colonnes : Réseau, N° cmd, Date D'Origi, Article, Prix Total, Statut Expéd, Cat.Client, magasin…) et classeur référentiel **PMC CA 2026** (CodeArticle → UNIVERS, Categorie, FAMILLE_EXT, SS_FAMILLE_EXT, MARQUE_REGROUPEMENT).
- **DAS** déduit du Réseau : REVENTE = ARTISANS ET INDUSTRIELS, CLASSIQUE, MODERNE ; RETAIL = EXPERT DU SOMMEIL, HESTIA SOFA, SHOWROOM, SITE HESTIA, SITE INTERNET.
- **Montant** = Prix Total.
- **Dates** (référence = aujourd'hui, sur la date d'origine) : échus = date dépassée ; livrable = échus + mois en cours ; **carnet total = échus + M + M+1**.
- **Pas de comparaison vs M-1** ni de courbes de tendance.
- **Bloqué** = statut d'expédition 20, ou code de blocage renseigné (paramétrable).
- Page **Contrôle** : réseaux non affectés, articles absents du référentiel, statuts inconnus, lignes hors horizon ou sans date.

## 1. Public et objectif
- **Direction / pôle PMC** : niveau et tendance du carnet, poids de l'échu.
- **ADV / commerciaux** : commandes échues et bloquées à relancer.
- **Logistique / magasins usine** : ce qui est livrable dans 3 jours et dans le mois, par magasin et par famille.

Le rapport tient sur **une page** prévue pour l'**export PDF**, complétée par les pages « Paramètres » et « Contrôle ». Seules les données du **carnet en cours** sont prises en compte : aucune ligne facturée.

## 2. Structure des périmètres

```
Pôle PMC  =  Distribution revente  +  BU Retail          (colonne DAS)
Distribution revente = Classique + Moderne + BtoB (Artisans & ind.)   (colonne Reseau)
```

Contrôle sur la maquette : 37,7 + 10,5 = 48,2 M, et 17,5 + 11,8 + 8,4 = 37,7 M.

## 3. Indicateurs

Référence : **date d'extraction** de chaque ligne. Les échéances sont calculées sur la **date de livraison d'origine**.

### 3.1 Cartes : 6 colonnes × 4 indicateurs
Les colonnes sont : Pôle PMC · Distribution revente · BU Retail · Classique · Moderne · BtoB (Artisans & ind.).

| Indicateur | Formule en mots | Affichage |
|---|---|---|
| Carnet total | Somme du montant HT restant des lignes ouvertes | Valeur en M, variation vs M-1 (▲/▼ colorée), courbe de tendance |
| Carnet livrable (échus + mois) | Lignes échues + lignes dont la date d'origine tombe au plus tard en fin de mois | idem |
| Livrable 3 jours | Lignes échues + lignes dont la date d'origine tombe dans les 3 prochains jours (paramètre) | idem |
| Carnet échus | Lignes dont la date d'origine est dépassée | Fond jaune, pastille % échu, variation (une baisse est colorée en vert) |

**vs M-1** : comparaison avec la **dernière extraction du mois précédent**. La courbe de tendance suit toutes les extractions chargées.

### 3.2 Bandeau d'indicateurs (6 cartes)
| Carte | Formule | Couleur |
|---|---|---|
| Taux d'échu | Carnet échus ÷ carnet total | vert < 12,5 % · orange < 13,5 % · rouge au-delà |
| Retard moyen des échus | Moyenne des jours de retard des lignes échues, pondérée par le montant | vert ≤ 3 j · orange ≤ 7 j · rouge |
| Âge moyen du carnet | Moyenne de (date d'extraction − date de commande), pondérée par le montant ⚠️ | vert ≤ 7 j · orange ≤ 14 j · rouge |
| Commandes en carnet | Nombre de commandes distinctes, et part de commandes échues | neutre |
| Carnet bloqué (statut 20) | Montant des lignes au statut d'expédition 20 | fond rouge s'il y a du bloqué |
| Part livrable | Livrable 3 jours ÷ carnet total ⚠️ | fond vert |

Tous les seuils sont modifiables dans la feuille `Parametres_Generaux` du classeur.

### 3.3 Visuels de détail
| # | Visuel | Périmètre | Contenu |
|---|---|---|---|
| 1 | Carnet par type de client | Classique | Barres échu / reste, montant en M€, pastille % échu, tendance |
| 2 | Carnet par statut d'expédition | Distribution revente | 4 statuts affichés (Confirmé 30, Approuvé 25, Prod dispo 24, Bloqué 20) et « Autres statuts (regroupés) ». La pastille donne la **part du carnet** ; les statuts bloquants sont en rouge |
| 3 | Magasin usine × famille de produit | Distribution revente | Matrice : 3 magasins principaux + « Autres », 4 familles + « Autres familles », Total, Échu, % échu. Dégradé de bleu selon le poids, pastille % échu |
| 4 | Carnet par catégorie | Distribution revente | 6 catégories + « Autres catégories » |
| 5 | Magasin usine × famille de produit | Classique | Même matrice que le visuel 3 |
| 6 | Carnet par catégorie | Moderne | idem 4 |
| 7 | Carnet par catégorie | BtoB | idem 4 |

Le nombre de magasins, de familles et de catégories détaillés est un paramètre. Les éléments « principaux » sont classés par montant sur la dernière extraction.

## 4. Disposition (page 1600 × 2240 px)
1. **Bandeau** marine `#13233B` : logo et nom de la société SM (gauche) · titre et « Pôle PMC · Direction · Plateforme » (centre) · date de mise à jour, société RB et logo (droite).
2. **6 colonnes de cartes**. L'en-tête est vert pour le pôle et bleu pour les autres colonnes ; la ligne des échus est sur fond jaune.
3. **Bandeau d'indicateurs** : 6 cartes avec un fond conditionnel.
4. **Visuels de détail**, dans l'ordre et à la place de la maquette.
5. **Pied de page** : rappel des seuils et de la règle de calcul.

## 5. Filtres
La page ne contient pas de segment visible, pour garder un export propre. Le volet Filtres propose la date d'extraction (par défaut, la dernière), la société et le commercial. Chaque visuel a un filtre de périmètre fixe.

## 6. Règles de gestion
- Une ligne = une ligne de commande non facturée. Les montants sont HT, en €, et affichés en millions.
- **Échu** : date de livraison d'origine < date d'extraction. Une ligne sans date d'origine compte uniquement dans le carnet total.
- **Bloqué** : code statut = `Code_Statut_Bloque` (20).
- Les libellés, l'ordre, la couleur et l'affichage (ou le regroupement en « Autres ») des statuts se règlent dans la feuille `Statuts`.
- Les noms de colonnes de l'export se saisissent dans `Parametres_Colonnes`. Le modèle renomme les colonnes et bloque l'actualisation en nommant toute colonne obligatoire manquante.

## 7. Mise à jour
Hypothèse : extraction **hebdomadaire**. Chaque export est **empilé** sous les précédents, avec une colonne de date d'extraction, pour alimenter la comparaison vs M-1 et les courbes de tendance.

## 8. Points à clarifier
1. **Âge moyen du carnet** : faut-il le calculer depuis la date de commande (choix retenu), pondéré par le montant ou en simple moyenne ?
2. **Part livrable** : la maquette donne 21,6 % = 10,4 / 48,2, soit le livrable 3 jours. Est-ce bien la règle voulue ?
3. **« Revente »** dans les titres : correspond-il bien au DAS « Distribution revente » ?
4. **Livrable 3 jours** : jours calendaires (retenu) ou jours ouvrés ?
5. **Retard moyen des échus** : pondéré par le montant (retenu) ou moyenne simple par ligne ?
6. **Zone libre** à droite des visuels 1 et 2 sur la maquette : faut-il la laisser vide ou y placer un visuel, par exemple l'évolution du carnet et des échus ?
