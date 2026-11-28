# Projet : rapport Power BI « Carnet de commandes – Pilotage » (pôle PMC)

## Contexte
- Référence visuelle : `docs/reference_dashboard.html` / `.png`, fournie par l'utilisateur (v2 du projet, remplace la première maquette).
- KPI du **carnet en cours** (aucune ligne facturée). Page unique de 1600 × 2240 px pour l'export PDF, complétée par les pages Paramètres et Contrôle.
- Périmètres : Pôle PMC = DAS « Distribution revente » + « BU Retail » ; Distribution revente = Réseaux Classique + Moderne + BtoB.
- Calculs : la référence est la date d'extraction de chaque ligne, l'échéance est la date de livraison d'origine. « vs M-1 » compare à la dernière extraction du mois précédent.
- Fiche de besoin : `besoin.md`. Construction : `docs/guide_construction.md`. Recette : `docs/valeurs_attendues.md`.

## Conventions
- Langue : français, partout.
- Les noms de champs du modèle sont fixes. Les noms réels de l'export se saisissent dans `Parametres_Colonnes`, jamais dans le M.
- `powerbi/modele_carnet.tmdl` et `powerbi/mesures.dax` sont **générés** par `outils/generer_tmdl.py`. On ne les modifie pas à la main.
- `powerbi/Carnet_PMC/` (projet PBIP : modèle TMDL + rapport PBIR) est **généré** par `outils/generer_pbip.py`. On le valide contre les schémas officiels avec `--schemas <clone de microsoft/json-schemas>/fabric`. Versions de schéma : visualContainer 2.0.0, page 1.4.0, report 1.3.0.
- Visuels : filtre masqué `Segments[Ordre]` par visuel, et mesures « (col) » qui appliquent le périmètre (TREATAS sur DAS / Reseau).
- Colonnes, paramètres, statuts et segments sont définis dans `outils/generer_classeur.py` (`COLONNES`, `PARAMETRES`, `STATUTS`, `SEGMENTS`).
- Les données de `modele/Carnet_Modele.xlsx` sont fictives (graine 804, calibrées sur 48,2 M€).

## État d'avancement
- [x] v2 refaite sur la maquette HTML de l'utilisateur : classeur, modèle TMDL (93 mesures), thème, guide, valeurs attendues
- [ ] Réponses aux points à clarifier de `besoin.md`
- [x] Projet PBIP généré (111 mesures, 172 visuels sur la page Carnet PMC), JSON validé contre les schémas
- [ ] Ouverture du PBIP dans Power BI Desktop (non testable dans cet environnement Linux)
- [ ] Construction de la page, puis branchement des données réelles
