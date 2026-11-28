# Projet : rapport Power BI « Carnet de commandes »

## Contexte
- Rapport de KPI sur le **carnet en cours** (aucune ligne facturée). Il s'adresse à la direction, à l'ADV et aux commerciaux, ainsi qu'à la logistique.
- Page unique de 1600 × 1720 px, prévue pour l'export PDF. Elle est complétée par les pages Paramètres et Contrôle.
- Périmètres : DAS1, DAS2, RESEAU1, RESEAU2, RESEAU3. La référence des calculs est la date d'extraction de chaque ligne.
- Fiche de besoin : `besoin.md`. Construction : `docs/guide_construction.md`.

## Conventions
- Langue : français, partout (mesures, colonnes, documentation).
- Les noms de champs du modèle sont fixes (`Carnet[Montant_HT]`, etc.). Les noms réels de l'export se saisissent dans `Parametres_Colonnes` du classeur, jamais dans le M.
- `powerbi/modele_carnet.tmdl` est **généré** par `outils/generer_tmdl.py`. On modifie le script, puis on régénère.
- La liste des colonnes est définie à un seul endroit : `COLONNES` dans `outils/generer_classeur.py`.
- Les données de `modele/Carnet_Modele.xlsx` sont fictives (graine 804).

## État d'avancement
- [x] Fiche de besoin v1 (à valider : voir « Points à clarifier »)
- [x] Classeur de paramètres et données fictives
- [x] Modèle TMDL : requêtes paramétrées, relations, 54 mesures
- [x] Thème, maquette et guide de construction
- [ ] Validation de la fiche par l'utilisateur
- [ ] Test du script TMDL dans Power BI Desktop (non testable dans cet environnement Linux)
- [ ] Construction de la page dans Power BI Desktop, puis branchement des données réelles
