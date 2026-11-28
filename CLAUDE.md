# Projet : rapport Power BI « Carnet de commandes – Pilotage » (pôle PMC)

## Contexte
- Référence visuelle : `docs/reference_dashboard.html` / `.png` (maquette de l'utilisateur).
- KPI du carnet en cours. L'utilisateur ouvre le PBIP, renseigne 3 chemins, puis enregistre en .pbix.
- Données réelles : un export ERP (colonnes réelles déjà saisies dans `Parametres_Colonnes`) et un classeur référentiel, feuille « PMC CA 2026 », lié par `Article` ↔ `CodeArticle`.
- DAS = déduit du Réseau (feuille `Reseaux` : REVENTE / RETAIL). Colonnes de cartes : Pôle, REVENTE, RETAIL, CLASSIQUE, MODERNE, ARTISANS ET INDUSTRIELS.
- Dates (référence = date du jour) : échus = date d'origine < aujourd'hui ; livrable = échus + mois M ; carnet total = échus + M + M+1. Les lignes au-delà de M+1 ou sans date restent dans la table, mais `Est_Carnet` = faux.
- **Pas de comparaison vs M-1 ni de courbes de tendance** : c'est la demande de l'utilisateur.
- Mode d'emploi : `docs/guide_construction.md`. Besoin : `besoin.md`.

## Conventions
- Langue : français. L'utilisateur veut des réponses **courtes et directes**, sans jargon.
- Tout est généré :
  - `outils/generer_classeur.py` : classeur de paramètres et données de démonstration ;
  - `outils/generer_tmdl.py` : modèle ;
  - `outils/generer_pbip.py` : projet PBIP, validé avec `--schemas`.
- On ne modifie jamais les fichiers générés à la main.
- La requête M `Carnet` est autonome : elle lit les paramètres, l'export et le référentiel, ce qui évite l'erreur Formula.Firewall. Les tables de correspondance et les listes de classement sont bufferisées (performance).
- Les tables `Extraction` et `Colonnes_Matrice` sont des tables calculées DAX.
- Polices PBIR : pile CSS (`'Segoe UI', wf_segoe-ui_normal, …`), sinon Power BI affiche une police à empattements.
- Visuels : filtre masqué `Segments[Ordre]` sur chaque visuel, et mesures « (col) » qui appliquent le périmètre via TREATAS sur DAS / Reseau.

## État d'avancement
- [x] v2 sur la maquette, PBIP ouvert et actualisé par l'utilisateur (données de démo)
- [x] v3 : colonnes réelles, référentiel PMC CA 2026, Réseau → DAS, nouvelles règles de dates, page Contrôle enrichie
- [x] Pages produit (4) : PMC·Revente·Retail, Classique (+ matrice zones), Moderne, BtoB — chiffres clés + tableau Lignes_Produit. Page « Analyse des ventilations ». Ancienne page « Carnet par produit » remplacée. Détail : un tableau par périmètre, piloté par la feuille `Lignes_Produit` (périmètre, libellé, colonne du référentiel, valeur). Colonnes : CA (M€), part, qté, qté échue, % qté échue. Hiérarchie catégorie › famille › sous-famille par retrait. Table `Lignes_Produit` sans relation ; mesures « (périmètre) » puis « (ligne) » via TREATAS. Libellés rendus uniques (tri) par des caractères invisibles U+200B.
- [ ] Test avec l'export réel et le vrai référentiel
