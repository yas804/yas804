# Projet : rapport Power BI « Carnet de commandes – Pilotage » (pôle PMC)

## Comment travailler (important)
- L'utilisateur parle français et veut des réponses **courtes, directes, sans répéter les explications**.
- **Tout est généré par script.** On ne modifie jamais les fichiers générés à la main :
  1. `python outils/generer_classeur.py` → `modele/Carnet_Modele.xlsx` (paramètres) et `modele/demo/` (données fictives) ;
  2. `cd outils && python generer_tmdl.py` → `powerbi/modele_carnet.tmdl` et `powerbi/mesures.dax` ;
  3. `cd outils && python generer_pbip.py [--schemas <clone microsoft/json-schemas>/fabric]` → `powerbi/Carnet_PMC/` (PBIP).
- Dépendances : Python 3 + `openpyxl`. Pour la validation : `jsonschema` et `referencing`, plus `git clone https://github.com/microsoft/json-schemas`.
- Après chaque régénération, l'utilisateur ouvre `powerbi/Carnet_PMC/Carnet_PMC.pbip` et clique sur **Actualiser**. Il n'enregistre en .pbix qu'à la fin.
- **Ne pas écraser** le `Carnet_Modele.xlsx` que l'utilisateur a rempli dans son dossier `...\PMC SUIVI 2025\2027\`. Lui dire de le recopier seulement quand de nouvelles feuilles ou colonnes sont ajoutées.

## Données
- Chemins par défaut (paramètres M) :
  - `CheminParametres` = `C:\Users\YOUAHDANI\Desktop\DATA\PMC SUIVI 2025\2027\Carnet_Modele.xlsx` ;
  - `CheminDonnees` = `...\2027\RUN.xlsx` (export ERP du carnet) ;
  - `CheminReferentiel` = `...\2027\PMC CA 2026.xlsx` (onglet `Sheet1`).
- Les colonnes réelles de l'export sont saisies dans la feuille `Parametres_Colonnes` : Réseau, N° cmd, Date D'Origi, Article, Prix Total, Qte, Statut Expéd, Cat.Client, magasin, Zone, cde Bloca…
- Référentiel : `Article` ↔ `CodeArticle`, colonnes Categorie / FAMILLE_EXT / SS_FAMILLE_EXT / UNIVERS / MARQUE_REGROUPEMENT.
- DAS = Réseau → feuille `Reseaux` (REVENTE : ARTISANS ET INDUSTRIELS, CLASSIQUE, MODERNE ; RETAIL : EXPERT DU SOMMEIL, HESTIA SOFA, SHOWROOM, SITE HESTIA, SITE INTERNET).
- Périmètres (feuille `Colonnes_Cartes` = table Segments) : 1 Pôle PMC, 2 REVENTE, 3 RETAIL, 4 CLASSIQUE, 5 MODERNE, 6 BTOB (= ARTISANS ET INDUSTRIELS). Alias PMC/REVENTE/RETAIL/CLASSIQUE/MODERNE/BTOB.

## Règles de calcul (référence = date du jour)
- Échus = date d'origine < aujourd'hui. Livrable mois = échus + mois en cours. Livrable 3 jours = échus + J+3. **Carnet total = échus + M + M+1** (`Est_Carnet`). Les lignes au-delà de M+1 ou sans date sont seulement visibles dans la page Contrôle.
- Montant = Prix Total ; volume = Qte. Bloqué = statut 20 ou code blocage (paramètre `Bloque_Si_Code_Blocage`).
- **Pas de comparaison vs M-1 ni de courbes de tendance** (demande de l'utilisateur).

## Rapport (pages)
1. **Carnet PMC** (1600×900) : bandeau, 8 chiffres clés, synthèse par périmètre (réseaux sous leur DAS) + barre de composition, échéancier (Échus / Livrable mois / Livrable 3 jours / Total), 3 graphiques en barres groupées Carnet / Échu (type client · Classique, statut · Revente, catégorie · pôle).
2. **Produit · PMC · Revente · Retail** (1600×900) : 3 colonnes, chacune avec un titre, 3 chiffres clés et un tableau produit.
3. **Produit · Classique / Moderne / BtoB** : résumé CA (6 chiffres clés), tableau produit, échéancier, type client. Classique ajoute en plus une matrice par zone.
4. **Analyse des ventilations** : part du CA par catégorie / famille / sous-famille × 6 périmètres (aide à remplir `Lignes_Produit`).
5. **Paramètres**, **Contrôle** (réseaux non affectés, articles non référencés, statuts inconnus, lignes produit sans correspondance).
- Lignes produit affichées : feuille `Lignes_Produit` (Perimetre, Ordre, Libelle = nom affiché, Colonne_Source, Valeur = valeur exacte du référentiel). Les valeurs fournies par l'utilisateur sont dans `LIGNES_PRODUIT` (generer_classeur.py).
- **15 styles** (A à J + V1 à V5 des planches `docs/inspiration_visuels`, feuille `Styles`, paramètre `Style_Defaut`) choisis par le segment « Style » synchronisé, en haut à droite de chaque page. Toutes les couleurs des visuels passent par les mesures « Style … ». Les zones de texte fixes utilisent un gris neutre. Les graphiques ont des couleurs fixes, prises dans le thème `THEME_RAPPORT` de generer_pbip.py (V2 par défaut, `--theme V1…V5|carnet`). Colonnes `chaleur1-4` et `chaleur_texte` calculées par le script (carte de chaleur des matrices par zone).
- **Filtres** : segments déroulants synchronisés DAS, Réseau, Zone, Catégorie, Société (bande sous le bandeau sur Carnet PMC, dans le bandeau sur les pages Produit). Ils se cumulent avec les périmètres (KEEPFILTERS).

## Conventions techniques
- Requête M `Carnet` autonome (lit les paramètres, l'export et le référentiel → pas d'erreur Formula.Firewall). Elle détecte seule l'onglet et la ligne d'en-tête. Les listes et les tables de correspondance sont bufferisées.
- `Extraction` et `Colonnes_Matrice` = tables calculées DAX. `Segments`, `Lignes_Produit` et `Styles` = tables sans relation, avec des mesures « (col) », « (périmètre) » et « (ligne) » via TREATAS.
- PBIR : visualContainer 2.0.0, page 1.4.0, report 1.3.0 ; polices en pile CSS (`'Segoe UI', wf_segoe-ui_normal, …`) ; filtre masqué `Segments[Ordre]` sur chaque visuel de périmètre.

## Reste à faire
- Faire valider par l'utilisateur, sur ses vraies données, le rendu des pages, les styles et les chiffres.
- Contrôle des chiffres (skill powerbi-maquette-controle) dès que les données réelles sont accessibles en local.

# Agent « Coworker M » (assistant du superviseur, plateforme téléphonique Richbond — binômes FDVT)
- Plateforme = **binômes FDVT** (FDV terrain + téléconseiller). Hiérarchie : 1 pôle → 2 DAS → 7 réseaux ; 3 zones (NORD, CENTRE, SUD) → 12 FDVT ; 6 catégories.
- Livrable central : classeur unique « Pilotage de la plateforme téléphonique – FDVT » (formules Excel, sans macro), généré par `outils/generer_pilotage_fdvt.py` :
  `agents/coworker-m/classeur/Pilotage_Plateforme_FDVT.xlsx` (vierge, date de suivi = aujourd'hui) et `agents/coworker-m/demo/Pilotage_Plateforme_FDVT_demo.xlsx` (fictif oct.–nov. 2026, suivi figé au 26/11/2026).
  Onglets : Lisez-moi, Brief_Matinal, Controles, Synthese_Carnet, Objectifs, Suivi_Journalier, Rythme_Saisie, Cadence_Facturation, Perf_Telephonie, Scorecard, Planning_Mois, Presence_Synthese, saisies (Carnet_Cmd A–L, Telephonie, Absences, Audit_Appels, Fiche_Audit), Referentiel, Parametres.
  Couleurs : jaune = saisie, gris = calcul, texte bleu = paramètre. Jours ouvrés lundi–vendredi hors fériés. Échu = échéance dépassée et statut « En carnet ». Réalisé = jusqu'à la veille.
  Capacités : carnet 4 000, absences 500, téléphonie 400, audits 300.
- Formules : pas de TEXT() avec codes de date (Excel FR) → DAY/MONTH/YEAR, FIXED() pour les montants ; pas de fonctions matricielles ni dynamiques ; noms définis ASCII. Vérifier après chaque modification : recalcul LibreOffice (`soffice --headless --convert-to xlsx`) puis 0 cellule en erreur.
- Sources de l'agent : `agents/coworker-m/SKILL.md`, `modeles/`, `scripts/kpi_plateforme.py` (analyse appel par appel ; `--classeur` rattache les agents aux FDVT ; onglet `Pour_Telephonie` à recopier dans Telephonie). Tout le reste est généré par `python outils/generer_coworker_m.py` (classeurs, démo d'appels, `.claude/agents/coworker-m.md`, `agents/coworker-m.zip` à réimporter dans Claude).
- Test script : `cd agents/coworker-m/demo && python ../scripts/kpi_plateforme.py --appels Export_Appels_demo.xlsx --classeur Pilotage_Plateforme_FDVT_demo.xlsx --carnet ../../../modele/demo/Export_Carnet.xlsx --sortie Rapport_KPI_demo.xlsx`.
- Ne pas écraser le classeur FDVT rempli par l'utilisateur.
- Périmètre à toujours couvrir, avec insistance sur le volet **data analyst** : scorecards, objectifs, suivi des KPI, performance téléphonie et KPI opérationnels, tableaux de bord, reporting et suivis, carnet de commandes et distribution, réseaux et zones, rythme de saisie, facturation, gestion d'équipe (absences, congés, maladies, récupérations, permanences, effectif minimal), fiches d'évaluation, audit qualité des appels, réclamations.
- Format des réponses de l'agent = celui de l'utilisateur : direct, étapes numérotées, livrables précédés de 📥.
