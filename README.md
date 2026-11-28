# Rapport Power BI – Carnet de commandes – Pilotage (pôle PMC)

Modèle Power BI paramétrable reproduisant la maquette `docs/reference_dashboard.html` :
- 6 colonnes de cartes (Pôle PMC, Distribution revente, BU Retail, Classique, Moderne, BtoB), avec variation vs M-1 et tendance ;
- un bandeau d'indicateurs à seuils ;
- 7 visuels de détail avec mise en forme conditionnelle.

Seul le carnet en cours est concerné (aucune ligne facturée). La page est prévue pour l'export PDF.

![Maquette de référence](docs/reference_dashboard.png)

## Contenu
| Fichier | Rôle |
|---|---|
| `besoin.md` | Fiche de besoin : périmètres, indicateurs, règles, points à clarifier |
| `modele/Carnet_Modele.xlsx` | **Paramètres** (bandeau, seuils, colonnes, statuts, colonnes de cartes) et **données fictives** |
| **`powerbi/Carnet_PMC/Carnet_PMC.pbip`** | **Projet Power BI prêt à ouvrir** : modèle + pages « Carnet PMC », « Paramètres », « Contrôle » déjà construites |
| `powerbi/modele_carnet.tmdl` | Modèle complet (requêtes, tables, relation, 93 mesures) à coller dans la vue TMDL |
| `powerbi/mesures.dax` | Les mêmes mesures pour la vue Requête DAX (plan B) |
| `powerbi/theme_carnet.json` | Thème Power BI aux couleurs de la maquette |
| `docs/guide_construction.md` | Construction pas à pas, avec la position de chaque visuel |
| `docs/valeurs_attendues.md` | Chiffres attendus avec les données fictives (recette) |
| `docs/reference_dashboard.*` | Maquette de référence fournie |
| `outils/` | Scripts de régénération (Python 3 + openpyxl) |

## Démarrage rapide
1. Copiez `modele/Carnet_Modele.xlsx` dans `C:\Carnet\`.
2. Copiez le dossier `powerbi/Carnet_PMC/` sur votre PC, puis double-cliquez sur `Carnet_PMC.pbip`.
3. Cliquez sur **Accueil › Actualiser**, puis comparez avec `docs/valeurs_attendues.md`.
4. Pour vos données : renseignez `Parametres_Colonnes`, puis faites pointer `CheminDonnees` vers votre export.

Voie manuelle (plan B) : collez `powerbi/modele_carnet.tmdl` dans la vue TMDL d'un rapport vide, puis suivez `docs/guide_construction.md`.

## Régénérer
```bash
python3 outils/generer_classeur.py            # classeur + valeurs attendues
cd outils && python3 generer_tmdl.py          # modèle TMDL + mesures DAX
python3 generer_pbip.py --schemas <dossier json-schemas/fabric>   # projet PBIP + validation des schémas
```
