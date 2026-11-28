# Rapport Power BI – Carnet de commandes

Modèle Power BI paramétrable pour le suivi du **carnet de commandes en cours** (lignes non facturées) : cartes pôle et par périmètre (DAS1, DAS2, RESEAU1-3), tendances et 10 ventilations, avec mise en forme conditionnelle. Une seule page est prévue pour l'export PDF.

![Maquette](docs/maquette_page.png)

## Contenu

| Fichier | Rôle |
|---|---|
| `besoin.md` | Fiche de besoin : indicateurs, règles de gestion, points à clarifier |
| `modele/Carnet_Modele.xlsx` | Classeur de **paramètres** (en-tête, seuils, correspondance des colonnes, périmètres) et **données fictives** |
| `powerbi/modele_carnet.tmdl` | Script du modèle complet (requêtes, tables, relations, 54 mesures) à coller dans la vue TMDL de Power BI Desktop |
| `powerbi/theme_carnet.json` | Thème Power BI (couleurs, polices, styles des visuels) |
| `docs/guide_construction.md` | Construction pas à pas de la page, visuel par visuel |
| `docs/maquette_page.png` / `.html` | Maquette cible, calculée sur les données fictives |
| `outils/` | Scripts de régénération (Python 3 + openpyxl ; Node + Playwright pour la capture) |

## Démarrage rapide

1. Copiez `modele/Carnet_Modele.xlsx` dans `C:\Carnet\`.
2. Dans Power BI Desktop, désactivez les niveaux de confidentialité pour le fichier, puis ouvrez la vue TMDL, collez `powerbi/modele_carnet.tmdl` et cliquez sur **Appliquer**, puis **Actualiser**.
3. Appliquez le thème et construisez la page en suivant `docs/guide_construction.md`.
4. Pour brancher vos données, renseignez `Parametres_Colonnes` avec les noms de vos colonnes, puis faites pointer le paramètre `CheminDonnees` vers votre export.

## Régénérer

```bash
python3 outils/generer_classeur.py        # classeur + statistiques de la maquette
cd outils && python3 generer_tmdl.py      # script TMDL
cd .. && python3 outils/generer_maquette.py && node outils/capture.js
```
