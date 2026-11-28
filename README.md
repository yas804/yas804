# Rapport Power BI – Carnet de commandes – Pilotage (pôle PMC)

Rapport du carnet de commandes en cours, construit sur la maquette `docs/reference_dashboard.html` :
- 6 colonnes de cartes (Pôle PMC, Distribution revente, BU Retail, Classique, Moderne, BtoB) ;
- un bandeau d'indicateurs à seuils ;
- 7 visuels de détail ;
- une page **Paramètres** et une page **Contrôle** pour le suivi de la qualité des données.

![Maquette de référence](docs/reference_dashboard.png)

**Mode d'emploi : [`docs/guide_construction.md`](docs/guide_construction.md)**

## Contenu
| Fichier | Rôle |
|---|---|
| `powerbi/Carnet_PMC/Carnet_PMC.pbip` | **Le rapport à ouvrir** (modèle + 3 pages) |
| `modele/Carnet_Modele.xlsx` | Paramètres : noms de vos colonnes, réseaux → DAS, statuts, colonnes de cartes, seuils, bandeau |
| `modele/demo/` | Export et référentiel PMC CA 2026 **fictifs**, pour tester |
| `powerbi/modele_carnet.tmdl`, `powerbi/mesures.dax` | Modèle seul (secours : vue TMDL / vue Requête DAX) |
| `powerbi/theme_carnet.json` | Thème |
| `besoin.md` | Fiche de besoin |
| `outils/` | Scripts de régénération (Python 3 + openpyxl) |

## Régénérer
```bash
python3 outils/generer_classeur.py
cd outils && python3 generer_tmdl.py && python3 generer_pbip.py --schemas <clone microsoft/json-schemas>/fabric
```
