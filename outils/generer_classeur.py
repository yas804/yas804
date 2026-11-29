"""Génère le classeur de paramètres et les fichiers de démonstration.

  modele/Carnet_Modele.xlsx       paramètres (feuilles jaunes à saisir)
  modele/demo/Export_Carnet.xlsx  export ERP FICTIF, avec les vrais noms de colonnes
  modele/demo/PMC_CA_2026.xlsx    référentiel articles FICTIF (feuille « PMC CA 2026 »)

Usage : python3 outils/generer_classeur.py
"""
from __future__ import annotations

import random
from datetime import date, timedelta
from pathlib import Path
from urllib.parse import quote

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo

RACINE = Path(__file__).resolve().parents[1]
SORTIE = RACINE / "modele" / "Carnet_Modele.xlsx"
DEMO = RACINE / "modele" / "demo"

random.seed(804)
MARINE = "13233B"
ENTETE = PatternFill("solid", fgColor=MARINE)
SAISIE = PatternFill("solid", fgColor="FFF4CC")


def logo_svg(texte: str, couleur: str) -> str:
    svg = (
        "<svg xmlns='http://www.w3.org/2000/svg' width='160' height='64' viewBox='0 0 160 64'>"
        f"<rect x='1' y='1' width='158' height='62' rx='10' fill='{couleur}'/>"
        "<text x='80' y='42' font-family='Segoe UI,Arial' font-size='26' font-weight='700' "
        f"fill='white' text-anchor='middle'>{texte}</text></svg>"
    )
    return "data:image/svg+xml;utf8," + quote(svg, safe="/:=' ,.")


# ====================================================================== paramètres généraux
PARAMETRES = [
    ("Titre_Page", "Carnet de commandes – Pilotage", "Titre affiché dans le bandeau"),
    ("Pole", "PMC", "Nom du pôle (bandeau et 1re colonne de cartes)"),
    ("Direction", "[Direction]", "Nom de la direction (bandeau)"),
    ("Plateforme", "[Plateforme]", "Nom de la plateforme (bandeau)"),
    ("Societe_1_Code", "SM", "Code court de la société 1 (gauche)"),
    ("Societe_1_Nom", "[Nom société 1]", "Nom complet de la société 1"),
    ("Societe_1_Logo", logo_svg("SM", "#1E5AA8"), "Lien web (https://…) ou data URI de l'image du logo 1"),
    ("Societe_2_Code", "RB", "Code court de la société 2 (droite)"),
    ("Societe_2_Nom", "[Nom société 2]", "Nom complet de la société 2"),
    ("Societe_2_Logo", logo_svg("RB", "#0F766E"), "Lien web (https://…) ou data URI de l'image du logo 2"),
    ("Date_Reference", None, "VIDE = date du jour de l'actualisation (recommandé). Sinon : date à utiliser comme « aujourd'hui »"),
    ("Jours_Livrable_Court", 3, "Horizon du « Livrable 3 jours » (jours calendaires, échus inclus)"),
    ("Seuil_Echu_Vert", 0.125, "Pastille % échu verte si < seuil"),
    ("Seuil_Echu_Orange", 0.135, "Pastille % échu orange si < seuil ; rouge au-delà"),
    ("Seuil_Retard_Vert", 3, "Retard moyen des échus : vert si ≤ (jours)"),
    ("Seuil_Retard_Orange", 7, "Retard moyen des échus : orange si ≤ (jours) ; rouge au-delà"),
    ("Seuil_Age_Vert", 7, "Âge moyen du carnet : vert si ≤ (jours)"),
    ("Seuil_Age_Orange", 14, "Âge moyen du carnet : orange si ≤ (jours) ; rouge au-delà"),
    ("Code_Statut_Bloque", "20", "Statut d'expédition considéré comme bloqué"),
    ("Bloque_Si_Code_Blocage", "Oui", "Oui = une ligne avec un code de blocage (colonne « cde Bloca ») est aussi comptée bloquée"),
    ("Nb_Magasins_Principaux", 3, "Magasins détaillés dans les matrices (les autres → « Autres »)"),
    ("Nb_Familles_Principales", 6, "Familles détaillées (les autres → « Autres familles »)"),
    ("Nb_Categories_Principales", 6, "Catégories détaillées (les autres → « Autres catégories »)"),
    ("Nb_Sous_Familles_Principales", 6, "Sous-familles détaillées (les autres → « Autres sous-familles »)"),
    ("Nb_Marques_Principales", 6, "Marques détaillées (les autres → « Autres marques »)"),
    ("Style_Defaut", "C", "Style si aucun choix dans le segment « Style » (A à J ou V1 à V5, voir feuille Styles)"),
    ("Feuille_Donnees", None, "Onglet de l'export à lire. VIDE = premier onglet du fichier"),
    ("Separateur_CSV", ";", "Séparateur si l'export est un fichier CSV"),
    ("Feuille_Referentiel", "Sheet1", "Onglet (ou tableau) du classeur référentiel articles"),
    ("Ref_Code", "CodeArticle", "Colonne du référentiel : code article (clé de liaison avec la colonne Article de l'export)"),
    ("Ref_Univers", "UNIVERS", "Colonne du référentiel : univers"),
    ("Ref_Categorie", "Categorie", "Colonne du référentiel : catégorie (visuels « par catégorie »)"),
    ("Ref_Famille", "FAMILLE_EXT", "Colonne du référentiel : famille (colonnes des matrices magasin × famille)"),
    ("Ref_Sous_Famille", "SS_FAMILLE_EXT", "Colonne du référentiel : sous-famille"),
    ("Ref_Marque", "MARQUE_REGROUPEMENT", "Colonne du référentiel : marque"),
]

# Champ du modèle -> (nom de colonne de VOTRE export, type, obligatoire, description)
COLONNES = [
    ("Date_Extraction", None, "Date", "Non", "Laisser vide : la date de référence est la date du jour"),
    ("Reseau", "Réseau", "Texte", "Oui", "Réseau (CLASSIQUE, MODERNE, SHOWROOM…) – le DAS est déduit via la feuille Reseaux"),
    ("Societe", "Ste Mére", "Texte", "Non", "Société"),
    ("N_Commande", "N° cmd", "Texte", "Oui", "Numéro de commande"),
    ("N_Ligne", "N° ligne", "Texte", "Non", "Numéro de ligne"),
    ("Type_Commande", "type cmd", "Texte", "Non", "Type de commande"),
    ("Date_Commande", "date Cmd", "Date", "Non", "Date de commande (âge du carnet)"),
    ("Date_Livraison_Origine", "Date D'Origi", "Date", "Oui", "Date de livraison d'origine : base des échus / livrable / M+1"),
    ("Code_Client", "cde Client", "Texte", "Non", "Code client"),
    ("Nom_Client", "Désign", "Texte", "Non", "Nom du client"),
    ("Type_Client", "Cat.Client", "Texte", "Non", "Catégorie client (visuel « par type de client »)"),
    ("Region", "Région", "Texte", "Non", "Région"),
    ("Zone", "Zone", "Texte", "Non", "Zone (lignes des matrices de la page « Carnet par produit »)"),
    ("Magasin_Usine", "magasin", "Texte", "Non", "Magasin (matrices magasin × famille)"),
    ("Code_Statut", "Statut Expéd", "Texte", "Non", "Statut d'expédition (voir feuille Statuts)"),
    ("Code_Blocage", "cde Bloca", "Texte", "Non", "Code de blocage (voir paramètre Bloque_Si_Code_Blocage)"),
    ("Code_Article", "Article", "Texte", "Oui", "Code article : clé vers le référentiel PMC CA 2026"),
    ("Designation_Article", "Description", "Texte", "Non", "Libellé article"),
    ("Quantite", "Qte", "Nombre", "Non", "Quantité"),
    ("Montant_HT", "Prix Total", "Nombre", "Oui", "Montant de la ligne"),
]

RESEAUX = [(r, d) for r, d in [  # Réseau (valeur exacte de l'export), DAS
    ("ARTISANS ET INDUSTRIELS", "REVENTE"),
    ("CLASSIQUE", "REVENTE"),
    ("MODERNE", "REVENTE"),
    ("EXPERT DU SOMMEIL", "RETAIL"),
    ("HESTIA SOFA", "RETAIL"),
    ("SHOWROOM", "RETAIL"),
    ("SITE HESTIA", "RETAIL"),
    ("SITE INTERNET", "RETAIL"),
]]

STATUTS = [  # Code, Libelle, Afficher, Ordre, Couleur
    ("30", "Confirmé", "Oui", 1, "#1E5AA8"),
    ("25", "Approuvé", "Oui", 2, "#0F766E"),
    ("24", "Prod dispo", "Oui", 3, "#15803D"),
    ("20", "Bloqué", "Oui", 4, "#B91C1C"),
    ("10", "Saisi", "Non", 10, "#94A3B8"),
    ("15", "Attente appro", "Non", 11, "#94A3B8"),
    ("40", "Expédié partiel", "Non", 12, "#94A3B8"),
]

# Lignes produit par périmètre : (libellé, colonne du référentiel). Valeurs exactes de PMC CA 2026 (liste fournie par l'utilisateur).
_BANQUETTE = [("BANQUETTE", "Categorie"), ("BQ NUE", "FAMILLE_EXT"), ("monobloc", "SS_FAMILLE_EXT"), ("COMPLEXE", "SS_FAMILLE_EXT"),
              ("BQ PRETE A L EMPLOI", "FAMILLE_EXT"), ("BQMO.H PIQUE", "SS_FAMILLE_EXT"), ("BQMO HOUSSE", "SS_FAMILLE_EXT")]
_LITERIE = [("MATELAS", "Categorie"), ("MA RESSORT", "FAMILLE_EXT"), ("MA MOUSSE", "FAMILLE_EXT"),
            ("OREILLER", "Categorie"), ("COUETTE", "Categorie"), ("REMBOURRAGE", "Categorie"), ("FEUILLE", "FAMILLE_EXT"),
            ("EMBALLAGE & AUTO", "Categorie")]
LIGNES_PRODUIT = [
    ("PMC", _BANQUETTE + _LITERIE),
    ("REVENTE", _BANQUETTE + _LITERIE),
    ("RETAIL", [("MATELAS", "Categorie"), ("MA RESSORT", "FAMILLE_EXT"), ("MA MOUSSE", "FAMILLE_EXT"), ("MA APPOINT", "FAMILLE_EXT"),
                ("OREILLER", "Categorie"), ("LINGE", "Categorie"), ("BANQUETTE", "Categorie"), ("BQMO.H PIQUE", "SS_FAMILLE_EXT")]),
    ("CLASSIQUE", _BANQUETTE + _LITERIE),
    ("MODERNE", [("BQ PRETE A L EMPLOI", "FAMILLE_EXT"), ("MATELAS", "Categorie"), ("MA RESSORT", "FAMILLE_EXT"), ("MA MOUSSE", "FAMILLE_EXT"),
                 ("OREILLER", "Categorie"), ("COUETTE", "Categorie"), ("REMBOURRAGE", "Categorie"), ("FEUILLE", "FAMILLE_EXT"),
                 ("EMBALLAGE & AUTO", "Categorie")]),
    ("BTOB", [("REMBOURRAGE", "Categorie"), ("FEUILLE", "FAMILLE_EXT"), ("FIL", "FAMILLE_EXT"), ("BLOC", "FAMILLE_EXT"),
              ("EMBALLAGE & AUTO", "Categorie"), ("MOUSSE AUTO", "SS_FAMILLE_EXT"), ("CHOKAIR", "SS_FAMILLE_EXT"),
              ("PROTECTOR", "SS_FAMILLE_EXT"), ("TISSU", "Categorie"), ("FIL SYNTHETIQUE", "Categorie")]),
]

# Styles du rapport (choix dans Power BI : segment « Style » en haut de chaque page, ou paramètre Style_Defaut)
STYLE_COLONNES = ["page", "carte", "bordure", "texte", "texte_doux", "titre", "bandeau", "bandeau_texte", "bandeau_texte_doux",
                  "entete", "entete_texte", "accent", "accent2", "echu", "echus_fond", "ligne_categorie", "total_fond"]
STYLES = [
    ("A", "Clair épuré", "#F7F8FA", "#FFFFFF", "#E5E7EB", "#0F172A", "#6B7280", "#0F172A", "#FFFFFF", "#0F172A", "#6B7280",
     "#F3F4F6", "#374151", "#0EA5A4", "#6366F1", "#EA580C", "#FFF7ED", "#F0FDFA", "#F3F4F6"),
    ("B", "Sombre", "#0B1220", "#111A2E", "#24324A", "#E2E8F0", "#94A3B8", "#F8FAFC", "#0F172A", "#F8FAFC", "#94A3B8",
     "#1E293B", "#E2E8F0", "#38BDF8", "#22C55E", "#FB923C", "#2A1A10", "#16233D", "#1E293B"),
    ("C", "Bleu marine", "#F4F7FB", "#FFFFFF", "#D9E2EC", "#1E293B", "#64748B", "#13233B", "#13233B", "#FFFFFF", "#CBD5E1",
     "#13233B", "#FFFFFF", "#1E5AA8", "#0F766E", "#B45309", "#FEF3C7", "#EEF3FA", "#EEF2F7"),
    ("D", "Ardoise corporate", "#F1F3F5", "#FFFFFF", "#D5DBE1", "#212529", "#6C757D", "#212529", "#343A40", "#FFFFFF", "#ADB5BD",
     "#495057", "#FFFFFF", "#495057", "#868E96", "#C92A2A", "#FFF5F5", "#F1F3F5", "#E9ECEF"),
    ("E", "Vert forêt", "#F3F7F4", "#FFFFFF", "#D3E4D8", "#1B2E22", "#5F7466", "#14532D", "#14532D", "#FFFFFF", "#BBD9C4",
     "#166534", "#FFFFFF", "#15803D", "#65A30D", "#C2410C", "#FFF4E6", "#ECFDF3", "#E7F3EA"),
    ("F", "Bordeaux", "#F8F5F5", "#FFFFFF", "#E8D9DB", "#2B1B1E", "#7A6367", "#5C1A24", "#5C1A24", "#FFFFFF", "#E3C4C9",
     "#7F1D2D", "#FFFFFF", "#9F1239", "#B7791F", "#C2410C", "#FFF4E6", "#FCEEF0", "#F3E8EA"),
    ("G", "Océan", "#F0F7FB", "#FFFFFF", "#CFE3EF", "#0C2A3E", "#5B7A8E", "#0B4F71", "#0B4F71", "#FFFFFF", "#B5D6E8",
     "#0E6E9E", "#FFFFFF", "#0284C7", "#14B8A6", "#EA580C", "#FFF7ED", "#E6F4FB", "#E3EFF6"),
    ("H", "Graphite & or", "#F5F4F0", "#FFFFFF", "#E2DED3", "#1F1F1F", "#6E6A60", "#1F1F1F", "#1F1F1F", "#F5D27A", "#BDB6A2",
     "#2E2E2E", "#F5D27A", "#B8860B", "#4B5563", "#B91C1C", "#FEF2F2", "#FAF6EA", "#F0EDE4"),
    ("I", "Minimal noir & blanc", "#FFFFFF", "#FFFFFF", "#D4D4D4", "#111111", "#6B6B6B", "#111111", "#FFFFFF", "#111111", "#6B6B6B",
     "#111111", "#FFFFFF", "#111111", "#737373", "#DC2626", "#FEF2F2", "#F5F5F5", "#F0F0F0"),
    ("J", "Indigo nuit", "#0F1024", "#181A36", "#2C2F5A", "#E4E6FF", "#9A9CC9", "#FFFFFF", "#14152E", "#FFFFFF", "#9A9CC9",
     "#272A52", "#E4E6FF", "#818CF8", "#F472B6", "#FBBF24", "#2B2410", "#1F2246", "#232650"),
    # styles « inspiration » (planches docs/inspiration_visuels)
    ("V1", "Minimal clair", "#F7F8FA", "#FFFFFF", "#E8EAEE", "#111827", "#6B7280", "#111827", "#FFFFFF", "#111827", "#6B7280",
     "#F3F4F6", "#374151", "#14B8A6", "#6366F1", "#F97316", "#FFF7ED", "#F0FDFA", "#F3F4F6"),
    ("V2", "Corporate marine", "#EEF2F7", "#FFFFFF", "#D5DEE9", "#1B2A41", "#5C6B80", "#0F2744", "#0F2744", "#FFFFFF", "#A9B8CC",
     "#0F2744", "#FFFFFF", "#1F5FAD", "#2E8B8B", "#C8501E", "#FCEFE7", "#EAF1FA", "#E4EAF2"),
    ("V3", "Sombre néon", "#0A0F1E", "#121A2E", "#22304D", "#E5ECFF", "#8A97B8", "#FFFFFF", "#0D1426", "#FFFFFF", "#8A97B8",
     "#1A2440", "#E5ECFF", "#22D3EE", "#A78BFA", "#FB7185", "#2A1420", "#16213B", "#1A2440"),
    ("V4", "Pastel doux", "#FAF7F2", "#FFFFFF", "#EDE6DA", "#3D3A35", "#8A8478", "#3D3A35", "#F3ECE1", "#3D3A35", "#8A8478",
     "#F3ECE1", "#5A554C", "#7FB3A8", "#B3A4D6", "#E8A87C", "#FDF1E8", "#EEF6F4", "#F3ECE1"),
    ("V5", "Contraste éditorial", "#FFFFFF", "#FFFFFF", "#111111", "#111111", "#555555", "#111111", "#111111", "#FFFFFF", "#BBBBBB",
     "#111111", "#FFFFFF", "#111111", "#7A7A7A", "#E4572E", "#FDECE7", "#F2F2F2", "#EDEDED"),
]


def _melange(c1: str, c2: str, t: float) -> str:
    """Couleur c1 mélangée à c2 (t = part de c1)."""
    a, b = [int(c1[i:i + 2], 16) for i in (1, 3, 5)], [int(c2[i:i + 2], 16) for i in (1, 3, 5)]
    return "#" + "".join(f"{round(x * t + y * (1 - t)):02X}" for x, y in zip(a, b))


def _clair(c: str) -> bool:
    r, g, b = [int(c[i:i + 2], 16) / 255 for i in (1, 3, 5)]
    return 0.2126 * r + 0.7152 * g + 0.0722 * b > 0.5


# Couleurs calculées : 4 niveaux de la carte de chaleur (accent mélangé au fond de carte) + couleur du texte sur les 2 niveaux forts
STYLE_COLONNES += ["chaleur1", "chaleur2", "chaleur3", "chaleur4", "chaleur_texte"]
_i = {c: k for k, c in enumerate(STYLE_COLONNES)}
STYLES = [s + tuple(_melange(s[2 + _i["accent"]], s[2 + _i["carte"]], t) for t in (0.15, 0.35, 0.6, 0.85))
          + (("#111111" if _clair(_melange(s[2 + _i["accent"]], s[2 + _i["carte"]], 0.6)) else "#FFFFFF"),) for s in STYLES]

# Hiérarchie fictive du référentiel de démonstration : catégorie -> famille -> sous-familles
_HIER = {
    "BANQUETTE": {"BQ NUE": ["monobloc", "COMPLEXE"], "BQ PRETE A L EMPLOI": ["BQMO.H PIQUE", "BQ PRETE A L EMPLOI", "BQMO HOUSSE"]},
    "MATELAS": {"MA RESSORT": ["MAR 1", "MAR 2"], "MA MOUSSE": ["MM HR"], "MA APPOINT": ["MAP 1"]},
    "OREILLER": {"OREILLER STD": ["OR 1"]}, "COUETTE": {"COUETTE STD": ["CT 1"]},
    "REMBOURRAGE": {"FEUILLE": ["FE 1"], "FIL": ["FI 1"], "BLOC": ["BL 1"]},
    "EMBALLAGE & AUTO": {"EMBALLAGE": ["MOUSSE AUTO", "CHOKAIR", "PROTECTOR"]},
    "TISSU": {"TISSU STD": ["TI 1"]}, "FIL SYNTHETIQUE": {"FIL SYNTH": ["FS 1"]}, "LINGE": {"LINGE STD": ["LI 1"]},
}

SEGMENTS = [  # Ordre, Libellé affiché, Niveau (Pôle / DAS / Réseau), Valeur (DAS de la feuille Reseaux ou Réseau de l'export), Couleur, Alias (nom court utilisé dans Lignes_Produit)
    (1, "Pôle PMC", "Pôle", None, "#0F766E", "PMC"),
    (2, "Distribution revente", "DAS", "REVENTE", "#1E5AA8", "REVENTE"),
    (3, "BU Retail", "DAS", "RETAIL", "#1E5AA8", "RETAIL"),
    (4, "Classique", "Réseau", "CLASSIQUE", "#1E5AA8", "CLASSIQUE"),
    (5, "Moderne", "Réseau", "MODERNE", "#1E5AA8", "MODERNE"),
    (6, "BtoB (Artisans & ind.)", "Réseau", "ARTISANS ET INDUSTRIELS", "#1E5AA8", "BTOB"),
]


# ====================================================================== démonstration
def generer_demo() -> tuple[list[dict], list[dict]]:
    """Export fictif (colonnes réelles) + référentiel fictif. Dates autour du jour de génération."""
    aujourd_hui = date.today()
    articles = []
    for i in range(1, 401):
        cat = random.choices(list(_HIER), [22, 26, 9, 7, 12, 10, 5, 4, 5])[0]
        fam = random.choice(list(_HIER[cat]))
        articles.append({"CodeArticle": f"{100000 + i}", "Libellé Article": f"Article {i}", "UNIVERS": random.choice(["Literie", "Salon", "Industrie"]),
                         "Categorie": cat, "FAMILLE_EXT": fam, "SS_FAMILLE_EXT": random.choice(_HIER[cat][fam]),
                         "Categorie_de_regoupement": "", "Regroupement_ss_famille": "",
                         "MARQUE_REGROUPEMENT": random.choice(["Marque A", "Marque B", "Marque C", "Marque D", "Marque E", "Marque F", "Marque G"]), "Marque_EXT": ""})
    poids_reseau = [("CLASSIQUE", 36), ("MODERNE", 24), ("ARTISANS ET INDUSTRIELS", 18), ("SHOWROOM", 7), ("SITE INTERNET", 6),
                    ("EXPERT DU SOMMEIL", 4), ("HESTIA SOFA", 3), ("SITE HESTIA", 2)]
    statuts = [("30", 26), ("25", 14), ("24", 11), ("20", 6), ("10", 22), ("15", 14), ("40", 7)]
    lignes = []
    for n in range(1, 1501):
        reseau = random.choices([r for r, _ in poids_reseau], [w for _, w in poids_reseau])[0]
        d_cde = aujourd_hui - timedelta(days=random.randint(0, 40))
        client = random.randint(1, 260)
        for ligne in range(1, random.randint(1, 3) + 1):
            origine = d_cde + timedelta(days=random.choice([2, 5, 7, 10, 14, 21, 30, 45, 60]))
            qte = random.randint(1, 30)
            art = random.choice(articles[:380])  # 20 articles du référentiel jamais vendus
            code_art = art["CodeArticle"] if random.random() > 0.01 else "999999"  # ~1 % d'articles inconnus (contrôle)
            lignes.append({
                "Réseau": reseau, "Ste Mére": random.choice(["SM", "RB"]), "N° cmd": f"C{n:06d}", "N° ligne": ligne,
                "type cmd": random.choice(["Standard", "Express"]), "date Cmd": d_cde, "Date D'Origi": origine,
                "cde Client": f"CL{client:05d}", "Désign": f"Client {client:03d}",
                "Cat.Client": random.choices(["Diamant", "Gold", "Particulier", "Select", "Silver", "VIP"], [26, 22, 18, 14, 10, 4])[0],
                "Région": random.choice(["Nord", "Centre", "Sud", "Est", "Ouest"]),
                "Zone": random.choice(["Zone 1", "Zone 2", "Zone 3", "Zone 4"]),
                "magasin": random.choices(["M011", "M021", "M031", "M041", "M051"], [36, 31, 21, 7, 5])[0],
                "Statut Expéd": int(random.choices([s for s, _ in statuts], [w for _, w in statuts])[0]),
                "cde Bloca": random.choice(["", "", "", "", "", "", "", "", "", "BL1"]),
                "Article": code_art, "Description": art["Libellé Article"], "Qte": qte,
                "Prix Total": round(qte * random.uniform(400, 3000), 2),
            })
    return lignes, articles


# ====================================================================== Excel
def ecrire_table(ws, nom, entetes, lignes, largeurs, saisie_cols=()):
    ws.append(entetes)
    for l in lignes:
        ws.append(list(l))
    t = Table(displayName=nom, ref=f"A1:{get_column_letter(len(entetes))}{len(lignes) + 1}")
    t.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    ws.add_table(t)
    for i, w in enumerate(largeurs, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    for col in saisie_cols:
        for r in range(2, len(lignes) + 2):
            ws.cell(r, col).fill = SAISIE
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(vertical="top")
    ws.freeze_panes = "A2"


def ecrire_feuille_donnees(chemin: Path, nom_feuille: str, lignes: list[dict]) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = nom_feuille
    entetes = list(lignes[0])
    ws.append(entetes)
    for l in lignes:
        ws.append([l[h] for h in entetes])
    for i, h in enumerate(entetes, 1):
        ws.cell(1, i).font = Font(bold=True, color="FFFFFF")
        ws.cell(1, i).fill = ENTETE
        ws.column_dimensions[get_column_letter(i)].width = max(12, len(h) + 2)
        if h.lower().startswith("date"):
            for r in range(2, len(lignes) + 2):
                ws.cell(r, i).number_format = "dd/mm/yyyy"
    ws.freeze_panes = "A2"
    chemin.parent.mkdir(parents=True, exist_ok=True)
    wb.save(chemin)


def main() -> None:
    wb = Workbook()
    lisez = wb.active
    lisez.title = "Lisez-moi"
    for t, gras in [
        ("Paramètres du rapport « Carnet de commandes – Pilotage »", True),
        ("", False),
        ("Dans Power BI : Accueil › Transformer les données › Modifier les paramètres. 3 chemins à renseigner (sans guillemets) :", False),
        ("   CheminParametres = ce classeur · CheminDonnees = votre export du carnet · CheminReferentiel = le classeur contenant la feuille « PMC CA 2026 ».", False),
        ("", False),
        ("Feuilles à adapter (cellules jaunes) :", True),
        ("1. Parametres_Colonnes : nom EXACT de chaque colonne dans votre export (déjà rempli avec vos noms). Vide = colonne facultative absente.", False),
        ("2. Reseaux : chaque réseau de l'export et son DAS (REVENTE / RETAIL). Ajoutez ici tout nouveau réseau.", False),
        ("2 bis. Lignes_Produit : pour chaque périmètre (PMC, REVENTE, CLASSIQUE, MODERNE, BTOB, RETAIL), les lignes produit à afficher, dans l'ordre :", False),
        ("   Libelle = texte affiché · Colonne_Source = colonne de PMC CA 2026 (Categorie / FAMILLE_EXT / SS_FAMILLE_EXT…) · Valeur = valeur exacte dans cette colonne.", False),
        ("   Perimetre = nom d'une colonne de la feuille Colonnes_Cartes (PMC = tout le pôle ; REVENTE, RETAIL ; CLASSIQUE, MODERNE, BTOB). Le niveau (catégorie › famille › sous-famille) gère le retrait.", False),
        ("3. Statuts : codes du « Statut Expéd », libellé, affiché (Oui) ou regroupé dans « Autres statuts » (Non), couleur.", False),
        ("4. Colonnes_Cartes : les 6 colonnes de cartes (Pôle, DAS, réseaux).", False),
        ("5. Parametres_Generaux : bandeau, logos, seuils, colonnes du référentiel articles.", False),
        ("", False),
        ("Règles de calcul (date de référence = date du jour de l'actualisation) :", True),
        ("   Échus = date d'origine < aujourd'hui · Livrable = échus + date d'origine dans le mois en cours · M+1 = date d'origine le mois suivant.", False),
        ("   Carnet total = échus + mois M + mois M+1. Les lignes au-delà de M+1 ou sans date sont listées dans la page Contrôle.", False),
        ("", False),
        ("Ne renommez pas les tableaux (T_Parametres, T_Colonnes, T_Reseaux, T_Lignes_Produit, T_Statuts, T_Segments).", False),
    ]:
        lisez.append([t])
        if gras:
            lisez.cell(lisez.max_row, 1).font = Font(bold=True, size=12, color=MARINE)
    lisez.column_dimensions["A"].width = 160

    ws = wb.create_sheet("Parametres_Colonnes")
    ecrire_table(ws, "T_Colonnes", ["Champ_Modele", "Colonne_Source", "Type", "Obligatoire", "Description"],
                 COLONNES, [26, 28, 10, 12, 90], saisie_cols=(2,))
    dv = DataValidation(type="list", formula1='"Texte,Date,Nombre"')
    ws.add_data_validation(dv)
    dv.add(f"C2:C{len(COLONNES) + 1}")

    ws = wb.create_sheet("Reseaux")
    ecrire_table(ws, "T_Reseaux", ["Reseau", "DAS"], RESEAUX, [32, 14], saisie_cols=(1, 2))
    dv3 = DataValidation(type="list", formula1='"REVENTE,RETAIL"')
    ws.add_data_validation(dv3)
    dv3.add("B2:B200")

    ws = wb.create_sheet("Lignes_Produit")
    ecrire_table(ws, "T_Lignes_Produit", ["Perimetre", "Ordre", "Libelle", "Colonne_Source", "Valeur"],
                 [(per, i, lib, colsrc, lib) for per, lignes in LIGNES_PRODUIT for i, (lib, colsrc) in enumerate(lignes, 1)],
                 [14, 8, 28, 18, 28], saisie_cols=(1, 2, 3, 4, 5))
    dv5 = DataValidation(type="list", formula1='"Categorie,FAMILLE_EXT,SS_FAMILLE_EXT,UNIVERS,MARQUE_REGROUPEMENT"')
    ws.add_data_validation(dv5)
    dv5.add("D2:D500")

    ws = wb.create_sheet("Styles")
    ecrire_table(ws, "T_Styles", ["Style", "Libelle"] + STYLE_COLONNES, STYLES, [8, 16] + [12] * len(STYLE_COLONNES), saisie_cols=tuple(range(2, 3 + len(STYLE_COLONNES))))

    ws = wb.create_sheet("Statuts")
    ecrire_table(ws, "T_Statuts", ["Code", "Libelle", "Afficher", "Ordre", "Couleur"], STATUTS, [10, 22, 10, 8, 12], saisie_cols=(1, 2, 3, 5))
    for r in range(2, len(STATUTS) + 2):
        ws.cell(r, 1).number_format = "@"

    ws = wb.create_sheet("Colonnes_Cartes")
    ecrire_table(ws, "T_Segments", ["Ordre", "Libelle", "Niveau", "Valeur", "Couleur", "Alias"], SEGMENTS, [8, 26, 10, 28, 12, 12], saisie_cols=(2, 3, 4, 5, 6))
    dv2 = DataValidation(type="list", formula1='"Pôle,DAS,Réseau"')
    ws.add_data_validation(dv2)
    dv2.add(f"C2:C{len(SEGMENTS) + 1}")

    ws = wb.create_sheet("Parametres_Generaux")
    ecrire_table(ws, "T_Parametres", ["Parametre", "Valeur", "Description"], PARAMETRES, [28, 50, 100], saisie_cols=(2,))
    for r in range(2, len(PARAMETRES) + 2):
        if ws.cell(r, 1).value.startswith("Seuil_Echu"):
            ws.cell(r, 2).number_format = "0.0%"
        if ws.cell(r, 1).value == "Code_Statut_Bloque":
            ws.cell(r, 2).number_format = "@"

    SORTIE.parent.mkdir(exist_ok=True)
    wb.save(SORTIE)

    lignes, articles = generer_demo()
    ecrire_feuille_donnees(DEMO / "Export_Carnet.xlsx", "Export", lignes)
    ecrire_feuille_donnees(DEMO / "PMC_CA_2026.xlsx", "Sheet1", articles)
    print(f"{SORTIE.relative_to(RACINE)} ; démo : {len(lignes)} lignes d'export, {len(articles)} articles")


if __name__ == "__main__":
    main()
