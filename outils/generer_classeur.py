"""Génère modele/Carnet_Modele.xlsx (paramètres + données fictives) et docs/valeurs_attendues.md.

Usage : python3 outils/generer_classeur.py
Données 100 % fictives (graine fixe 804), calibrées sur la maquette de référence
docs/reference_dashboard.html (pôle PMC ≈ 48 M€, ≈ 13 % d'échu).
"""
from __future__ import annotations

import random
from collections import defaultdict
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
ATTENDU = RACINE / "docs" / "valeurs_attendues.md"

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


# ====================================================================== paramètres
PARAMETRES = [
    ("Titre_Page", "Carnet de commandes – Pilotage", "Titre affiché dans le bandeau"),
    ("Pole", "PMC", "Nom du pôle (bandeau et 1re colonne de cartes : « Pôle PMC »)"),
    ("Direction", "[Direction]", "Nom de la direction (bandeau)"),
    ("Plateforme", "[Plateforme]", "Nom de la plateforme (bandeau)"),
    ("Societe_1_Code", "SM", "Code court de la société 1 (gauche)"),
    ("Societe_1_Nom", "[Nom société 1]", "Nom complet de la société 1"),
    ("Societe_1_Logo", logo_svg("SM", "#1E5AA8"), "Lien web (https://…) ou data URI de l'image du logo 1"),
    ("Societe_2_Code", "RB", "Code court de la société 2 (droite)"),
    ("Societe_2_Nom", "[Nom société 2]", "Nom complet de la société 2"),
    ("Societe_2_Logo", logo_svg("RB", "#0F766E"), "Lien web (https://…) ou data URI de l'image du logo 2"),
    ("Date_Reference", None, "Laisser vide : date d'extraction du fichier (ou date du jour si absente)"),
    ("Jours_Livrable_Court", 3, "Horizon du « Livrable 3 jours » (jours calendaires, échus inclus)"),
    ("Seuil_Echu_Vert", 0.125, "Pastille % échu verte si < seuil"),
    ("Seuil_Echu_Orange", 0.135, "Pastille % échu orange si < seuil ; rouge au-delà"),
    ("Seuil_Retard_Vert", 3, "Retard moyen des échus : vert si ≤ (jours)"),
    ("Seuil_Retard_Orange", 7, "Retard moyen des échus : orange si ≤ (jours) ; rouge au-delà"),
    ("Seuil_Age_Vert", 7, "Âge moyen du carnet : vert si ≤ (jours)"),
    ("Seuil_Age_Orange", 14, "Âge moyen du carnet : orange si ≤ (jours) ; rouge au-delà"),
    ("Code_Statut_Bloque", "20", "Code du statut d'expédition « bloqué »"),
    ("Nb_Magasins_Principaux", 3, "Magasins usine détaillés dans les matrices (les autres → « Autres »)"),
    ("Nb_Familles_Principales", 4, "Familles détaillées en colonnes (les autres → « Autres familles »)"),
    ("Nb_Categories_Principales", 6, "Catégories détaillées (les autres → « Autres catégories »)"),
    ("Feuille_Donnees", "Carnet", "Nom de la feuille contenant les données (fichier Excel)"),
    ("Separateur_CSV", ";", "Séparateur si le fichier de données est un CSV"),
]

# Champ du modèle -> (en-tête de l'export fictif, type, obligatoire, description)
COLONNES = [
    ("Date_Extraction", "Date extraction", "Date", "Non", "Date de l'export ; empiler les exports donne l'historique (vs M-1, tendances)"),
    ("DAS", "DAS", "Texte", "Oui", "Distribution revente / BU Retail (le pôle = somme des DAS)"),
    ("Reseau", "Réseau", "Texte", "Non", "Classique / Moderne / BtoB (Artisans & ind.) – sous-niveau de Distribution revente"),
    ("Societe", "Société", "Texte", "Non", "Société émettrice (SM / RB)"),
    ("N_Commande", "N° commande", "Texte", "Oui", "Numéro de commande"),
    ("N_Ligne", "N° ligne", "Texte", "Non", "Numéro de ligne de commande"),
    ("Date_Commande", "Date commande", "Date", "Non", "Date de saisie de la commande (âge du carnet)"),
    ("Date_Livraison_Origine", "Date livraison origine", "Date", "Oui", "Date de livraison d'origine : base du calcul échu / livrable"),
    ("Code_Client", "Code client", "Texte", "Non", "Code du client"),
    ("Nom_Client", "Client", "Texte", "Non", "Raison sociale du client"),
    ("Type_Client", "Type client", "Texte", "Non", "Typologie client (Diamant, Gold, …)"),
    ("Commercial", "Commercial", "Texte", "Non", "Commercial / ADV responsable"),
    ("Magasin_Usine", "Magasin usine", "Texte", "Non", "Magasin usine d'expédition (M011, …)"),
    ("Famille_Produit", "Famille produit", "Texte", "Non", "Famille de produit"),
    ("Categorie", "Catégorie", "Texte", "Non", "Catégorie de produit"),
    ("Code_Statut", "Statut expédition", "Texte", "Non", "Code statut d'expédition (30, 25, 24, 20…) – voir feuille Statuts"),
    ("Code_Article", "Article", "Texte", "Non", "Code article"),
    ("Designation_Article", "Désignation", "Texte", "Non", "Libellé article"),
    ("Quantite", "Qté restante", "Nombre", "Non", "Quantité restant à livrer"),
    ("Montant_HT", "Montant HT restant", "Nombre", "Oui", "Montant HT restant à livrer (€)"),
]

STATUTS = [  # Code, Libelle, Afficher, Ordre, Couleur
    ("30", "Confirmé", "Oui", 1, "#1E5AA8"),
    ("25", "Approuvé", "Oui", 2, "#0F766E"),
    ("24", "Prod dispo", "Oui", 3, "#15803D"),
    ("20", "Bloqué", "Oui", 4, "#B91C1C"),
    ("10", "Saisi", "Non", 10, "#94A3B8"),
    ("15", "Attente appro", "Non", 11, "#94A3B8"),
    ("40", "Expédié partiel", "Non", 12, "#94A3B8"),
]

SEGMENTS = [  # Ordre, Libelle affiché, Niveau (Pôle / DAS / Réseau), Valeur dans les données, Couleur d'en-tête
    (1, "Pôle PMC", "Pôle", None, "#0F766E"),
    (2, "Distribution revente", "DAS", "Distribution revente", "#1E5AA8"),
    (3, "BU Retail", "DAS", "BU Retail", "#1E5AA8"),
    (4, "Classique", "Réseau", "Classique", "#1E5AA8"),
    (5, "Moderne", "Réseau", "Moderne", "#1E5AA8"),
    (6, "BtoB (Artisans & ind.)", "Réseau", "BtoB (Artisans & ind.)", "#1E5AA8"),
]

# ====================================================================== données fictives
SNAPSHOTS = [date(2026, 10, 1) + timedelta(weeks=i) for i in range(9)]  # 01/10 → 26/11
STRUCTURE = [("Distribution revente", "Classique", 0.36), ("Distribution revente", "Moderne", 0.245),
             ("Distribution revente", "BtoB (Artisans & ind.)", 0.175), ("BU Retail", None, 0.22)]
TYPES_CLIENT = [("Diamant", 26), ("Gold", 22), ("Particulier", 18), ("Richbond", 14), ("Select", 10), ("Silver", 7), ("VIP", 3)]
MAGASINS = [("M011", 36), ("M021", 31), ("M031", 21), ("M041", 7), ("M051", 5)]
FAMILLES = [(f"Famille {i}", w) for i, w in enumerate([35, 27, 18, 11, 5, 3, 1], 1)]
CATEGORIES = [(f"Catégorie {i}", w) for i, w in enumerate([29, 21, 15, 11, 9, 7, 4, 3, 1], 1)]
POIDS_STATUT = [("30", 26), ("25", 14), ("24", 11), ("20", 6), ("10", 22), ("15", 14), ("40", 7)]


def tirage(liste):
    return random.choices([x[0] for x in liste], [x[-1] for x in liste])[0]


def generer_lignes() -> list[dict]:
    debut = SNAPSHOTS[0] - timedelta(days=75)
    fin = SNAPSHOTS[-1]
    commandes = []
    n_cde = 0
    jour = debut
    while jour <= fin:
        # croissance légère du flux de commandes
        volume = int(26 + 8 * (jour - debut).days / (fin - debut).days)
        for _ in range(volume):
            n_cde += 1
            das, reseau, _w = random.choices(STRUCTURE, [s[2] for s in STRUCTURE])[0]
            client = random.randint(1, 260)
            for ligne in range(1, random.randint(1, 3) + 1):
                origine = jour + timedelta(days=random.choice([3, 5, 7, 7, 10, 14, 14, 21, 28, 35]))
                # retard réel décroissant dans le temps (l'échu baisse sur la période)
                pression = 1.25 - 0.5 * (jour - debut).days / (fin - debut).days
                retard = random.choices([-2, 0, 1, 2, 4, 6, 9, 14, 25], [8, 30, 14, 12, 10, 8, 6 * pression, 4 * pression, 2 * pression])[0]
                qte = random.randint(1, 40)
                commandes.append({
                    "DAS": das, "Réseau": reseau, "Société": random.choice(["SM", "RB"]),
                    "N° commande": f"CDE{n_cde:07d}", "N° ligne": str(ligne),
                    "Date commande": jour, "Date livraison origine": origine,
                    "Code client": f"C{client:05d}", "Client": f"Client {client:03d}",
                    "Type client": tirage(TYPES_CLIENT), "Commercial": f"Commercial {random.randint(1, 8)}",
                    "Magasin usine": tirage(MAGASINS), "Famille produit": tirage(FAMILLES),
                    "Catégorie": tirage(CATEGORIES), "Statut expédition": tirage(POIDS_STATUT),
                    "Article": f"ART{random.randint(1000, 9999)}", "Désignation": f"Article {random.randint(1000, 9999)}",
                    "Qté restante": qte, "Montant HT restant": qte * random.uniform(150, 1400),
                    "_reelle": origine + timedelta(days=retard),
                })
        jour += timedelta(days=1)
    lignes = []
    for snap in SNAPSHOTS:
        for c in commandes:
            if c["Date commande"] <= snap < c["_reelle"]:
                l = {k: v for k, v in c.items() if k != "_reelle"}
                l["Date extraction"] = snap
                lignes.append(l)
    # calibrage : ≈ 48,2 M€ sur la dernière extraction
    total = sum(l["Montant HT restant"] for l in lignes if l["Date extraction"] == SNAPSHOTS[-1])
    f = 48.2e6 / total
    for l in lignes:
        l["Montant HT restant"] = round(l["Montant HT restant"] * f, 2)
    return lignes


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


def main() -> None:
    wb = Workbook()
    lisez = wb.active
    lisez.title = "Lisez-moi"
    for t, gras in [
        ("Classeur de paramètres – « Carnet de commandes – Pilotage » (Power BI)", True),
        ("", False),
        ("1. Parametres_Generaux : bandeau (pôle, direction, plateforme, sociétés SM / RB, logos), seuils de couleur, horizon livrable, nombre de magasins / familles / catégories détaillés.", False),
        ("2. Parametres_Colonnes : pour chaque champ du modèle, saisissez dans « Colonne_Source » le nom EXACT de la colonne de votre export.", False),
        ("   Champ facultatif absent de votre fichier : laissez vide (il sera créé vide). Champ obligatoire vide ou introuvable : l'actualisation s'arrête avec un message clair.", False),
        ("3. Statuts : codes de statut d'expédition, libellé, affichage dans le visuel (Oui) ou regroupement dans « Autres statuts » (Non), couleur.", False),
        ("4. Colonnes_Cartes : les 6 colonnes de cartes (libellé affiché, niveau Pôle / DAS / Réseau, valeur correspondante dans vos données, couleur d'en-tête).", False),
        ("5. Carnet : données FICTIVES (9 extractions hebdomadaires du 01/10 au 26/11/2026). À remplacer par votre export.", False),
        ("", False),
        ("Cellules jaunes = à saisir. Ne renommez pas les tableaux (T_Parametres, T_Colonnes, T_Statuts, T_Segments).", False),
    ]:
        lisez.append([t])
        if gras:
            lisez.cell(lisez.max_row, 1).font = Font(bold=True, size=14, color=MARINE)
    lisez.column_dimensions["A"].width = 160

    ws = wb.create_sheet("Parametres_Generaux")
    ecrire_table(ws, "T_Parametres", ["Parametre", "Valeur", "Description"], PARAMETRES, [28, 50, 90], saisie_cols=(2,))
    for r in range(2, len(PARAMETRES) + 2):
        if ws.cell(r, 1).value.startswith("Seuil_Echu"):
            ws.cell(r, 2).number_format = "0.0%"
        if ws.cell(r, 1).value == "Code_Statut_Bloque":
            ws.cell(r, 2).number_format = "@"

    ws = wb.create_sheet("Parametres_Colonnes")
    ecrire_table(ws, "T_Colonnes", ["Champ_Modele", "Colonne_Source", "Type", "Obligatoire", "Description"],
                 COLONNES, [26, 28, 10, 12, 90], saisie_cols=(2,))
    dv = DataValidation(type="list", formula1='"Texte,Date,Nombre"')
    ws.add_data_validation(dv)
    dv.add(f"C2:C{len(COLONNES) + 1}")

    ws = wb.create_sheet("Statuts")
    ecrire_table(ws, "T_Statuts", ["Code", "Libelle", "Afficher", "Ordre", "Couleur"], STATUTS, [10, 22, 10, 8, 12], saisie_cols=(2, 3, 5))
    for r in range(2, len(STATUTS) + 2):
        ws.cell(r, 1).number_format = "@"

    ws = wb.create_sheet("Colonnes_Cartes")
    ecrire_table(ws, "T_Segments", ["Ordre", "Libelle", "Niveau", "Valeur", "Couleur"], SEGMENTS, [8, 26, 10, 26, 12], saisie_cols=(2, 3, 4, 5))
    dv2 = DataValidation(type="list", formula1='"Pôle,DAS,Réseau"')
    ws.add_data_validation(dv2)
    dv2.add(f"C2:C{len(SEGMENTS) + 1}")

    lignes = generer_lignes()
    ws = wb.create_sheet("Carnet")
    entetes = [c[1] for c in COLONNES]
    ws.append(entetes)
    for l in lignes:
        ws.append([l[h] for h in entetes])
    for i, h in enumerate(entetes, 1):
        ws.cell(1, i).font = Font(bold=True, color="FFFFFF")
        ws.cell(1, i).fill = ENTETE
        ws.column_dimensions[get_column_letter(i)].width = max(12, len(h) + 2)
        if h.startswith("Date"):
            for r in range(2, len(lignes) + 2):
                ws.cell(r, i).number_format = "dd/mm/yyyy"
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    SORTIE.parent.mkdir(exist_ok=True)
    wb.save(SORTIE)
    print(f"{SORTIE.relative_to(RACINE)} : {len(lignes)} lignes, {len(SNAPSHOTS)} extractions")
    ecrire_attendu(lignes)


# ====================================================================== valeurs attendues (recette)
def ecrire_attendu(lignes: list[dict]) -> None:
    p = dict((k, v) for k, v, _ in PARAMETRES)
    jours = p["Jours_Livrable_Court"]

    def fin_mois(d):
        return (date(d.year + (d.month == 12), d.month % 12 + 1, 1) - timedelta(days=1))

    def kpi(ls, snap):
        tot = sum(l["Montant HT restant"] for l in ls)
        echu = [l for l in ls if l["Date livraison origine"] < snap]
        e = sum(l["Montant HT restant"] for l in echu)
        return {
            "total": tot,
            "livrable": sum(l["Montant HT restant"] for l in ls if l["Date livraison origine"] <= fin_mois(snap)),
            "court": sum(l["Montant HT restant"] for l in ls if (l["Date livraison origine"] - snap).days <= jours),
            "echu": e,
            "pct": e / tot if tot else 0,
            "retard": sum(l["Montant HT restant"] * (snap - l["Date livraison origine"]).days for l in echu) / e if e else 0,
            "age": sum(l["Montant HT restant"] * (snap - l["Date commande"]).days for l in ls) / tot if tot else 0,
            "nb": len({l["N° commande"] for l in ls}),
            "nb_echu": len({l["N° commande"] for l in echu}),
            "bloque": sum(l["Montant HT restant"] for l in ls if l["Statut expédition"] == p["Code_Statut_Bloque"]),
        }

    snap = SNAPSHOTS[-1]
    m1 = max(s for s in SNAPSHOTS if s <= date(snap.year, snap.month, 1) - timedelta(days=1))
    par_snap = defaultdict(list)
    for l in lignes:
        par_snap[l["Date extraction"]].append(l)
    cols = [("Pôle PMC", lambda l: True), ("Distribution revente", lambda l: l["DAS"] == "Distribution revente"),
            ("BU Retail", lambda l: l["DAS"] == "BU Retail"), ("Classique", lambda l: l["Réseau"] == "Classique"),
            ("Moderne", lambda l: l["Réseau"] == "Moderne"), ("BtoB (Artisans & ind.)", lambda l: l["Réseau"] == "BtoB (Artisans & ind.)")]

    def M(v):
        return f"{v / 1e6:.1f}".replace(".", ",") + " M"

    def fr(v, n=1):
        return f"{v:.{n}f}".replace(".", ",")

    def var(a, b):
        return f"{(a - b) / b * 100:+.0f} %" if b else "–"

    out = [
        "# Valeurs attendues après actualisation (données fictives)",
        "",
        f"Générées par `outils/generer_classeur.py`. Extraction retenue : **{snap:%d/%m/%Y}** ; référence M-1 : **{m1:%d/%m/%Y}** "
        "(dernière extraction du mois précédent). Servent de recette : après l'actualisation dans Power BI, les cartes doivent afficher ces chiffres.",
        "",
        "| Colonne | Carnet total | vs M-1 | Livrable (échus + mois) | vs M-1 | Livrable 3 j | vs M-1 | Échus | % échu | vs M-1 |",
        "|---|---|---|---|---|---|---|---|---|---|",
    ]
    for nom, f in cols:
        a = kpi([l for l in par_snap[snap] if f(l)], snap)
        b = kpi([l for l in par_snap[m1] if f(l)], m1)
        out.append(f"| {nom} | {M(a['total'])} | {var(a['total'], b['total'])} | {M(a['livrable'])} | {var(a['livrable'], b['livrable'])} | "
                   f"{M(a['court'])} | {var(a['court'], b['court'])} | {M(a['echu'])} | {fr(a['pct'] * 100)} % | {var(a['echu'], b['echu'])} |")
    a = kpi(par_snap[snap], snap)
    out += [
        "",
        "| Indicateur pôle | Valeur |",
        "|---|---|",
        f"| Taux d'échu | {fr(a['pct'] * 100)} % |",
        f"| Retard moyen des échus (pondéré) | {fr(a['retard'])} j |",
        f"| Âge moyen du carnet (pondéré) | {fr(a['age'])} j |",
        f"| Commandes en carnet | {a['nb']} (dont échues : {a['nb_echu']}, {fr(a['nb_echu'] / a['nb'] * 100)} %) |",
        f"| Carnet bloqué (statut {p['Code_Statut_Bloque']}) | {M(a['bloque'])} |",
        f"| Part livrable 3 jours | {fr(a['court'] / a['total'] * 100)} % |",
        "",
        "| Extraction | Carnet total pôle | Échus pôle |",
        "|---|---|---|",
    ]
    for s in SNAPSHOTS:
        k = kpi(par_snap[s], s)
        out.append(f"| {s:%d/%m/%Y} | {M(k['total'])} | {M(k['echu'])} |")
    ATTENDU.write_text("\n".join(out) + "\n", encoding="utf-8")
    print(f"{ATTENDU.relative_to(RACINE)}")


if __name__ == "__main__":
    main()
