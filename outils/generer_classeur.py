"""Génère modele/Carnet_Modele.xlsx : paramètres + données fictives de carnet.

Usage : python outils/generer_classeur.py
Les données sont 100 % fictives (graine fixe) et servent uniquement à tester le modèle.
"""
from __future__ import annotations

import json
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
STATS = RACINE / "docs" / "stats_maquette.json"

random.seed(804)

BLEU = "1F3A5F"
ENTETE = PatternFill("solid", fgColor=BLEU)
SAISIE = PatternFill("solid", fgColor="FFF4CC")


def logo_svg(texte: str, couleur: str) -> str:
    svg = (
        "<svg xmlns='http://www.w3.org/2000/svg' width='240' height='80' viewBox='0 0 240 80'>"
        f"<rect x='2' y='2' width='236' height='76' rx='14' fill='{couleur}'/>"
        "<text x='120' y='50' font-family='Segoe UI,Arial' font-size='26' font-weight='700' "
        f"fill='white' text-anchor='middle'>{texte}</text></svg>"
    )
    return "data:image/svg+xml;utf8," + quote(svg, safe="/:=' ,.")


# ---------------------------------------------------------------- paramètres
PARAMETRES = [
    ("Titre_Page", "Suivi du carnet de commandes", "Titre affiché en haut de la page"),
    ("Pole", "Pôle Industrie", "Nom du pôle (en-tête)"),
    ("Direction", "Direction Commerciale & Supply", "Nom de la direction (en-tête)"),
    ("Plateforme", "Plateforme Nord", "Nom de la plateforme (en-tête)"),
    ("Societe_1_Nom", "Société A", "Nom de la société 1 (gauche)"),
    ("Societe_1_Logo", logo_svg("SOCIÉTÉ A", "#1F3A5F"), "Lien web (https://...) ou data URI de l'image du logo 1"),
    ("Societe_2_Nom", "Société B", "Nom de la société 2 (droite)"),
    ("Societe_2_Logo", logo_svg("SOCIÉTÉ B", "#0F766E"), "Lien web (https://...) ou data URI de l'image du logo 2"),
    ("Date_Reference", None, "Laisser vide : date d'extraction du fichier (ou date du jour si absente)"),
    ("Jours_Livrable_Court", 3, "Horizon du carnet livrable court terme (jours calendaires)"),
    ("Seuil_Echu_Vert", 0.05, "% échu ≤ ce seuil : vert"),
    ("Seuil_Echu_Orange", 0.15, "% échu ≤ ce seuil : orange ; au-delà : rouge"),
    ("Libelle_Revente", "Revente", "Valeur de Type_Flux identifiant la revente"),
    ("Libelle_Statut_Bloque", "Bloqué", "Valeur de Statut_Expedition identifiant une ligne bloquée"),
    ("Feuille_Donnees", "Carnet", "Nom de la feuille contenant les données (fichier Excel)"),
    ("Separateur_CSV", ";", "Séparateur si le fichier de données est un CSV"),
]

# Champ du modèle -> (colonne dans l'export fictif, type, obligatoire, description)
COLONNES = [
    ("Date_Extraction", "Date extraction", "Date", "Non", "Date de l'export ; permet l'historique et la courbe d'évolution"),
    ("Perimetre", "Activité", "Texte", "Oui", "DAS1, DAS2, RESEAU1, RESEAU2, RESEAU3 (voir feuille Perimetres)"),
    ("Societe", "Société", "Texte", "Oui", "Société émettrice de la commande"),
    ("N_Commande", "N° commande", "Texte", "Oui", "Numéro de commande"),
    ("N_Ligne", "N° ligne", "Texte", "Non", "Numéro de ligne de commande"),
    ("Date_Commande", "Date commande", "Date", "Non", "Date de saisie de la commande (ancienneté)"),
    ("Date_Livraison_Prevue", "Date livraison prévue", "Date", "Oui", "Date de livraison prévue / confirmée (date live)"),
    ("Code_Client", "Code client", "Texte", "Non", "Code du client"),
    ("Nom_Client", "Client", "Texte", "Non", "Raison sociale du client"),
    ("Type_Client", "Type client", "Texte", "Non", "Typologie client (ventilation RESEAU1)"),
    ("Commercial", "Commercial", "Texte", "Non", "Commercial / ADV responsable"),
    ("Zone", "Zone", "Texte", "Non", "Zone géographique (ventilation DAS1)"),
    ("Reseau", "Réseau", "Texte", "Non", "Réseau de vente (ventilation DAS2)"),
    ("Magasin_Usine", "Magasin usine", "Texte", "Non", "Magasin / usine d'expédition"),
    ("Famille_Produit", "Famille produit", "Texte", "Non", "Famille de produit"),
    ("Categorie", "Catégorie", "Texte", "Non", "Catégorie de produit"),
    ("Type_Flux", "Type flux", "Texte", "Non", "Fabrication / Revente"),
    ("Statut_Expedition", "Statut expédition", "Texte", "Non", "Statut logistique de la ligne"),
    ("Code_Article", "Article", "Texte", "Non", "Code article"),
    ("Designation_Article", "Désignation", "Texte", "Non", "Libellé article"),
    ("Quantite", "Qté restante", "Nombre", "Non", "Quantité restant à livrer"),
    ("Montant_HT", "Montant HT restant", "Nombre", "Oui", "Montant HT restant à livrer (€)"),
]

PERIMETRES = [
    ("DAS1", "DAS 1", 1, "#1F3A5F"),
    ("DAS2", "DAS 2", 2, "#2563EB"),
    ("RESEAU1", "Réseau 1", 3, "#0F766E"),
    ("RESEAU2", "Réseau 2", 4, "#7C3AED"),
    ("RESEAU3", "Réseau 3", 5, "#B45309"),
]

# ---------------------------------------------------------------- données fictives
SNAPSHOTS = [date(2026, 11, 5), date(2026, 11, 12), date(2026, 11, 19), date(2026, 11, 26)]
SOCIETES = ["Société A", "Société B"]
TYPES_CLIENT = ["Grand compte", "Distributeur", "Installateur", "Collectivité", "Particulier"]
ZONES = ["Nord", "Sud", "Est", "Ouest", "Île-de-France", "Export"]
RESEAUX = ["Négoce", "GSB", "Direct", "E-commerce"]
MAGASINS = {"Usine Lille": ["Profilés", "Accessoires"], "Usine Lyon": ["Menuiserie", "Vitrage"],
            "Magasin Rouen": ["Quincaillerie", "Accessoires"], "Usine Nantes": ["Profilés", "Menuiserie"]}
CATEGORIES = ["Standard", "Sur mesure", "Premium", "Pièces détachées", "Services"]
STATUTS = ["À préparer", "En préparation", "Prêt à expédier", "Bloqué", "Attente transport"]
COMMERCIAUX = ["Commercial 1", "Commercial 2", "Commercial 3", "Commercial 4", "Commercial 5"]
POIDS_PERIM = [0.34, 0.18, 0.22, 0.14, 0.12]


def generer_lignes() -> list[dict]:
    debut = date(2026, 7, 1)
    commandes = []
    for n in range(1, 1601):
        perim = random.choices([p[0] for p in PERIMETRES], POIDS_PERIM)[0]
        d_cde = debut + timedelta(days=random.randint(0, (SNAPSHOTS[-1] - debut).days))
        client = random.randint(1, 140)
        for ligne in range(1, random.randint(1, 4) + 1):
            magasin = random.choice(list(MAGASINS))
            prevue = d_cde + timedelta(days=random.randint(7, 120))
            if random.random() < 0.03:
                prevue = None
            reelle = (prevue or d_cde + timedelta(days=60)) + timedelta(days=random.choice([-5, -2, 0, 0, 1, 3, 8, 15, 30, 60]))
            qte = random.randint(1, 60)
            commandes.append({
                "Activité": perim,
                "Société": random.choice(SOCIETES),
                "N° commande": f"CDE{n:06d}",
                "N° ligne": str(ligne),
                "Date commande": d_cde,
                "Date livraison prévue": prevue,
                "Code client": f"C{client:04d}",
                "Client": f"Client {client:03d}",
                "Type client": random.choice(TYPES_CLIENT),
                "Commercial": random.choice(COMMERCIAUX),
                "Zone": random.choice(ZONES),
                "Réseau": random.choice(RESEAUX),
                "Magasin usine": magasin,
                "Famille produit": random.choice(MAGASINS[magasin]),
                "Catégorie": random.choice(CATEGORIES),
                "Type flux": "Revente" if random.random() < 0.25 else "Fabrication",
                "Statut expédition": random.choices(STATUTS, [0.35, 0.2, 0.2, 0.1, 0.15])[0],
                "Article": f"ART{random.randint(100, 999)}",
                "Désignation": f"Article {random.randint(100, 999)}",
                "Qté restante": qte,
                "Montant HT restant": round(qte * random.uniform(40, 900), 2),
                "_reelle": reelle,
            })
    lignes = []
    for snap in SNAPSHOTS:
        for c in commandes:
            if c["Date commande"] <= snap < c["_reelle"]:
                l = {k: v for k, v in c.items() if k != "_reelle"}
                l["Date extraction"] = snap
                lignes.append(l)
    return lignes


# ---------------------------------------------------------------- écriture Excel
def ecrire_table(ws, nom, entetes, lignes, largeurs, saisie_cols=()):
    ws.append(entetes)
    for l in lignes:
        ws.append(list(l))
    ref = f"A1:{get_column_letter(len(entetes))}{len(lignes) + 1}"
    t = Table(displayName=nom, ref=ref)
    t.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    ws.add_table(t)
    for i, w in enumerate(largeurs, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    for col in saisie_cols:
        for r in range(2, len(lignes) + 2):
            ws.cell(r, col).fill = SAISIE
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(vertical="top", wrap_text=False)
    ws.freeze_panes = "A2"


def main() -> None:
    wb = Workbook()
    lisez = wb.active
    lisez.title = "Lisez-moi"
    texte = [
        ("Classeur de paramètres – Rapport Power BI « Carnet de commandes »", True),
        ("", False),
        ("1. Parametres_Generaux : en-tête (pôle, direction, plateforme, sociétés, logos) et règles (seuils, horizon).", False),
        ("2. Parametres_Colonnes : pour chaque champ du modèle, saisissez dans « Colonne_Source » le nom EXACT de la colonne de votre export.", False),
        ("   Laissez vide un champ facultatif absent de votre fichier : il sera créé vide. Un champ obligatoire vide ou introuvable bloque l'actualisation avec un message clair.", False),
        ("3. Perimetres : codes présents dans la colonne Périmètre de vos données, libellés affichés et ordre.", False),
        ("4. Carnet : données FICTIVES de démonstration (4 extractions hebdomadaires). À remplacer par votre export.", False),
        ("", False),
        ("Cellules jaunes = à saisir. Ne renommez pas les tableaux (T_Parametres, T_Colonnes, T_Perimetres).", False),
    ]
    for t, gras in texte:
        lisez.append([t])
        if gras:
            lisez.cell(lisez.max_row, 1).font = Font(bold=True, size=14, color=BLEU)
    lisez.column_dimensions["A"].width = 150

    ws = wb.create_sheet("Parametres_Generaux")
    ecrire_table(ws, "T_Parametres", ["Parametre", "Valeur", "Description"], PARAMETRES, [26, 60, 80], saisie_cols=(2,))
    for r in range(2, len(PARAMETRES) + 2):
        if ws.cell(r, 1).value.startswith("Seuil"):
            ws.cell(r, 2).number_format = "0%"

    ws = wb.create_sheet("Parametres_Colonnes")
    ecrire_table(ws, "T_Colonnes", ["Champ_Modele", "Colonne_Source", "Type", "Obligatoire", "Description"],
                 [(c[0], c[1], c[2], c[3], c[4]) for c in COLONNES], [24, 28, 10, 12, 80], saisie_cols=(2,))
    dv = DataValidation(type="list", formula1='"Texte,Date,Nombre"', allow_blank=False)
    ws.add_data_validation(dv)
    dv.add(f"C2:C{len(COLONNES) + 1}")

    ws = wb.create_sheet("Perimetres")
    ecrire_table(ws, "T_Perimetres", ["Code", "Libelle", "Ordre", "Couleur"], PERIMETRES, [14, 20, 8, 12], saisie_cols=(2, 4))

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
    ecrire_stats(lignes)


# ---------------------------------------------------------------- stats pour la maquette
def ecrire_stats(lignes: list[dict]) -> None:
    jours = next(p[1] for p in PARAMETRES if p[0] == "Jours_Livrable_Court")

    def kpis(ls, snap):
        fin_mois = date(snap.year, snap.month + 1, 1) - timedelta(days=1) if snap.month < 12 else date(snap.year, 12, 31)
        tot = sum(l["Montant HT restant"] for l in ls)
        dated = [l for l in ls if l["Date livraison prévue"]]
        echu = [l for l in dated if l["Date livraison prévue"] < snap]
        e = sum(l["Montant HT restant"] for l in echu)
        m = sum(l["Montant HT restant"] for l in dated if l["Date livraison prévue"] <= fin_mois)
        c = sum(l["Montant HT restant"] for l in dated if (l["Date livraison prévue"] - snap).days <= jours)
        ret = sum(l["Montant HT restant"] * (snap - l["Date livraison prévue"]).days for l in echu) / e if e else 0
        return {"total": tot, "livrable_m": m, "livrable_court": c, "echu": e, "pct_echu": e / tot if tot else 0,
                "retard_moyen": ret, "nb_cde": len({l["N° commande"] for l in ls})}

    def ventil(ls, snap, cle):
        res = {}
        for l in ls:
            k = l[cle]
            r = res.setdefault(k, [0.0, 0.0])
            r[0] += l["Montant HT restant"]
            if l["Date livraison prévue"] and l["Date livraison prévue"] < snap:
                r[1] += l["Montant HT restant"]
        return sorted(([k, v[0], v[1]] for k, v in res.items()), key=lambda x: -x[1])

    stats = {"snapshots": [], "dernier": {}, "perimetres": {}, "ventilations": {}}
    for s in SNAPSHOTS:
        k = kpis([l for l in lignes if l["Date extraction"] == s], s)
        stats["snapshots"].append({"date": s.isoformat(), "total": k["total"], "echu": k["echu"]})
    snap, prev = SNAPSHOTS[-1], SNAPSHOTS[-2]
    cur = [l for l in lignes if l["Date extraction"] == snap]
    stats["date"] = snap.strftime("%d/%m/%Y")
    stats["nb_lignes"] = len(cur)
    stats["dernier"] = kpis(cur, snap)
    stats["precedent"] = kpis([l for l in lignes if l["Date extraction"] == prev], prev)
    for code, lib, *_ in PERIMETRES:
        stats["perimetres"][lib] = kpis([l for l in cur if l["Activité"] == code], snap)

    def f(code):
        return [l for l in cur if l["Activité"] == code]

    stats["ventilations"] = {
        "type_client_r1": ventil(f("RESEAU1"), snap, "Type client"),
        "magasin_das1": ventil(f("DAS1"), snap, "Magasin usine"),
        "magasin_r1": ventil(f("RESEAU1"), snap, "Magasin usine"),
        "categorie_das1": ventil(f("DAS1"), snap, "Catégorie"),
        "categorie_r2": ventil(f("RESEAU2"), snap, "Catégorie"),
        "categorie_r3": ventil(f("RESEAU3"), snap, "Catégorie"),
        "societe_revente": ventil([l for l in cur if l["Type flux"] == "Revente"], snap, "Société"),
        "zone_das1": ventil(f("DAS1"), snap, "Zone"),
        "reseau_das2": ventil(f("DAS2"), snap, "Réseau"),
        "statut_das1": ventil(f("DAS1"), snap, "Statut expédition"),
    }
    # échéancier par tranche et périmètre
    tranches = ["Échu", "M", "M+1", "M+2", "M+3", "> M+3", "Sans date"]
    ech = {t: {p[1]: 0.0 for p in PERIMETRES} for t in tranches}
    for l in cur:
        d = l["Date livraison prévue"]
        if d is None:
            t = "Sans date"
        elif d < snap:
            t = "Échu"
        else:
            m = (d.year - snap.year) * 12 + d.month - snap.month
            t = ["M", "M+1", "M+2", "M+3"][m] if m <= 3 else "> M+3"
        ech[t][next(p[1] for p in PERIMETRES if p[0] == l["Activité"])] += l["Montant HT restant"]
    stats["echeancier"] = ech
    vieil = {"1-7 j": 0.0, "8-30 j": 0.0, "31-90 j": 0.0, "> 90 j": 0.0}
    for l in cur:
        d = l["Date livraison prévue"]
        if d and d < snap:
            j = (snap - d).days
            vieil["1-7 j" if j <= 7 else "8-30 j" if j <= 30 else "31-90 j" if j <= 90 else "> 90 j"] += l["Montant HT restant"]
    stats["vieillissement"] = vieil
    stats["perimetres_couleurs"] = {p[1]: p[3] for p in PERIMETRES}
    STATS.write_text(json.dumps(stats, ensure_ascii=False, indent=1), encoding="utf-8")


if __name__ == "__main__":
    main()
