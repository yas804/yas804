"""Génère tout l'agent Coworker M à partir de agents/coworker-m/ :

  .claude/agents/coworker-m.md                        agent Claude Code
  agents/coworker-m/classeur/Pilotage_Equipe.xlsx     classeur de suivi VIERGE (à remplir par le superviseur)
  agents/coworker-m/demo/Pilotage_Equipe_demo.xlsx    même classeur avec données FICTIVES
  agents/coworker-m/demo/Export_Appels_demo.xlsx      export standard téléphonique FICTIF
  agents/coworker-m.zip                               compétence à importer dans Claude

Usage : python outils/generer_coworker_m.py
"""
from __future__ import annotations

import random
import shutil
from datetime import date, datetime, time, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

RACINE = Path(__file__).resolve().parent.parent
SRC = RACINE / "agents" / "coworker-m"
MARINE = "13233B"
ENTETE = PatternFill("solid", fgColor=MARINE)
SAISIE = PatternFill("solid", fgColor="FFF4CC")
CALCUL = PatternFill("solid", fgColor="E8EEF7")
ROUGE, ORANGE, VERT = PatternFill("solid", fgColor="FFC7CE"), PatternFill("solid", fgColor="FFEB9C"), PatternFill("solid", fgColor="C6EFCE")
N = 5000  # lignes couvertes par les formules

RESEAUX = ["ARTISANS ET INDUSTRIELS", "CLASSIQUE", "MODERNE", "EXPERT DU SOMMEIL", "HESTIA SOFA",
           "SHOWROOM", "SITE HESTIA", "SITE INTERNET"]
ZONES = ["Zone 1", "Zone 2", "Zone 3", "Zone 4", "Zone 5"]
MOTIFS = [("Suivi de commande / délai", 30), ("Retard de livraison", 16), ("Information produit", 14),
          ("SAV / garantie", 12), ("Montage / installation", 7), ("Facturation", 6), ("Modification de commande", 6),
          ("Réclamation magasin", 5), ("Autre", 4)]
OBJECTIFS = [  # KPI, niveau, sens, objectif, alerte, poids, périodicité, unité
    ("Taux de décroché", "Plateforme", "↑", 0.90, 0.85, 0, "J", "%"),
    ("Niveau de service 20 s", "Plateforme", "↑", 0.80, 0.70, 0, "J", "%"),
    ("Taux d'abandon", "Plateforme", "↓", 0.08, 0.12, 0, "J", "%"),
    ("DMA", "Plateforme", "↓", 30, 60, 0, "J", "s"),
    ("DMT", "Conseiller", "↓", 360, 420, 15, "M", "s"),
    ("Résolution 1er appel", "Conseiller", "↑", 0.75, 0.65, 20, "M", "%"),
    ("Appels / heure", "Conseiller", "↑", 6, 5, 20, "M", "n"),
    ("Taux d'occupation", "Conseiller", "↑", 0.75, 0.65, 0, "M", "%"),
    ("Adhérence planning", "Conseiller", "↑", 0.92, 0.85, 10, "M", "%"),
    ("Note qualité", "Conseiller", "↑", 85, 75, 25, "M", "n"),
    ("Absentéisme", "Conseiller", "↓", 0.04, 0.06, 10, "M", "%"),
    ("Réclamations > 7 j", "Plateforme", "↓", 0, 5, 0, "S", "n"),
]
REGLES = [  # paramètre, valeur, description
    ("Max_Absents_Jour", 0.20, "Part maximale de l'effectif en congé un même jour"),
    ("Seuil_Depassement_Pause_min", 5, "Dépassement de pause signalé au-delà de (minutes)"),
    ("Seuil_Absences_30j", 3, "Nombre d'absences ou retards sur 30 jours déclenchant une alerte"),
    ("Ecart_Equite_Max", 1, "Écart toléré au nombre moyen de permanences"),
]
CONSEILLERS = [("C01", "Salma B.", "Équipe A", 18), ("C02", "Youssef K.", "Équipe A", 18), ("C03", "Imane R.", "Équipe A", 18),
               ("C04", "Hamza E.", "Équipe A", 18), ("C05", "Nadia T.", "Équipe B", 18), ("C06", "Omar L.", "Équipe B", 18),
               ("C07", "Khadija M.", "Équipe B", 18), ("C08", "Mehdi A.", "Équipe B", 18)]

FEUILLES = {  # nom : (colonnes saisies, colonnes calculées {nom: formule avec {r}})
    "Conseillers": (["Matricule", "Nom", "Equipe", "Droit_Conges_Jours", "Actif"], {}),
    "Temps_Logue": (["Date", "Matricule", "Heures_Planifiees", "Heures_Loguees", "Heures_Conformes", "Heures_Occupees"],
                    {"Adherence": "=IF(C{r}>0,E{r}/C{r},\"\")"}),
    "Absences": (["Date", "Matricule", "Type", "Heures", "Justificatif"], {}),
    "Conges": (["Matricule", "Du", "Au", "Statut"], {"Jours": "=IF(AND(B{r}<>\"\",C{r}<>\"\"),NETWORKDAYS.INTL(B{r},C{r},11),\"\")"}),
    "Pauses": (["Date", "Matricule", "Duree_Prevue_min", "Debut", "Fin"],
               {"Duree_Reelle_min": "=IF(AND(D{r}<>\"\",E{r}<>\"\"),ROUND((E{r}-D{r})*1440,0),\"\")",
                "Depassement_min": "=IF(F{r}=\"\",\"\",MAX(0,F{r}-C{r}))"}),
    "Permanence": (["Date", "Type", "Matricule"], {}),
    "Audits": (["Date", "Matricule", "Appel", "Motif", "Note", "Eliminatoire", "Critere_Faible", "Commentaire"],
               {"Note_Retenue": "=IF(E{r}=\"\",\"\",IF(F{r}=\"Oui\",0,E{r}))"}),
}
LISTES = {
    ("Absences", "Type"): "Maladie,Injustifiée,Autorisée,Retard",
    ("Absences", "Justificatif"): "Oui,Non",
    ("Conges", "Statut"): "Demandé,Validé,Refusé",
    ("Permanence", "Type"): "Samedi,Férié,Soir",
    ("Audits", "Eliminatoire"): "Oui,Non",
    ("Conseillers", "Actif"): "Oui,Non",
}


def entete(ws, noms, calcules=()):
    for j, n in enumerate(noms, 1):
        c = ws.cell(1, j, n)
        c.fill, c.font = ENTETE, Font(bold=True, color="FFFFFF")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[get_column_letter(j)].width = max(13, len(n) + 3)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(noms))}1"


def formats(ws, noms):
    for j, n in enumerate(noms, 1):
        f = None
        if n in ("Date", "Du", "Au"):
            f = "dd/mm/yyyy"
        elif n in ("Debut", "Fin"):
            f = "hh:mm"
        elif n == "Adherence":
            f = "0.0%"
        if f:
            for r in range(2, 400):
                ws.cell(r, j).number_format = f


def classeur(chemin: Path, demo: dict | None):
    wb = Workbook()
    ws = wb.active
    ws.title = "Lisez-moi"
    lignes = [
        ("Coworker M — classeur de pilotage de l'équipe (plateforme téléphonique Richbond)", True),
        ("Cellules jaunes = à saisir · cellules bleues = calculées (ne pas modifier).", False),
        ("Objectifs : cibles, seuils d'alerte et poids des scorecards (source unique pour tous les rapports).", False),
        ("Regles : seuils de gestion d'équipe (absents par jour, pauses, absences répétées, équité des permanences).", False),
        ("Conseillers · Temps_Logue · Absences · Conges · Pauses · Permanence · Audits : une ligne par événement.", False),
        ("Calendrier_Conges : effectif en congé par jour et alerte au-delà de Max_Absents_Jour.", False),
        ("Equite : permanences par conseiller et écart à la moyenne. Alertes : synthèse 30 jours glissants par conseiller.", False),
        ("Rapport KPI : python scripts/kpi_plateforme.py --appels <export standard> --suivi Pilotage_Equipe.xlsx [--carnet RUN.xlsx]", False),
    ]
    for i, (t, g) in enumerate(lignes, 1):
        ws.cell(i, 1, t).font = Font(bold=g, size=14 if g else 11, color=MARINE if g else "000000")
    ws.column_dimensions["A"].width = 120

    ws = wb.create_sheet("Objectifs")
    noms = ["KPI", "Niveau", "Sens", "Objectif", "Alerte", "Poids", "Periodicite", "Unite"]
    entete(ws, noms)
    for i, o in enumerate(OBJECTIFS, 2):
        for j, v in enumerate(o, 1):
            c = ws.cell(i, j, v)
            if j in (4, 5, 6):
                c.fill = SAISIE
                c.number_format = "0%" if o[7] == "%" else "0"
    ws.column_dimensions["A"].width = 26
    ws.cell(len(OBJECTIFS) + 3, 1, "Unité s = secondes (360 = 6:00). Poids : total des poids des KPI conseiller = 100.").font = Font(italic=True)

    ws = wb.create_sheet("Regles")
    entete(ws, ["Parametre", "Valeur", "Description"])
    for i, (p, v, d) in enumerate(REGLES, 2):
        ws.cell(i, 1, p)
        c = ws.cell(i, 2, v)
        c.fill = SAISIE
        if isinstance(v, float):
            c.number_format = "0%"
        ws.cell(i, 3, d)
    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["C"].width = 70

    for nom, (saisies, calc) in FEUILLES.items():
        ws = wb.create_sheet(nom)
        toutes = saisies + list(calc)
        entete(ws, toutes)
        lignes = (demo or {}).get(nom, [])
        for i, ligne in enumerate(lignes, 2):
            for j, v in enumerate(ligne, 1):
                ws.cell(i, j, v)
        for r in range(2, max(len(lignes) + 2, 400)):
            for j in range(1, len(saisies) + 1):
                if r < 400:
                    ws.cell(r, j).fill = SAISIE
            for k, (cn, f) in enumerate(calc.items(), len(saisies) + 1):
                c = ws.cell(r, k, f.format(r=r))
                c.fill = CALCUL
        formats(ws, toutes)
        for (feuille, col), valeurs in LISTES.items():
            if feuille == nom:
                j = toutes.index(col) + 1
                dv = DataValidation(type="list", formula1=f'"{valeurs}"', allow_blank=True)
                ws.add_data_validation(dv)
                dv.add(f"{get_column_letter(j)}2:{get_column_letter(j)}{N}")
        if "Matricule" in saisies and nom != "Conseillers":
            j = toutes.index("Matricule") + 1
            dv = DataValidation(type="list", formula1="=Conseillers!$A$2:$A$200", allow_blank=True)
            ws.add_data_validation(dv)
            dv.add(f"{get_column_letter(j)}2:{get_column_letter(j)}{N}")
        if nom == "Pauses":
            ws.conditional_formatting.add(f"G2:G{N}", CellIsRule(operator="greaterThan",
                                          formula=["Regles!$B$3"], fill=ROUGE))

    # Calendrier des congés (60 jours à partir du 1er du mois courant ou de la démo)
    ws = wb.create_sheet("Calendrier_Conges")
    entete(ws, ["Date", "Jour", "En_Conge", "Effectif_Actif", "Part_Absents", "Alerte"])
    debut = (demo or {}).get("_debut", date.today().replace(day=1))
    for i in range(60):
        r = i + 2
        ws.cell(r, 1, debut + timedelta(days=i)).number_format = "dd/mm/yyyy"
        ws.cell(r, 2, f'=CHOOSE(WEEKDAY(A{r},2),"lundi","mardi","mercredi","jeudi","vendredi","samedi","dimanche")')
        ws.cell(r, 3, f'=COUNTIFS(Conges!$B$2:$B${N},"<="&A{r},Conges!$C$2:$C${N},">="&A{r},Conges!$D$2:$D${N},"Validé")')
        ws.cell(r, 4, f'=COUNTIF(Conseillers!$E$2:$E$200,"Oui")')
        ws.cell(r, 5, f'=IF(D{r}>0,C{r}/D{r},0)').number_format = "0%"
        ws.cell(r, 6, f'=IF(E{r}>Regles!$B$2,"Trop d\'absents","")')
        for j in range(2, 7):
            ws.cell(r, j).fill = CALCUL
    ws.conditional_formatting.add(f"F2:F61", CellIsRule(operator="equal", formula=['"Trop d\'absents"'], fill=ROUGE))

    # Équité des permanences
    ws = wb.create_sheet("Equite")
    noms = ["Matricule", "Nom", "Samedi", "Ferie", "Soir", "Total", "Ecart_Moyenne", "Statut"]
    entete(ws, noms)
    for i in range(60):
        r = i + 2
        ws.cell(r, 1, f'=IF(Conseillers!A{r}="","",Conseillers!A{r})')
        ws.cell(r, 2, f'=IF(A{r}="","",Conseillers!B{r})')
        for j, t in ((3, "Samedi"), (4, "Férié"), (5, "Soir")):
            ws.cell(r, j, f'=IF(A{r}="","",COUNTIFS(Permanence!$C$2:$C${N},A{r},Permanence!$B$2:$B${N},"{t}"))')
        ws.cell(r, 6, f'=IF(A{r}="","",SUM(C{r}:E{r}))')
        ws.cell(r, 7, f'=IF(A{r}="","",F{r}-AVERAGEIF($A$2:$A$61,"?*",$F$2:$F$61))').number_format = "+0.0;-0.0;0"
        ws.cell(r, 8, f'=IF(A{r}="","",IF(ABS(G{r})>Regles!$B$5,"À rééquilibrer","OK"))')
        for j in range(1, 9):
            ws.cell(r, j).fill = CALCUL
    ws.conditional_formatting.add("H2:H61", CellIsRule(operator="equal", formula=['"À rééquilibrer"'], fill=ORANGE))

    # Alertes 30 jours glissants
    ws = wb.create_sheet("Alertes")
    noms = ["Matricule", "Nom", "Absences_30j", "Heures_Absence_30j", "Depassements_Pause_30j", "Conges_Pris",
            "Solde_Conges", "Audits_Mois", "Note_Qualite_Mois", "Alerte"]
    entete(ws, noms)
    ref = (demo or {}).get("_reference")
    jref = f"DATE({ref.year},{ref.month},{ref.day})" if ref else "TODAY()"
    ws.cell(1, 12, "Date de référence").font = Font(bold=True)
    ws.cell(2, 12, f"={jref}").number_format = "dd/mm/yyyy"
    for i in range(60):
        r = i + 2
        ws.cell(r, 1, f'=IF(Conseillers!A{r}="","",Conseillers!A{r})')
        ws.cell(r, 2, f'=IF(A{r}="","",Conseillers!B{r})')
        ws.cell(r, 3, f'=IF(A{r}="","",COUNTIFS(Absences!$B$2:$B${N},A{r},Absences!$A$2:$A${N},">"&$L$2-30))')
        ws.cell(r, 4, f'=IF(A{r}="","",SUMIFS(Absences!$D$2:$D${N},Absences!$B$2:$B${N},A{r},Absences!$A$2:$A${N},">"&$L$2-30))')
        ws.cell(r, 5, f'=IF(A{r}="","",COUNTIFS(Pauses!$B$2:$B${N},A{r},Pauses!$A$2:$A${N},">"&$L$2-30,Pauses!$G$2:$G${N},">"&Regles!$B$3))')
        ws.cell(r, 6, f'=IF(A{r}="","",SUMIFS(Conges!$E$2:$E${N},Conges!$A$2:$A${N},A{r},Conges!$D$2:$D${N},"Validé"))')
        ws.cell(r, 7, f'=IF(A{r}="","",Conseillers!D{r}-F{r})')
        ws.cell(r, 8, f'=IF(A{r}="","",COUNTIFS(Audits!$B$2:$B${N},A{r},Audits!$A$2:$A${N},">"&EOMONTH($L$2,-1)))')
        ws.cell(r, 9, f'=IF(OR(A{r}="",H{r}=0),"",AVERAGEIFS(Audits!$I$2:$I${N},Audits!$B$2:$B${N},A{r},Audits!$A$2:$A${N},">"&EOMONTH($L$2,-1)))').number_format = "0.0"
        ws.cell(r, 10, f'=IF(A{r}="","",TRIM(IF(C{r}>=Regles!$B$4,"Absences répétées · ","")&IF(E{r}>=3,"Pauses dépassées · ","")'
                       f'&IF(G{r}<0,"Solde congés négatif · ","")&IF(AND(I{r}<>"",I{r}<75),"Qualité < 75 · ","")))')
        for j in range(1, 11):
            ws.cell(r, j).fill = CALCUL
    ws.column_dimensions["J"].width = 60
    ws.conditional_formatting.add("J2:J61", FormulaRule(formula=['LEN(J2)>0'], fill=ROUGE))
    chemin.parent.mkdir(parents=True, exist_ok=True)
    wb.save(chemin)


def jours_ouvres(debut: date, fin: date):
    d = debut
    while d <= fin:
        if d.weekday() < 6:  # lundi-samedi
            yield d
        d += timedelta(days=1)


def demo():
    rnd = random.Random(804)
    debut, fin = date(2026, 11, 1), date(2026, 11, 30)
    mats = [c[0] for c in CONSEILLERS]
    niveau = {m: rnd.uniform(0.85, 1.15) for m in mats}
    appels, occupe = [], {}
    n = 0
    for d in jours_ouvres(debut, fin):
        samedi = d.weekday() == 5
        volume = rnd.randint(190, 230) if samedi else rnd.randint(380, 440)
        presents = rnd.sample(mats, 4 if samedi else 7)
        for _ in range(volume):
            n += 1
            h = rnd.triangular(8.5, 18.5, 10.5 if rnd.random() < 0.6 else 15)
            t = datetime.combine(d, time(int(h), int((h % 1) * 60), rnd.randint(0, 59)))
            pointe = 10 <= h < 12 or 14.5 <= h < 16
            attente = int(rnd.expovariate(1 / (32 if pointe else 14)))
            if samedi:
                attente = int(attente * 1.4)
            abandon = attente > 25 and rnd.random() < min(0.85, attente / 140)
            m = rnd.choice(presents)
            motif = rnd.choices([x[0] for x in MOTIFS], [x[1] for x in MOTIFS])[0]
            reseau = rnd.choices(RESEAUX, [8, 20, 12, 10, 9, 8, 13, 20])[0]
            conv = 0 if abandon else int(rnd.gauss(250, 80) * niveau[m])
            post = 0 if abandon else int(rnd.gauss(55, 20))
            conv, post = max(conv, 0 if abandon else 40), max(post, 0)
            occupe[(d, m)] = occupe.get((d, m), 0) + conv + post
            appels.append([f"A{n:06d}", t, "Entrant", "Abandonné" if abandon else "Répondu", attente,
                           "" if abandon else dict(CONSEILLERS_NOMS)[m],
                           f"00:{conv // 60:02d}:{conv % 60:02d}", post, reseau, rnd.choice(ZONES), motif,
                           "" if abandon else ("O" if rnd.random() < 0.78 * (2 - niveau[m]) ** 0.3 else "N")])
        for _ in range(rnd.randint(15, 30)):
            n += 1
            m = rnd.choice(presents)
            appels.append([f"A{n:06d}", datetime.combine(d, time(rnd.randint(9, 17), rnd.randint(0, 59))), "Sortant", "Répondu",
                           0, dict(CONSEILLERS_NOMS)[m], f"00:0{rnd.randint(1, 5)}:{rnd.randint(10, 59)}", 30,
                           rnd.choice(RESEAUX), rnd.choice(ZONES), "Rappel client", "O"])
    # anomalies volontaires (onglet Contrôle)
    appels.append(appels[10][:])
    appels.append(["A999998", "", "Entrant", "Répondu", 12, "Salma B.", "00:03:10", 40, "CLASSIQUE", "Zone 1", "Autre", "O"])
    appels.append(["A999999", datetime(2026, 11, 12, 11, 0), "Entrant", "Messagerie", 40, "", "", 0, "GROSSISTE", "Zone 2", "Autre", ""])

    temps, absences, pauses = [], [], []
    for (d, m), sec in sorted(occupe.items()):
        plan = 4.0 if d.weekday() == 5 else 8.0
        log = round(plan - rnd.choice([0, 0, 0, 0.25, 0.5]) - (0.3 if niveau[m] > 1.1 else 0), 2)
        temps.append([d, m, plan, log, round(log * rnd.uniform(0.88, 0.99), 2), round(sec / 3600, 2)])
        if rnd.random() < 0.6:
            p_deb = datetime.combine(d, time(rnd.choice([10, 11, 15, 16]), rnd.choice([0, 15, 30])))
            dep = rnd.choice([0, 0, 0, 2, 4, 7, 12]) if m not in ("C04",) else rnd.choice([6, 9, 12])
            pauses.append([d, m, 15, p_deb.time(), (p_deb + timedelta(minutes=15 + dep)).time()])
    for d, m, t, h, j in [(date(2026, 11, 6), "C04", "Retard", 0.5, "Non"), (date(2026, 11, 13), "C04", "Injustifiée", 8, "Non"),
                          (date(2026, 11, 20), "C04", "Retard", 0.75, "Non"), (date(2026, 11, 24), "C04", "Maladie", 8, "Oui"),
                          (date(2026, 11, 10), "C06", "Maladie", 8, "Oui"), (date(2026, 11, 18), "C02", "Autorisée", 4, "Oui"),
                          (date(2026, 11, 27), "C08", "Retard", 0.5, "Non")]:
        absences.append([d, m, t, h, j])
    conges = [["C01", date(2026, 12, 21), date(2026, 12, 26), "Validé"], ["C03", date(2026, 12, 22), date(2026, 12, 24), "Validé"],
              ["C05", date(2026, 12, 21), date(2026, 12, 23), "Demandé"], ["C07", date(2026, 11, 3), date(2026, 11, 7), "Validé"],
              ["C02", date(2026, 12, 23), date(2026, 12, 24), "Validé"]]
    perm = []
    samedis = [d for d in jours_ouvres(debut, date(2026, 12, 31)) if d.weekday() == 5]
    rotation = ["C01", "C02", "C03", "C05", "C06", "C07", "C01", "C02", "C04"]
    for i, d in enumerate(samedis):
        perm.append([d, "Samedi", rotation[i % len(rotation)]])
    perm += [[date(2026, 11, 18), "Férié", "C08"], [date(2026, 11, 6), "Férié", "C06"]]
    for i, d in enumerate(d for d in jours_ouvres(debut, fin) if d.weekday() == 3):
        perm.append([d, "Soir", mats[(i * 3) % 8]])
    audits = []
    crit = ["Écoute active", "Reformulation", "Réponse exacte", "Conclusion", "Saisie CRM"]
    for m in mats:
        for k in range(rnd.randint(4, 5)):
            note = max(50, min(100, int(rnd.gauss(86 / niveau[m] ** 0.5, 6))))
            elim = "Oui" if (m == "C04" and k == 0) else "Non"
            audits.append([date(2026, 11, rnd.randint(2, 28)), m, f"A{rnd.randint(1, n):06d}",
                           rnd.choice([x[0] for x in MOTIFS]), note, elim, rnd.choice(crit), ""])
    suivi = {
        "Conseillers": [[a, b, c, dj, "Oui"] for a, b, c, dj in CONSEILLERS],
        "Temps_Logue": temps, "Absences": absences, "Conges": conges, "Pauses": pauses,
        "Permanence": sorted(perm), "Audits": sorted(audits), "_debut": date(2026, 11, 1), "_reference": date(2026, 11, 30),
    }
    return appels, suivi


CONSEILLERS_NOMS = [(c[0], c[1]) for c in CONSEILLERS]


def export_appels(chemin: Path, appels):
    wb = Workbook()
    ws = wb.active
    ws.title = "Journal appels"
    ws["A1"] = "Export standard téléphonique — journal des appels (DONNÉES FICTIVES)"
    ws["A2"] = "Période : 01/11/2026 - 30/11/2026"
    noms = ["ID appel", "Date appel", "Sens", "Statut", "Temps attente (s)", "Agent", "Durée conversation",
            "Post-appel (s)", "Réseau", "Zone", "Motif", "Résolu"]
    for j, n in enumerate(noms, 1):
        ws.cell(4, j, n).font = Font(bold=True)
    for i, ligne in enumerate(appels, 5):
        for j, v in enumerate(ligne, 1):
            c = ws.cell(i, j, v)
            if j == 2:
                c.number_format = "dd/mm/yyyy hh:mm:ss"
    chemin.parent.mkdir(parents=True, exist_ok=True)
    wb.save(chemin)


def agent_claude_code():
    texte = (SRC / "SKILL.md").read_text(encoding="utf-8")
    corps = texte.split("---", 2)[2].lstrip()
    entete_ = (
        "---\nname: coworker-m\n"
        "description: Coworker M, assistant data analyst du superviseur de la plateforme téléphonique Richbond "
        "(scorecards, objectifs, KPI téléphonie, tableaux de bord, reporting, carnet de commandes par réseau et zone, "
        "absences, congés, pauses, permanence, fiches d'évaluation, audit qualité). Utiliser proactivement.\n"
        "tools: Read, Write, Edit, Bash, Glob, Grep\n---\n\n"
    )
    corps = corps.replace("scripts/", "agents/coworker-m/scripts/").replace("modeles/", "agents/coworker-m/modeles/") \
                 .replace("classeur/", "agents/coworker-m/classeur/").replace("demo/", "agents/coworker-m/demo/")
    cible = RACINE / ".claude" / "agents" / "coworker-m.md"
    cible.parent.mkdir(parents=True, exist_ok=True)
    cible.write_text(entete_ + corps, encoding="utf-8")


def main():
    classeur(SRC / "classeur" / "Pilotage_Equipe.xlsx", {"Conseillers": [[a, b, c, d, "Oui"] for a, b, c, d in CONSEILLERS[:0]]})
    appels, suivi = demo()
    classeur(SRC / "demo" / "Pilotage_Equipe_demo.xlsx", suivi)
    export_appels(SRC / "demo" / "Export_Appels_demo.xlsx", appels)
    agent_claude_code()
    zip_ = RACINE / "agents" / "coworker-m.zip"
    zip_.unlink(missing_ok=True)
    shutil.make_archive(str(zip_.with_suffix("")), "zip", RACINE / "agents", "coworker-m")
    print("OK : classeur, démo, agent Claude Code et", zip_.relative_to(RACINE))


if __name__ == "__main__":
    main()
