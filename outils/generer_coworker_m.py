"""Génère tout l'agent Coworker M à partir de agents/coworker-m/ :

  agents/coworker-m/classeur/Pilotage_Plateforme_FDVT.xlsx   classeur VIERGE (voir generer_pilotage_fdvt.py)
  agents/coworker-m/demo/Pilotage_Plateforme_FDVT_demo.xlsx  même classeur, données FICTIVES (suivi au 26/11/2026)
  agents/coworker-m/demo/Export_Appels_demo.xlsx             export standard téléphonique FICTIF (appel par appel)
  .claude/agents/coworker-m.md                               agent Claude Code
  agents/coworker-m.zip                                      compétence à importer dans Claude

Usage : python outils/generer_coworker_m.py
"""
from __future__ import annotations

import random
import shutil
import sys
from datetime import date, datetime, time
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font

sys.path.insert(0, str(Path(__file__).resolve().parent))
import generer_pilotage_fdvt as fdvt  # noqa: E402

RACINE = Path(__file__).resolve().parent.parent
SRC = RACINE / "agents" / "coworker-m"
MOTIFS = [("Prise de commande", 34), ("Suivi de commande / délai", 22), ("Information produit / prix", 14),
          ("Retard de livraison", 10), ("SAV / garantie", 8), ("Facturation", 6), ("Modification de commande", 6)]


def appels_demo():
    """Journal d'appels fictif de novembre 2026 (jusqu'au 25/11), agents = téléconseillers des binômes FDVT."""
    rnd = random.Random(804)
    agents = {f[0]: (f[2], f[3]) for f in fdvt.FDVT}
    niveau = {c: rnd.uniform(0.85, 1.15) for c in agents}
    reseaux = [r for r, _, _ in fdvt.RESEAUX]
    poids_res = [c for _, _, c in fdvt.RESEAUX]
    appels, n = [], 0
    for d in fdvt.ouvres(date(2026, 11, 2), date(2026, 11, 25)):
        presents = rnd.sample(list(agents), 10)
        for _ in range(rnd.randint(380, 440)):
            n += 1
            h = rnd.triangular(8.5, 18.5, 10.5 if rnd.random() < 0.6 else 15)
            t = datetime.combine(d, time(int(h), int((h % 1) * 60), rnd.randint(0, 59)))
            attente = int(rnd.expovariate(1 / (30 if (10 <= h < 12 or 14.5 <= h < 16) else 13)))
            abandon = attente > 25 and rnd.random() < min(0.85, attente / 140)
            c = rnd.choice(presents)
            conv = 0 if abandon else max(40, int(rnd.gauss(230, 75) * niveau[c]))
            post = 0 if abandon else max(0, int(rnd.gauss(50, 18)))
            appels.append([f"A{n:06d}", t, "Entrant", "Abandonné" if abandon else "Répondu", attente,
                           agents[c][0], f"00:{conv // 60:02d}:{conv % 60:02d}", post,
                           rnd.choices(reseaux, poids_res)[0], agents[c][1],
                           rnd.choices([m for m, _ in MOTIFS], [p for _, p in MOTIFS])[0],
                           "" if abandon else ("O" if rnd.random() < 0.8 * (2 - niveau[c]) ** 0.3 else "N")])
        for _ in range(rnd.randint(60, 110)):
            n += 1
            c = rnd.choice(presents)
            appels.append([f"A{n:06d}", datetime.combine(d, time(rnd.randint(9, 17), rnd.randint(0, 59))), "Sortant", "Répondu",
                           0, agents[c][0], f"00:0{rnd.randint(1, 5)}:{rnd.randint(10, 59)}", 30,
                           rnd.choices(reseaux, poids_res)[0], agents[c][1], "Relance commande", "O"])
    # anomalies volontaires (onglet Controle du rapport)
    appels.append(appels[10][:])
    appels.append(["A999998", "", "Entrant", "Répondu", 12, "Salma B.", "00:03:10", 40, "CLASSIQUE", "NORD", "Autre", "O"])
    appels.append(["A999999", datetime(2026, 11, 12, 11, 0), "Entrant", "Messagerie", 40, "", "", 0, "GROSSISTE", "SUD", "Autre", ""])
    return appels


def export_appels(chemin: Path, appels):
    wb = Workbook()
    ws = wb.active
    ws.title = "Journal appels"
    ws["A1"] = "Export standard téléphonique — journal des appels (DONNÉES FICTIVES)"
    ws["A2"] = "Période : 02/11/2026 - 25/11/2026"
    noms = ["ID appel", "Date appel", "Sens", "Statut", "Temps attente (s)", "Agent", "Durée conversation",
            "Post-appel (s)", "Réseau", "Zone", "Motif", "Résolu"]
    for j, nom in enumerate(noms, 1):
        ws.cell(4, j, nom).font = Font(bold=True)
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
    entete = (
        "---\nname: coworker-m\n"
        "description: Coworker M, assistant data analyst du superviseur de la plateforme téléphonique Richbond "
        "(binômes FDVT : FDV terrain + téléphonie). Classeur de pilotage FDVT, carnet de commandes et distribution, "
        "objectifs et suivi journalier, rythme de saisie, cadence de facturation, performance téléphonique, audits qualité, "
        "présence (absences, congés, permanences), scorecard, contrôles, brief matinal. Utiliser proactivement.\n"
        "tools: Read, Write, Edit, Bash, Glob, Grep\n---\n\n"
    )
    for d in ("scripts/", "modeles/", "classeur/", "demo/"):
        corps = corps.replace(f"`{d}", f"`agents/coworker-m/{d}")
    cible = RACINE / ".claude" / "agents" / "coworker-m.md"
    cible.parent.mkdir(parents=True, exist_ok=True)
    cible.write_text(entete + corps, encoding="utf-8")


def main():
    lignes = fdvt.generer()
    export_appels(SRC / "demo" / "Export_Appels_demo.xlsx", appels_demo())
    agent_claude_code()
    zip_ = RACINE / "agents" / "coworker-m.zip"
    zip_.unlink(missing_ok=True)
    shutil.make_archive(str(zip_.with_suffix("")), "zip", RACINE / "agents", "coworker-m")
    print("Lignes de démo du classeur :", lignes)
    print("OK : classeur FDVT (vierge + démo), export d'appels démo, agent Claude Code et", zip_.relative_to(RACINE))


if __name__ == "__main__":
    main()
