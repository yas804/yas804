"""Classeur « Pilotage de la plateforme téléphonique – FDVT » (binômes FDV terrain + téléphonie).

  agents/coworker-m/classeur/Pilotage_Plateforme_FDVT.xlsx       VIERGE (date de suivi = aujourd'hui)
  agents/coworker-m/demo/Pilotage_Plateforme_FDVT_demo.xlsx      DÉMONSTRATION (données fictives oct.–nov. 2026,
                                                                   date de suivi figée au 26/11/2026)

Tout est en formules Excel (aucune macro, compatible Excel 2016+). Fond jaune = saisie, fond gris = calcul,
texte bleu = paramètre.

Usage : python outils/generer_pilotage_fdvt.py
"""
from __future__ import annotations

import random
from datetime import date, datetime, time, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

RACINE = Path(__file__).resolve().parent.parent
SORTIE_VIERGE = RACINE / "agents" / "coworker-m" / "classeur" / "Pilotage_Plateforme_FDVT.xlsx"
SORTIE_DEMO = RACINE / "agents" / "coworker-m" / "demo" / "Pilotage_Plateforme_FDVT_demo.xlsx"

# ------------------------------------------------------------------ capacités (structure figée)
CAP_CARNET, CAP_ABS, CAP_TEL, CAP_AUDIT = 4000, 500, 400, 300

# ------------------------------------------------------------------ référentiel par défaut (renommable)
DAS = ["REVENTE", "RETAIL"]
RESEAUX = [("ARTISANS ET INDUSTRIELS", "REVENTE", 0.14), ("CLASSIQUE", "REVENTE", 0.30), ("MODERNE", "REVENTE", 0.20),
           ("EXPERT DU SOMMEIL", "RETAIL", 0.10), ("HESTIA SOFA", "RETAIL", 0.08), ("SHOWROOM", "RETAIL", 0.08),
           ("SITE INTERNET", "RETAIL", 0.10)]
ZONES = [("NORD", 3, 0.36), ("CENTRE", 3, 0.34), ("SUD", 3, 0.30)]
FDVT = [  # code, FDV terrain, téléconseiller, zone, clé N-1 dans la zone
    ("F01", "Karim B.", "Salma B.", "NORD", 0.28), ("F02", "Rachid A.", "Imane R.", "NORD", 0.26),
    ("F03", "Said M.", "Nadia T.", "NORD", 0.24), ("F04", "Hicham O.", "Sara E.", "NORD", 0.22),
    ("F05", "Adil K.", "Khadija M.", "CENTRE", 0.27), ("F06", "Nabil S.", "Hajar F.", "CENTRE", 0.25),
    ("F07", "Yassine D.", "Meryem L.", "CENTRE", 0.25), ("F08", "Tarik Z.", "Loubna H.", "CENTRE", 0.23),
    ("F09", "Mounir E.", "Asmaa K.", "SUD", 0.27), ("F10", "Jamal R.", "Ghita B.", "SUD", 0.26),
    ("F11", "Omar T.", "Ikram S.", "SUD", 0.24), ("F12", "Anas L.", "Zineb A.", "SUD", 0.23)]
CATEGORIES = [("MATELAS", 0.42), ("SOMMIERS & BASES", 0.16), ("LITS & TÊTES DE LIT", 0.12),
              ("SALONS & CANAPÉS", 0.14), ("LINGE & OREILLERS", 0.08), ("MOUSSE & INDUSTRIEL", 0.08)]
STATUTS = ["En carnet", "Facturée", "Annulée"]
TYPES_ABS = [("Congé", "C"), ("Absence", "A"), ("Maladie", "M"), ("Récupération", "R"), ("Permanence", "P")]
ABS_NOM = {"Congé": "Abs_CONGE", "Absence": "Abs_ABS", "Maladie": "Abs_MAL", "Récupération": "Abs_RECUP", "Permanence": "Abs_PER"}
CRITERES = [("Accueil et présentation", 10, "Formule d'accueil Richbond, nom, disponibilité"),
            ("Identification client / commande", 10, "Code client, historique, commande en cours"),
            ("Écoute et découverte du besoin", 15, "Questions ouvertes, reformulation"),
            ("Proposition et prise de commande", 20, "Offre adaptée, ventes additionnelles, quantités"),
            ("Exactitude des informations", 15, "Prix, délais, disponibilité, conditions"),
            ("Ton et courtoisie", 10, "Vouvoiement, sourire, patience"),
            ("Conclusion et récapitulatif", 10, "Récapitulatif commande, délai, prise de congé"),
            ("Saisie complète et immédiate", 10, "Commande saisie sans erreur, avant la fin de l'appel")]
FERIES = [date(2026, 1, 1), date(2026, 1, 11), date(2026, 1, 14), date(2026, 5, 1), date(2026, 7, 30),
          date(2026, 8, 14), date(2026, 8, 20), date(2026, 8, 21), date(2026, 11, 6), date(2026, 11, 18),
          date(2027, 1, 1), date(2027, 1, 11), date(2027, 1, 14), date(2027, 5, 1), date(2027, 7, 30),
          date(2027, 8, 14), date(2027, 8, 20), date(2027, 8, 21), date(2027, 11, 6), date(2027, 11, 18)]

# ------------------------------------------------------------------ styles
MARINE, GRIS_TXT = "13233B", "595959"
F_SAISIE = PatternFill("solid", fgColor="FFF2CC")
F_CALC = PatternFill("solid", fgColor="EDEDED")
F_ENTETE = PatternFill("solid", fgColor=MARINE)
F_TOTAL = PatternFill("solid", fgColor="D9E1F2")
F_VERT, F_ORANGE, F_ROUGE = (PatternFill("solid", fgColor=c) for c in ("C6EFCE", "FFEB9C", "FFC7CE"))
BLEU = Font(color="1F4E9E", bold=True)
FIN = Side(style="thin", color="BFBFBF")
BORD = Border(left=FIN, right=FIN, top=FIN, bottom=FIN)
MAD, PCT, NB, DT, HM, MS, DEC = "#,##0", "0.0%", "#,##0", "dd/mm/yyyy", "hh:mm", "mm:ss", "0.0"
VERTS = ["Atteint", "Performant", "OK", "Excellent", "Conforme"]
ORANGES = ["À surveiller", "À suivre", "À améliorer", "À rééquilibrer", "Non audité"]
ROUGES = ["En retard", "Prioritaire", "À corriger", "Insuffisant", "Sous effectif"]


def DTXT(x):
    """Date en texte jj/mm/aaaa sans code de format dépendant de la langue d'Excel."""
    return f'TEXT(DAY({x}),"00")&"/"&TEXT(MONTH({x}),"00")&"/"&YEAR({x})'


def JOUR(x):
    return f'CHOOSE(WEEKDAY({x},2),"lundi","mardi","mercredi","jeudi","vendredi","samedi","dimanche")'


class Classeur:
    def __init__(self, demo: bool):
        self.demo = demo
        self.wb = Workbook()
        self.pos: dict[str, str] = {}

    # -------------------------------------------------------------- utilitaires
    def nom(self, nom, feuille, ref):
        self.wb.defined_names[nom] = DefinedName(nom, attr_text=f"'{feuille}'!{ref}")

    def ws(self, titre):
        ws = self.wb.create_sheet(titre)
        ws.sheet_view.showGridLines = False
        return ws

    @staticmethod
    def put(ws, ref, v, fmt=None, style="calc", gras=False):
        c = ws[ref]
        c.value = v
        if fmt:
            c.number_format = fmt
        if style == "calc":
            c.fill = F_CALC
        elif style == "saisie":
            c.fill = F_SAISIE
        elif style == "param":
            c.fill, c.font = F_SAISIE, BLEU
        elif style == "total":
            c.fill = F_TOTAL
            c.font = Font(bold=True)
        if gras:
            c.font = Font(bold=True)
        c.border = BORD
        return c

    @staticmethod
    def titre(ws, ref, texte, taille=14):
        ws[ref] = texte
        ws[ref].font = Font(bold=True, size=taille, color=MARINE)

    @staticmethod
    def sous_titre(ws, ref, texte):
        ws[ref] = texte
        ws[ref].font = Font(bold=True, size=11, color=MARINE)

    @staticmethod
    def note(ws, ref, texte):
        ws[ref] = texte
        ws[ref].font = Font(italic=True, color=GRIS_TXT, size=9)

    @staticmethod
    def entete(ws, ligne, col0, noms, larg=None):
        for j, n in enumerate(noms):
            c = ws.cell(ligne, col0 + j, n)
            c.fill, c.font, c.border = F_ENTETE, Font(bold=True, color="FFFFFF"), BORD
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.row_dimensions[ligne].height = 32
        if larg:
            for j, w in enumerate(larg):
                ws.column_dimensions[L(col0 + j)].width = w

    @staticmethod
    def statuts(ws, plage):
        for liste, fill in ((VERTS, F_VERT), (ORANGES, F_ORANGE), (ROUGES, F_ROUGE)):
            for t in liste:
                ws.conditional_formatting.add(plage, CellIsRule(operator="equal", formula=[f'"{t}"'], fill=fill))

    @staticmethod
    def statut_ratio(x):
        """Formule de statut à partir d'un taux de réalisation (cellule x)."""
        return f'IF({x}="","",IF({x}>=SeuilVert,"Atteint",IF({x}>=SeuilOrange,"À surveiller","En retard")))'

    # -------------------------------------------------------------- Paramètres
    def parametres(self):
        ws = self.ws("Parametres")
        self.titre(ws, "A1", "Paramètres — cibles, pondérations et seuils (texte bleu = paramètre à valider)")
        self.entete(ws, 3, 1, ["Paramètre", "Valeur", "Description"], [30, 16, 80])
        p = [
            ("DateSuivi", date(2026, 11, 26) if self.demo else "=TODAY()", DT, "param", "Date de suivi (démo : figée au 26/11/2026 ; vierge : aujourd'hui, remplaçable par une date fixe)"),
            ("DebutMois", "=DATE(YEAR(DateSuivi),MONTH(DateSuivi),1)", DT, "calc", "1er jour du mois suivi"),
            ("FinMois", "=EOMONTH(DateSuivi,0)", DT, "calc", "Dernier jour du mois suivi"),
            ("DateVeille", "=WORKDAY(DateSuivi,-1,Feries)", DT, "calc", "Dernier jour ouvré complet (données de la veille)"),
            ("JoursMois", "=NETWORKDAYS(DebutMois,FinMois,Feries)", NB, "calc", "Jours ouvrés du mois (lundi à vendredi hors fériés saisis)"),
            ("JoursEcoules", "=IF(DateVeille<DebutMois,0,NETWORKDAYS(DebutMois,DateVeille,Feries))", NB, "calc", "Jours ouvrés écoulés (jusqu'à la veille incluse)"),
            ("JoursRestants", "=JoursMois-JoursEcoules", NB, "calc", "Jours ouvrés restants (jour de suivi inclus)"),
            ("ObjectifPole", 12000000 if self.demo else None, MAD, "param", "Objectif mensuel de prise de commande du pôle (MAD HT)"),
            ("AjustPresence", "Oui", None, "param", "Oui = objectif FDVT ajusté au taux de présence prévu du mois (total pôle conservé)"),
            ("SeuilVert", 1.0, PCT, "param", "Réalisé / attendu à partir duquel le statut est « Atteint »"),
            ("SeuilOrange", 0.9, PCT, "param", "En dessous : « En retard » ; entre les deux : « À surveiller »"),
            ("CibleFacturation", 0.95, PCT, "param", "Facturé du mois visé = objectif de prise × ce taux"),
            ("DelaiFactCible", 3, NB, "param", "Délai cible commande → facture (jours ouvrés)"),
            ("HeureMidi", time(12, 0), HM, "param", "Heure « avant midi » pour la saisie"),
            ("HeureLimite", time(16, 0), HM, "param", "Heure limite de saisie (au-delà : facturation décalée)"),
            ("PoidsJourMeme", 0.4, PCT, "param", "Score saisie : poids de la part saisie le jour même"),
            ("PoidsAvantMidi", 0.2, PCT, "param", "Score saisie : poids de la part saisie avant midi"),
            ("PoidsRegularite", 0.3, PCT, "param", "Score saisie : poids de la régularité (jours avec saisie / jours écoulés)"),
            ("PoidsHorsLimite", 0.1, PCT, "param", "Score saisie : poids de (1 − part saisie après l'heure limite)"),
            ("CibleDecroche", 0.9, PCT, "param", "Taux de décroché cible"),
            ("CibleDMT", 5, DEC, "param", "DMT cible (minutes)"),
            ("CibleAppelsJour", 40, NB, "param", "Appels traités (décrochés + émis) par jour et par binôme"),
            ("CibleQualite", 85, NB, "param", "Note d'audit cible (/100)"),
            ("TrancheAnc1", 7, NB, "param", "Ancienneté de l'échu : 1re tranche (jours)"),
            ("TrancheAnc2", 15, NB, "param", "2e tranche"),
            ("TrancheAnc3", 30, NB, "param", "3e tranche (au-delà = échu ancien)"),
            ("EcartEquiteMax", 1, NB, "param", "Écart toléré au nombre moyen de permanences"),
            ("P_Commercial", 30, NB, "param", "Scorecard : poids commercial (réalisé / attendu)"),
            ("P_Carnet", 15, NB, "param", "Scorecard : poids carnet (1 − part échue)"),
            ("P_Saisie", 15, NB, "param", "Scorecard : poids rythme de saisie"),
            ("P_Facturation", 15, NB, "param", "Scorecard : poids cadence de facturation"),
            ("P_Operationnel", 15, NB, "param", "Scorecard : poids performance téléphonique"),
            ("P_Qualite", 10, NB, "param", "Scorecard : poids qualité d'appel (audits)"),
            ("SeuilScoreVert", 85, NB, "param", "Score ≥ : « Performant »"),
            ("SeuilScoreOrange", 70, NB, "param", "Score ≥ : « À suivre » ; en dessous : « Prioritaire »"),
        ]
        for i, (n, v, fmt, st, d) in enumerate(p, 4):
            ws.cell(i, 1, n).border = BORD
            self.put(ws, f"B{i}", v, fmt, st)
            ws.cell(i, 3, d).border = BORD
            self.nom(n, "Parametres", f"$B${i}")
        self.sous_titre(ws, "E3", "Jours fériés (saisie)")
        ws.column_dimensions["E"].width = 14
        for i in range(4, 44):
            self.put(ws, f"E{i}", FERIES[i - 4] if i - 4 < len(FERIES) else None, DT, "saisie")
        self.nom("Feries", "Parametres", "$E$4:$E$43")

    # -------------------------------------------------------------- Référentiel
    def referentiel(self):
        ws = self.ws("Referentiel")
        self.titre(ws, "A1", "Référentiel — renommer les libellés ici (structure figée : 2 DAS, 7 réseaux, 3 zones, 12 FDVT, 6 catégories)")
        blocs = [
            ("A", ["DAS"], [[d] for d in DAS], "R_DAS", [14]),
            ("C", ["Réseau", "DAS"], [[r, d] for r, d, _ in RESEAUX], "R_Reseau", [26, 12]),
            ("F", ["Zone", "Effectif min"], [[z, m] for z, m, _ in ZONES], "R_Zone", [12, 11]),
            ("I", ["FDVT", "FDV terrain", "Téléconseiller", "Zone"], [[a, b, c, d] for a, b, c, d, _ in FDVT], "R_FDVT", [8, 14, 14, 10]),
            ("N", ["Catégorie"], [[c] for c, _ in CATEGORIES], "R_Cat", [22]),
            ("P", ["Statut"], [[s] for s in STATUTS], "R_Statut", [12]),
            ("R", ["Type absence", "Code"], [list(t) for t in TYPES_ABS], "R_TypeAbs", [14, 6]),
            ("U", ["Critère d'audit", "Points max", "Description"], [list(c) for c in CRITERES], "R_Critere", [32, 9, 50]),
        ]
        for col, noms, lignes, nm, larg in blocs:
            c0 = ws[f"{col}3"].column
            self.entete(ws, 3, c0, noms, larg)
            for i, ligne in enumerate(lignes, 4):
                for j, v in enumerate(ligne):
                    self.put(ws, f"{L(c0 + j)}{i}", v, None, "saisie")
            fin = 3 + len(lignes)
            self.nom(nm, "Referentiel", f"${col}$4:${col}${fin}")
        self.nom("R_ReseauDAS", "Referentiel", "$D$4:$D$10")
        self.nom("R_ZoneMin", "Referentiel", "$G$4:$G$6")
        self.nom("R_FDVTZone", "Referentiel", "$L$4:$L$15")
        self.nom("R_FDVTNom", "Referentiel", "$J$4:$J$15")
        self.nom("R_CodeAbs", "Referentiel", "$S$4:$S$8")
        self.nom("R_CritMax", "Referentiel", "$V$4:$V$11")
        self.nom("St_Carnet", "Referentiel", "$P$4")
        self.nom("St_Facturee", "Referentiel", "$P$5")
        self.nom("St_Annulee", "Referentiel", "$P$6")
        for k, (t, _) in enumerate(TYPES_ABS):
            self.nom(ABS_NOM[t], "Referentiel", f"$R${4 + k}")
        self.note(ws, "A16", "Les onglets de synthèse lisent ces cellules : un libellé renommé ici doit être identique dans les données collées (Carnet_Cmd, Absences…).")

    # références de libellés (lignes du référentiel)
    @staticmethod
    def ref_reseau(k):
        return f"Referentiel!$C${4 + k}", f"Referentiel!$D${4 + k}"

    @staticmethod
    def ref_zone(k):
        return f"Referentiel!$F${4 + k}"

    @staticmethod
    def ref_fdvt(k):
        return f"Referentiel!$I${4 + k}", f"Referentiel!$J${4 + k}", f"Referentiel!$L${4 + k}"

    @staticmethod
    def ref_cat(k):
        return f"Referentiel!$N${4 + k}"

    # -------------------------------------------------------------- Carnet_Cmd
    def carnet(self, lignes):
        ws = self.ws("Carnet_Cmd")
        saisie = ["N° cmd", "Date cmd", "Date-heure saisie", "Date échéance", "Client", "Réseau", "FDVT", "Catégorie",
                  "Qté", "Montant HT", "Statut", "Date facture"]
        calc = ["DAS", "Zone", "En carnet", "Échu", "Ancienneté (j)", "Tranche", "Jour saisie", "Heure saisie",
                "Délai saisie (j ouvrés)", "Saisie jour même", "Avant midi", "Après heure limite", "Cmd du mois",
                "Pris du mois", "Facturé du mois", "Facturé veille", "Délai facturation (j ouvrés)", "Facturé dans délai",
                "Anomalie"]
        self.entete(ws, 1, 1, saisie + calc, [10, 11, 16, 11, 10, 24, 7, 20, 6, 12, 10, 11] + [10, 9, 7, 6, 9, 8, 10, 8, 9, 8, 7, 8, 7, 7, 8, 8, 9, 8, 26])
        ws.freeze_panes = "B2"
        ws.auto_filter.ref = f"A1:AE{CAP_CARNET + 1}"
        fmts = [None, DT, "dd/mm/yyyy hh:mm", DT, None, None, None, None, NB, MAD, None, DT]
        for i, ligne in enumerate(lignes, 2):
            for j, v in enumerate(ligne, 1):
                ws.cell(i, j, v)
        n = CAP_CARNET + 1
        F = {  # colonne : formule (r = ligne)
            "M": 'IFERROR(INDEX(R_ReseauDAS,MATCH(F{r},R_Reseau,0)),"?")',
            "N": 'IFERROR(INDEX(R_FDVTZone,MATCH(G{r},R_FDVT,0)),"?")',
            "O": "IF(K{r}=St_Carnet,1,0)",
            "P": "IF(AND(O{r}=1,D{r}<DateSuivi),1,0)",
            "Q": 'IF(P{r}=1,DateSuivi-D{r},"")',
            "R": 'IF(P{r}=1,IF(Q{r}<=TrancheAnc1,"1",IF(Q{r}<=TrancheAnc2,"2",IF(Q{r}<=TrancheAnc3,"3","4"))),"")',
            "S": "INT(C{r})",
            "T": "C{r}-INT(C{r})",
            "U": "MAX(0,NETWORKDAYS(B{r},S{r},Feries)-1)",
            "V": "IF(S{r}=B{r},1,0)",
            "W": "IF(AND(V{r}=1,T{r}<HeureMidi),1,0)",
            "X": "IF(T{r}>HeureLimite,1,0)",
            "Y": "IF(AND(B{r}>=DebutMois,B{r}<DateSuivi),1,0)",
            "Z": "IF(AND(Y{r}=1,K{r}<>St_Annulee),1,0)",
            "AA": "IF(AND(K{r}=St_Facturee,L{r}>=DebutMois,L{r}<DateSuivi),1,0)",
            "AB": "IF(AND(K{r}=St_Facturee,L{r}=DateVeille),1,0)",
            "AC": 'IF(AND(K{r}=St_Facturee,L{r}<>""),MAX(0,NETWORKDAYS(B{r},L{r},Feries)-1),"")',
            "AD": 'IF(AC{r}="","",IF(AC{r}<=DelaiFactCible,1,0))',
            "AE": ('TRIM(IF(ISNA(MATCH(F{r},R_Reseau,0)),"Réseau ","")&IF(ISNA(MATCH(G{r},R_FDVT,0)),"FDVT ","")'
                   '&IF(ISNA(MATCH(H{r},R_Cat,0)),"Catégorie ","")&IF(ISNA(MATCH(K{r},R_Statut,0)),"Statut ","")'
                   '&IF(N(J{r})<=0,"Montant ","")&IF(N(C{r})<N(B{r}),"Saisie<cmd ","")&IF(N(D{r})<N(B{r}),"Échéance<cmd ","")'
                   '&IF(AND(K{r}=St_Facturee,L{r}=""),"Facture sans date ","")&IF(AND(L{r}<>"",N(L{r})<N(B{r})),"Facture<cmd ",""))'),
        }
        fmt_calc = {"Q": NB, "S": DT, "T": HM, "U": NB}
        for r in range(2, n + 1):
            for j in range(1, 13):
                c = ws.cell(r, j)
                c.fill = F_SAISIE
                if fmts[j - 1]:
                    c.number_format = fmts[j - 1]
            for col, f in F.items():
                c = ws[f"{col}{r}"]
                c.value = f'=IF($A{r}="","",{f.format(r=r)})'
                c.fill = F_CALC
                if col in fmt_calc:
                    c.number_format = fmt_calc[col]
        noms = dict(zip("ABCDEFGHIJKL", ["Num", "DateCmd", "DateSaisie", "Ech", "Client", "Reseau", "FDVT", "Cat",
                                          "Qte", "Mt", "Statut", "DateFact"]))
        noms.update({"M": "DAS", "N": "Zone", "O": "EnCarnet", "P": "Echu", "Q": "Anc", "R": "Tranche", "S": "JourSaisie",
                     "T": "Heure", "U": "DelaiSaisie", "V": "JourMeme", "W": "AvantMidi", "X": "HorsLimite", "Y": "MoisCmd",
                     "Z": "Pris", "AA": "FactMois", "AB": "FactVeille", "AC": "DelaiFact", "AD": "DansDelai", "AE": "Anomalie"})
        for col, nm in noms.items():
            self.nom(f"CC_{nm}", "Carnet_Cmd", f"${col}$2:${col}${n}")
        dv = DataValidation(type="list", formula1="=R_Statut", allow_blank=True)
        ws.add_data_validation(dv)
        dv.add(f"K2:K{n}")

    # -------------------------------------------------------------- saisies : Absences, Téléphonie, Audits
    def absences(self, lignes):
        ws = self.ws("Absences")
        self.entete(ws, 1, 1, ["FDVT", "Type", "Du", "Au", "Commentaire", "Jours", "Anomalie"], [8, 14, 11, 11, 30, 8, 24])
        ws.freeze_panes = "A2"
        for i, l in enumerate(lignes, 2):
            for j, v in enumerate(l, 1):
                ws.cell(i, j, v)
        n = CAP_ABS + 1
        for r in range(2, n + 1):
            for j, f in enumerate([None, None, DT, DT, None], 1):
                ws.cell(r, j).fill = F_SAISIE
                if f:
                    ws.cell(r, j).number_format = f
            self.put(ws, f"F{r}", f'=IF(A{r}="","",IF(B{r}=Abs_PER,D{r}-C{r}+1,NETWORKDAYS(C{r},D{r},Feries)))', NB)
            self.put(ws, f"G{r}", f'=IF(A{r}="","",TRIM(IF(ISNA(MATCH(A{r},R_FDVT,0)),"FDVT ","")&IF(ISNA(MATCH(B{r},R_TypeAbs,0)),"Type ","")&IF(N(D{r})<N(C{r}),"Au<Du ","")))')
        for nm, col in (("FDVT", "A"), ("Type", "B"), ("Du", "C"), ("Au", "D"), ("Anomalie", "G")):
            self.nom(f"AB_{nm}", "Absences", f"${col}$2:${col}${n}")
        for col, src in (("A", "=R_FDVT"), ("B", "=R_TypeAbs")):
            dv = DataValidation(type="list", formula1=src, allow_blank=True)
            ws.add_data_validation(dv)
            dv.add(f"{col}2:{col}{n}")

    def telephonie(self, lignes):
        ws = self.ws("Telephonie")
        self.entete(ws, 1, 1, ["Date", "FDVT", "Appels reçus", "Appels décrochés", "Appels émis", "Durée totale traitement (min)",
                               "Commandes prises au tél.", "Du mois", "Taux décroché", "Anomalie", "Zone"], [11, 8, 10, 10, 10, 14, 12, 8, 10, 22, 10])
        ws.freeze_panes = "A2"
        for i, l in enumerate(lignes, 2):
            for j, v in enumerate(l, 1):
                ws.cell(i, j, v)
        n = CAP_TEL + 1
        for r in range(2, n + 1):
            for j in range(1, 8):
                ws.cell(r, j).fill = F_SAISIE
            ws.cell(r, 1).number_format = DT
            self.put(ws, f"H{r}", f'=IF(A{r}="","",IF(AND(A{r}>=DebutMois,A{r}<DateSuivi),1,0))')
            self.put(ws, f"I{r}", f'=IF(OR(A{r}="",N(C{r})=0),"",D{r}/C{r})', PCT)
            self.put(ws, f"J{r}", f'=IF(A{r}="","",TRIM(IF(ISNA(MATCH(B{r},R_FDVT,0)),"FDVT ","")&IF(N(D{r})>N(C{r}),"Décrochés>reçus ","")&IF(AND(N(F{r})=0,N(D{r})+N(E{r})>0),"Durée vide ","")))')
            self.put(ws, f"K{r}", f'=IF(A{r}="","",IFERROR(INDEX(R_FDVTZone,MATCH(B{r},R_FDVT,0)),"?"))')
        for nm, col in (("Date", "A"), ("FDVT", "B"), ("Recus", "C"), ("Decroches", "D"), ("Emis", "E"), ("Duree", "F"),
                        ("Cmd", "G"), ("Mois", "H"), ("Anomalie", "J"), ("Zone", "K")):
            self.nom(f"T_{nm}", "Telephonie", f"${col}$2:${col}${n}")
        dv = DataValidation(type="list", formula1="=R_FDVT", allow_blank=True)
        ws.add_data_validation(dv)
        dv.add(f"B2:B{n}")

    def audits(self, lignes):
        ws = self.ws("Audit_Appels")
        crit = [f"C{k + 1} · {c[0]} (/{c[1]})" for k, c in enumerate(CRITERES)]
        self.entete(ws, 1, 1, ["Date", "FDVT", "Évaluateur", "Réf. appel"] + crit + ["Éliminatoire (Oui/Non)", "Commentaire",
                    "Total /100", "Note retenue", "Du mois", "Anomalie", "Zone"], [11, 8, 12, 12] + [11] * 8 + [12, 30, 9, 9, 7, 18, 10])
        ws.freeze_panes = "E2"
        for i, l in enumerate(lignes, 2):
            for j, v in enumerate(l, 1):
                ws.cell(i, j, v)
        n = CAP_AUDIT + 1
        for r in range(2, n + 1):
            for j in range(1, 15):
                ws.cell(r, j).fill = F_SAISIE
            ws.cell(r, 1).number_format = DT
            self.put(ws, f"O{r}", f'=IF(A{r}="","",SUM(E{r}:L{r}))', NB)
            self.put(ws, f"P{r}", f'=IF(A{r}="","",IF(M{r}="Oui",0,O{r}))', NB)
            self.put(ws, f"Q{r}", f'=IF(A{r}="","",IF(AND(A{r}>=DebutMois,A{r}<DateSuivi),1,0))')
            depasse = ",".join(f"N({L(5 + k)}{r})>Referentiel!$V${4 + k}" for k in range(8))
            self.put(ws, f"R{r}", f'=IF(A{r}="","",TRIM(IF(ISNA(MATCH(B{r},R_FDVT,0)),"FDVT ","")&IF(OR({depasse}),"Note>max ","")))')
            self.put(ws, f"S{r}", f'=IF(A{r}="","",IFERROR(INDEX(R_FDVTZone,MATCH(B{r},R_FDVT,0)),"?"))')
        for nm, col in (("Date", "A"), ("FDVT", "B"), ("Note", "P"), ("Mois", "Q"), ("Anomalie", "R"), ("Zone", "S")):
            self.nom(f"AU_{nm}", "Audit_Appels", f"${col}$2:${col}${n}")
        for k in range(8):
            self.nom(f"AU_C{k + 1}", "Audit_Appels", f"${L(5 + k)}$2:${L(5 + k)}${n}")
        for col, src in (("B", "=R_FDVT"), ("M", '"Oui,Non"')):
            dv = DataValidation(type="list", formula1=src, allow_blank=True)
            ws.add_data_validation(dv)
            dv.add(f"{col}2:{col}{n}")

    def fiche_audit(self):
        ws = self.ws("Fiche_Audit")
        self.titre(ws, "A1", "Fiche d'audit d'appel — plateforme téléphonique FDVT")
        for i, (lib, v) in enumerate([("Date", ""), ("FDVT (binôme)", ""), ("Téléconseiller", ""), ("Évaluateur", ""),
                                      ("Réf. appel / client", ""), ("Motif de l'appel", "")], 3):
            ws.cell(i, 1, lib).font = Font(bold=True)
            self.put(ws, f"B{i}", v, None, "saisie")
        self.entete(ws, 10, 1, ["Critère", "Ce qui est attendu", "Points max", "Note", "Observation"], [34, 52, 10, 10, 40])
        for k in range(8):
            r = 11 + k
            self.put(ws, f"A{r}", f"=Referentiel!U{4 + k}")
            self.put(ws, f"B{r}", f"=Referentiel!W{4 + k}")
            self.put(ws, f"C{r}", f"=Referentiel!V{4 + k}", NB)
            self.put(ws, f"D{r}", None, NB, "saisie")
            self.put(ws, f"E{r}", None, None, "saisie")
        self.put(ws, "A19", "Total", None, "total")
        self.put(ws, "C19", "=SUM(C11:C18)", NB, "total")
        self.put(ws, "D19", "=SUM(D11:D18)", NB, "total")
        ws["A21"] = "Éliminatoire (note = 0) :  ☐ impolitesse   ☐ fausse information (prix, délai, stock)   ☐ donnée client divulguée"
        ws["A23"] = "Point fort :"
        ws["A24"] = "Axe de progrès :"
        ws["A25"] = "Action convenue / échéance :"
        ws["A27"] = "Signatures : téléconseiller — FDV terrain — superviseur"
        for r in (21, 23, 24, 25, 27):
            ws[f"A{r}"].font = Font(bold=True)
        self.note(ws, "A29", "Saisir ensuite une ligne dans « Audit_Appels » (une colonne par critère, dans le même ordre).")
        ws.print_area = "A1:E29"

    # -------------------------------------------------------------- Objectifs
    def objectifs(self):
        ws = self.ws("Objectifs")
        self.titre(ws, "A1", "Objectifs du mois — objectif du pôle réparti par clés N-1 (cellules jaunes = clés)")
        ws["A3"], ws["A3"].font = "Objectif du pôle", Font(bold=True)
        self.put(ws, "B3", "=ObjectifPole", MAD)
        ws["C3"] = '=TEXT(MONTH(DebutMois),"00")&"/"&YEAR(DebutMois)'
        # Réseaux
        self.sous_titre(ws, "A5", "Axe réseau → DAS")
        self.entete(ws, 6, 1, ["Réseau", "DAS", "Clé N-1", "Objectif"], [26, 14, 12, 14])
        for k, (_, _, cle) in enumerate(RESEAUX):
            r = 7 + k
            lib, das = self.ref_reseau(k)
            self.put(ws, f"A{r}", f"={lib}")
            self.put(ws, f"B{r}", f"={das}")
            self.put(ws, f"C{r}", cle, PCT, "saisie")
            self.put(ws, f"D{r}", f"=C{r}*ObjectifPole", MAD)
        self.put(ws, "A14", "Total", None, "total")
        self.put(ws, "C14", "=SUM(C7:C13)", PCT, "total")
        self.put(ws, "D14", "=SUM(D7:D13)", MAD, "total")
        self.entete(ws, 16, 1, ["DAS", "Objectif", "Part"])
        for k in range(2):
            r = 17 + k
            self.put(ws, f"A{r}", f"=Referentiel!$A${4 + k}")
            self.put(ws, f"B{r}", f"=SUMIF($B$7:$B$13,A{r},$D$7:$D$13)", MAD)
            self.put(ws, f"C{r}", f'=IFERROR(B{r}/ObjectifPole,"")', PCT)
        self.nom("O_Res_Lib", "Objectifs", "$A$7:$A$13")
        self.nom("O_Res_Val", "Objectifs", "$D$7:$D$13")
        self.nom("O_DAS_Lib", "Objectifs", "$A$17:$A$18")
        self.nom("O_DAS_Val", "Objectifs", "$B$17:$B$18")
        # Zones
        self.sous_titre(ws, "F5", "Axe zone → FDVT")
        self.entete(ws, 6, 6, ["Zone", "Clé N-1", "Objectif (clé)", "Objectif retenu (Σ FDVT)"], [12, 10, 14, 16])
        for k, (_, _, cle) in enumerate(ZONES):
            r = 7 + k
            self.put(ws, f"F{r}", f"={self.ref_zone(k)}")
            self.put(ws, f"G{r}", cle, PCT, "saisie")
            self.put(ws, f"H{r}", f"=G{r}*ObjectifPole", MAD)
            self.put(ws, f"I{r}", f"=SUMIF($H$15:$H$26,F{r},$M$15:$M$26)", MAD)
        self.put(ws, "F10", "Total", None, "total")
        self.put(ws, "G10", "=SUM(G7:G9)", PCT, "total")
        self.put(ws, "H10", "=SUM(H7:H9)", MAD, "total")
        self.put(ws, "I10", "=SUM(I7:I9)", MAD, "total")
        self.entete(ws, 14, 6, ["FDVT", "FDV terrain", "Zone", "Clé N-1 dans la zone", "Objectif (clé)", "Taux de présence prévu",
                                "Objectif ajusté présence", "Objectif retenu"], [8, 14, 10, 12, 14, 12, 14, 14])
        for k, f in enumerate(FDVT):
            r = 15 + k
            code, nm, zone = self.ref_fdvt(k)
            self.put(ws, f"F{r}", f"={code}")
            self.put(ws, f"G{r}", f"={nm}")
            self.put(ws, f"H{r}", f"={zone}")
            self.put(ws, f"I{r}", f[4], PCT, "saisie")
            self.put(ws, f"J{r}", f"=I{r}*SUMIF($F$7:$F$9,H{r},$H$7:$H$9)", MAD)
            self.put(ws, f"K{r}", f'=IFERROR(INDEX(Presence_Synthese!$K$5:$K$16,MATCH(F{r},Presence_Synthese!$A$5:$A$16,0)),1)', PCT)
            self.put(ws, f"L{r}", f"=IFERROR(J{r}*K{r}/SUMPRODUCT($J$15:$J$26,$K$15:$K$26)*ObjectifPole,0)", MAD)
            self.put(ws, f"M{r}", f'=IF(AjustPresence="Oui",L{r},J{r})', MAD)
        self.put(ws, "F27", "Total", None, "total")
        for c, f in (("J", MAD), ("L", MAD), ("M", MAD)):
            self.put(ws, f"{c}27", f"=SUM({c}15:{c}26)", f, "total")
        self.nom("O_Zone_Lib", "Objectifs", "$F$7:$F$9")
        self.nom("O_Zone_Val", "Objectifs", "$I$7:$I$9")
        self.nom("O_FDVT_Lib", "Objectifs", "$F$15:$F$26")
        self.nom("O_FDVT_Val", "Objectifs", "$M$15:$M$26")
        # Catégories
        self.sous_titre(ws, "A21", "Catégories")
        self.entete(ws, 22, 1, ["Catégorie", "Clé N-1", "Objectif"])
        for k, (_, cle) in enumerate(CATEGORIES):
            r = 23 + k
            self.put(ws, f"A{r}", f"={self.ref_cat(k)}")
            self.put(ws, f"B{r}", cle, PCT, "saisie")
            self.put(ws, f"C{r}", f"=B{r}*ObjectifPole", MAD)
        self.put(ws, "A29", "Total", None, "total")
        self.put(ws, "B29", "=SUM(B23:B28)", PCT, "total")
        self.put(ws, "C29", "=SUM(C23:C28)", MAD, "total")
        self.nom("O_Cat_Lib", "Objectifs", "$A$23:$A$28")
        self.nom("O_Cat_Val", "Objectifs", "$C$23:$C$28")
        self.note(ws, "A31", "Clés N-1 = part de chaque entité dans le CA N-1 du même mois (à saisir). Ajustement présence : paramètre AjustPresence.")

    # -------------------------------------------------------------- Synthèse carnet
    def synthese_carnet(self):
        ws = self.ws("Synthese_Carnet")
        self.titre(ws, "A1", "Synthèse du carnet — volume, valeur, échu, distribution (carnet = statut « En carnet »)")
        ws["A2"] = '="Carnet au "&' + DTXT("DateSuivi") + '&" · échu = échéance dépassée"'
        cols = ["Libellé", "Rattachement", "Lignes", "Volume (qté)", "Valeur", "Échu valeur", "% échu", "Échu volume",
                "Ancienneté moy. échu (j)", "Échu > 3e tranche", "Part du carnet", "Part d'objectif", "Écart distribution (pts)"]
        larg = [26, 14, 8, 11, 14, 14, 8, 10, 11, 13, 10, 10, 11]
        ligne = 4
        axes = [
            ("DAS", "CC_DAS", [(f"=Referentiel!$A${4 + k}", None) for k in range(2)], "O_DAS_Lib", "O_DAS_Val"),
            ("Réseau", "CC_Reseau", [(f"={self.ref_reseau(k)[0]}", f"={self.ref_reseau(k)[1]}") for k in range(7)], "O_Res_Lib", "O_Res_Val"),
            ("Zone", "CC_Zone", [(f"={self.ref_zone(k)}", None) for k in range(3)], "O_Zone_Lib", "O_Zone_Val"),
            ("FDVT", "CC_FDVT", [(f"={self.ref_fdvt(k)[0]}", f"={self.ref_fdvt(k)[2]}") for k in range(12)], "O_FDVT_Lib", "O_FDVT_Val"),
            ("Catégorie", "CC_Cat", [(f"={self.ref_cat(k)}", None) for k in range(6)], "O_Cat_Lib", "O_Cat_Val"),
        ]
        for axe, crit, libs, olib, oval in axes:
            self.sous_titre(ws, f"A{ligne}", f"Par {axe}")
            self.entete(ws, ligne + 1, 1, cols, larg)
            d = ligne + 2
            for k, (lib, rat) in enumerate(libs):
                r = d + k
                c = f"{crit},$A{r}"
                self.put(ws, f"A{r}", lib)
                self.put(ws, f"B{r}", rat if rat else "")
                self.put(ws, f"C{r}", f"=COUNTIFS(CC_EnCarnet,1,{c})", NB)
                self.put(ws, f"D{r}", f"=SUMIFS(CC_Qte,CC_EnCarnet,1,{c})", NB)
                self.put(ws, f"E{r}", f"=SUMIFS(CC_Mt,CC_EnCarnet,1,{c})", MAD)
                self.put(ws, f"F{r}", f"=SUMIFS(CC_Mt,CC_Echu,1,{c})", MAD)
                self.put(ws, f"G{r}", f'=IFERROR(F{r}/E{r},"")', PCT)
                self.put(ws, f"H{r}", f"=SUMIFS(CC_Qte,CC_Echu,1,{c})", NB)
                self.put(ws, f"I{r}", f'=IFERROR(AVERAGEIFS(CC_Anc,CC_Echu,1,{c}),"")', DEC)
                self.put(ws, f"J{r}", f'=SUMIFS(CC_Mt,CC_Echu,1,CC_Tranche,"4",{c})', MAD)
                self.put(ws, f"K{r}", f'=IFERROR(E{r}/SUMIFS(CC_Mt,CC_EnCarnet,1),"")', PCT)
                self.put(ws, f"L{r}", f'=IFERROR(SUMIF({olib},$A{r},{oval})/ObjectifPole,"")', PCT)
                self.put(ws, f"M{r}", f'=IFERROR((K{r}-L{r})*100,"")', "+0.0;-0.0;0.0")
                self.pos[f"SC_{axe}_{k}"] = r
            t = d + len(libs)
            self.put(ws, f"A{t}", "Total", None, "total")
            for col in "CDEFHJ":
                self.put(ws, f"{col}{t}", f"=SUM({col}{d}:{col}{t - 1})", MAD if col in "EFJ" else NB, "total")
            self.put(ws, f"G{t}", f'=IFERROR(F{t}/E{t},"")', PCT, "total")
            self.put(ws, f"K{t}", f"=SUM(K{d}:K{t - 1})", PCT, "total")
            self.put(ws, f"L{t}", f"=SUM(L{d}:L{t - 1})", PCT, "total")
            ws.conditional_formatting.add(f"M{d}:M{t - 1}", CellIsRule(operator="lessThan", formula=["-2"], fill=F_ROUGE))
            ws.conditional_formatting.add(f"M{d}:M{t - 1}", CellIsRule(operator="greaterThan", formula=["2"], fill=F_ORANGE))
            self.pos[f"SC_{axe}_total"] = t
            self.pos[f"SC_{axe}_debut"] = d
            ligne = t + 2
        # Ancienneté de l'échu
        self.sous_titre(ws, f"A{ligne}", "Ancienneté de l'échu (pôle)")
        self.entete(ws, ligne + 1, 1, ["Tranche", "Bornes (j)", "Lignes", "Volume", "Valeur", "Part de l'échu"])
        bornes = ['="1 à "&TrancheAnc1', '=TrancheAnc1+1&" à "&TrancheAnc2', '=TrancheAnc2+1&" à "&TrancheAnc3', '="> "&TrancheAnc3']
        d = ligne + 2
        for k in range(4):
            r = d + k
            self.put(ws, f"A{r}", f"Tranche {k + 1}")
            self.put(ws, f"B{r}", bornes[k])
            self.put(ws, f"C{r}", f'=COUNTIFS(CC_Tranche,"{k + 1}")', NB)
            self.put(ws, f"D{r}", f'=SUMIFS(CC_Qte,CC_Tranche,"{k + 1}")', NB)
            self.put(ws, f"E{r}", f'=SUMIFS(CC_Mt,CC_Tranche,"{k + 1}")', MAD)
            self.put(ws, f"F{r}", f'=IFERROR(E{r}/SUM($E${d}:$E${d + 3}),"")', PCT)
        ligne = d + 5
        # Matrices
        for titre_m, lignes_m, crit_l, colonnes_m, crit_c in (
                ("Matrice zone × catégorie (valeur carnet)", [f"={self.ref_zone(k)}" for k in range(3)], "CC_Zone",
                 [f"={self.ref_cat(k)}" for k in range(6)], "CC_Cat"),
                ("Matrice réseau × zone (valeur carnet)", [f"={self.ref_reseau(k)[0]}" for k in range(7)], "CC_Reseau",
                 [f"={self.ref_zone(k)}" for k in range(3)], "CC_Zone")):
            self.sous_titre(ws, f"A{ligne}", titre_m)
            h = ligne + 1
            self.put(ws, f"A{h}", "", None, "total")
            for j, cf in enumerate(colonnes_m):
                self.put(ws, f"{L(2 + j)}{h}", cf, None, "total")
            self.put(ws, f"{L(2 + len(colonnes_m))}{h}", "Total", None, "total")
            for i, lf in enumerate(lignes_m):
                r = h + 1 + i
                self.put(ws, f"A{r}", lf, None, "total")
                for j in range(len(colonnes_m)):
                    cl = L(2 + j)
                    self.put(ws, f"{cl}{r}", f"=SUMIFS(CC_Mt,CC_EnCarnet,1,{crit_l},$A{r},{crit_c},{cl}${h})", MAD)
                self.put(ws, f"{L(2 + len(colonnes_m))}{r}", f"=SUM(B{r}:{L(1 + len(colonnes_m))}{r})", MAD, "total")
            rt = h + 1 + len(lignes_m)
            self.put(ws, f"A{rt}", "Total", None, "total")
            for j in range(len(colonnes_m) + 1):
                cl = L(2 + j)
                self.put(ws, f"{cl}{rt}", f"=SUM({cl}{h + 1}:{cl}{rt - 1})", MAD, "total")
            ws.conditional_formatting.add(f"B{h + 1}:{L(1 + len(colonnes_m))}{rt - 1}",
                                          FormulaRule(formula=[f"B{h + 1}=MAX($B${h + 1}:${L(1 + len(colonnes_m))}${rt - 1})"], fill=F_ORANGE))
            self.pos[f"MAT_{crit_l}_total"] = f"{L(2 + len(colonnes_m))}{rt}"
            ligne = rt + 2

    # -------------------------------------------------------------- Suivi journalier
    def suivi_journalier(self):
        ws = self.ws("Suivi_Journalier")
        self.titre(ws, "A1", "Suivi journalier de la prise de commande — attendu à date, réalisé, reste à faire, projection")
        ws["A2"] = '="Suivi au "&' + DTXT("DateSuivi") + '&" · "&JoursEcoules&" j ouvrés écoulés sur "&JoursMois&" · réalisé = commandes du mois jusqu\'à la veille, hors annulées"'
        cols = ["FDVT / Zone", "FDV terrain", "Zone", "Objectif mois", "Attendu à date", "Réalisé", "Écart", "% réalisation",
                "Reste à faire", "Objectif du jour recalculé", "Projection fin de mois", "% projection", "Statut", "Clé de tri"]
        self.entete(ws, 4, 1, cols, [12, 14, 10, 14, 14, 14, 13, 10, 14, 14, 14, 10, 12, 10])

        def ligne_kpi(r, crit, obj):
            self.put(ws, f"D{r}", obj, MAD)
            self.put(ws, f"E{r}", f'=IFERROR(D{r}*JoursEcoules/JoursMois,0)', MAD)
            self.put(ws, f"F{r}", f"=SUMIFS(CC_Mt,CC_Pris,1{crit})", MAD)
            self.put(ws, f"G{r}", f"=F{r}-E{r}", MAD)
            self.put(ws, f"H{r}", f'=IFERROR(F{r}/E{r},"")', PCT)
            self.put(ws, f"I{r}", f"=MAX(0,D{r}-F{r})", MAD)
            self.put(ws, f"J{r}", f'=IF(JoursRestants>0,I{r}/JoursRestants,0)', MAD)
            self.put(ws, f"K{r}", f'=IFERROR(F{r}/JoursEcoules*JoursMois,0)', MAD)
            self.put(ws, f"L{r}", f'=IFERROR(K{r}/D{r},"")', PCT)
            self.put(ws, f"M{r}", "=" + self.statut_ratio(f"H{r}"))

        for k in range(12):
            r = 5 + k
            code, nm, zone = self.ref_fdvt(k)
            self.put(ws, f"A{r}", f"={code}")
            self.put(ws, f"B{r}", f"={nm}")
            self.put(ws, f"C{r}", f"={zone}")
            ligne_kpi(r, f",CC_FDVT,$A{r}", f"=SUMIF(O_FDVT_Lib,$A{r},O_FDVT_Val)")
            self.put(ws, f"N{r}", f"=G{r}+ROW()/1000000", MAD)
        for k in range(3):
            r = 18 + k
            self.put(ws, f"A{r}", f"={self.ref_zone(k)}", None, "total")
            ligne_kpi(r, f",CC_Zone,$A{r}", f"=SUMIF(O_Zone_Lib,$A{r},O_Zone_Val)")
        self.put(ws, "A21", "PÔLE", None, "total")
        ligne_kpi(21, "", "=ObjectifPole")
        for c in "ABCDEFGHIJKLM":
            ws[f"{c}21"].font = Font(bold=True)
        self.statuts(ws, "M5:M21")
        self.pos["SJ_pole"] = 21
        # Grille jour par jour
        self.sous_titre(ws, "A23", "Grille jour par jour (pôle et zones)")
        g = ["Date", "Jour ouvré", "Objectif du jour", "Réalisé du jour"] + [f"Réalisé {z[0]}" for z in ZONES] + \
            ["Cumul objectif", "Cumul réalisé", "Écart cumulé", "Facturé du jour"]
        self.entete(ws, 24, 1, g)
        for k in range(3):
            ws.cell(24, 5 + k).value = f'="Réalisé "&{self.ref_zone(k)}'
        for i in range(31):
            r = 25 + i
            self.put(ws, f"A{r}", f'=IF(DebutMois+{i}<=FinMois,DebutMois+{i},"")', DT)
            self.put(ws, f"B{r}", f'=IF(A{r}="","",IF(NETWORKDAYS(A{r},A{r},Feries)=1,"Oui","Non"))')
            self.put(ws, f"C{r}", f'=IF(B{r}="Oui",IFERROR(ObjectifPole/JoursMois,0),0)', MAD)
            self.put(ws, f"D{r}", f'=IF(OR(A{r}="",A{r}>=DateSuivi),"",SUMIFS(CC_Mt,CC_Pris,1,CC_DateCmd,A{r}))', MAD)
            for k in range(3):
                cl = L(5 + k)
                self.put(ws, f"{cl}{r}", f'=IF($D{r}="","",SUMIFS(CC_Mt,CC_Pris,1,CC_DateCmd,$A{r},CC_Zone,{self.ref_zone(k)}))', MAD)
            self.put(ws, f"H{r}", f"=SUM($C$25:C{r})", MAD)
            self.put(ws, f"I{r}", f'=IF(D{r}="","",SUM($D$25:D{r}))', MAD)
            self.put(ws, f"J{r}", f'=IF(I{r}="","",I{r}-H{r})', MAD)
            self.put(ws, f"K{r}", f'=IF(OR(A{r}="",A{r}>=DateSuivi),"",SUMIFS(CC_Mt,CC_Statut,St_Facturee,CC_DateFact,A{r}))', MAD)
        ws.conditional_formatting.add("A25:K55", FormulaRule(formula=['$B25="Non"'], fill=PatternFill("solid", fgColor="F2F2F2")))
        ws.conditional_formatting.add("J25:J55", CellIsRule(operator="lessThan", formula=["0"], font=Font(color="C00000")))
        self.put(ws, "A56", "Total", None, "total")
        for c in "CDEFGK":
            self.put(ws, f"{c}56", f"=SUM({c}25:{c}55)", MAD, "total")

    # -------------------------------------------------------------- Rythme de saisie
    def rythme_saisie(self):
        ws = self.ws("Rythme_Saisie")
        self.titre(ws, "A1", "Rythme de saisie — délai, jour même, avant midi, après l'heure limite, régularité, score")
        ws["A2"] = '="Commandes du mois jusqu\'à la veille · heure limite "&TEXT(HOUR(HeureLimite),"00")&":"&TEXT(MINUTE(HeureLimite),"00")&" · régularité = jours avec saisie / jours ouvrés écoulés"'
        cols = ["FDVT / Zone", "FDV terrain", "Zone", "Lignes saisies", "Délai moyen (j ouvrés)", "% jour même", "% avant midi",
                "% après heure limite", "Jours avec saisie", "Régularité", "Score saisie /100"]
        self.entete(ws, 4, 1, cols, [12, 14, 10, 10, 11, 10, 10, 11, 10, 10, 11])

        def kpi(r, crit, jours):
            self.put(ws, f"D{r}", f"=COUNTIFS(CC_MoisCmd,1{crit})", NB)
            self.put(ws, f"E{r}", f'=IFERROR(AVERAGEIFS(CC_DelaiSaisie,CC_MoisCmd,1{crit}),"")', "0.00")
            self.put(ws, f"F{r}", f'=IFERROR(COUNTIFS(CC_MoisCmd,1,CC_JourMeme,1{crit})/D{r},"")', PCT)
            self.put(ws, f"G{r}", f'=IFERROR(COUNTIFS(CC_MoisCmd,1,CC_AvantMidi,1{crit})/D{r},"")', PCT)
            self.put(ws, f"H{r}", f'=IFERROR(COUNTIFS(CC_MoisCmd,1,CC_HorsLimite,1{crit})/D{r},"")', PCT)
            self.put(ws, f"I{r}", jours, NB)
            self.put(ws, f"J{r}", f'=IFERROR(MIN(1,I{r}/JoursEcoules),"")', PCT)
            self.put(ws, f"K{r}", f'=IF(D{r}=0,"",ROUND(100*(PoidsJourMeme*F{r}+PoidsAvantMidi*G{r}+PoidsRegularite*J{r}+PoidsHorsLimite*(1-H{r})),1))', DEC)

        for k in range(12):
            r = 5 + k
            code, nm, zone = self.ref_fdvt(k)
            self.put(ws, f"A{r}", f"={code}")
            self.put(ws, f"B{r}", f"={nm}")
            self.put(ws, f"C{r}", f"={zone}")
            kpi(r, f",CC_FDVT,$A{r}", f'=COUNTIF($D{40 + k}:$AH{40 + k},">0")')
        for k in range(3):
            r = 18 + k
            self.put(ws, f"A{r}", f"={self.ref_zone(k)}", None, "total")
            kpi(r, f",CC_Zone,$A{r}", f'=ROUND(AVERAGEIF($C$5:$C$16,$A{r},$I$5:$I$16),1)')
        self.put(ws, "A21", "PÔLE", None, "total")
        kpi(21, "", "=ROUND(AVERAGE($I$5:$I$16),1)")
        ws.conditional_formatting.add("K5:K21", CellIsRule(operator="greaterThanOrEqual", formula=["SeuilScoreVert"], fill=F_VERT))
        ws.conditional_formatting.add("K5:K21", CellIsRule(operator="lessThan", formula=["SeuilScoreOrange"], fill=F_ROUGE))
        # Répartition horaire
        self.sous_titre(ws, "A23", "Répartition horaire des saisies du mois (lignes)")
        self.entete(ws, 24, 1, ["Heure", "Pôle", "% pôle"] + [f"Z{k + 1}" for k in range(3)])
        for k in range(3):
            ws.cell(24, 4 + k).value = f"={self.ref_zone(k)}"
        for i, h in enumerate(range(7, 21)):
            r = 25 + i
            self.put(ws, f"A{r}", f"{h:02d}h-{h + 1:02d}h")
            crit = f'CC_MoisCmd,1,CC_Heure,">="&{h}/24,CC_Heure,"<"&{h + 1}/24'
            self.put(ws, f"B{r}", f"=COUNTIFS({crit})", NB)
            self.put(ws, f"C{r}", f'=IFERROR(B{r}/SUM($B$25:$B$38),"")', PCT)
            for k in range(3):
                self.put(ws, f"{L(4 + k)}{r}", f"=COUNTIFS({crit},CC_Zone,{L(4 + k)}$24)", NB)
        ws.conditional_formatting.add("C25:C38", FormulaRule(formula=["C25>=0.15"], fill=F_ORANGE))
        # Grille de régularité
        self.entete(ws, 39, 1, ["FDVT", "FDV terrain", "Zone"] + [""] * 31)
        for i in range(31):
            ws.cell(39, 4 + i).value = f'=IF(DebutMois+{i}<=FinMois,DAY(DebutMois+{i}),"")'
            ws.column_dimensions[L(4 + i)].width = max(ws.column_dimensions[L(4 + i)].width or 0, 4.5)
        for k in range(12):
            r = 40 + k
            code, nm, zone = self.ref_fdvt(k)
            self.put(ws, f"A{r}", f"={code}")
            self.put(ws, f"B{r}", f"={nm}")
            self.put(ws, f"C{r}", f"={zone}")
            for i in range(31):
                cl = L(4 + i)
                self.put(ws, f"{cl}{r}", f'=IF(OR(DebutMois+{i}>FinMois,DebutMois+{i}>DateVeille),"",COUNTIFS(CC_FDVT,$A{r},CC_JourSaisie,DebutMois+{i}))', NB)
        ws["A38"] = "Lignes saisies par jour (régularité)"
        ws["A38"].font = Font(bold=True, color=MARINE)
        ws.conditional_formatting.add("D40:AH51", CellIsRule(operator="greaterThan", formula=["0"], fill=F_VERT))

    # -------------------------------------------------------------- Cadence de facturation
    def cadence_facturation(self):
        ws = self.ws("Cadence_Facturation")
        self.titre(ws, "A1", "Cadence de facturation — facturé du jour et cumul face à la cible, délai commande → facture")
        ws["A2"] = '="Facturé du jour = factures du "&' + DTXT("DateVeille") + '&" · cible = objectif × "&TEXT(CibleFacturation,"0%")&" au prorata des jours écoulés · délai cible "&DelaiFactCible&" j ouvrés"'
        cols = ["FDVT / Zone", "FDV terrain", "Zone", "Cible facturation mois", "Cible à date", "Facturé du jour", "Facturé cumul",
                "% cible à date", "Écart", "Pris du mois", "Ratio facturé ÷ pris", "Délai moyen (j ouvrés)",
                "% dans le délai cible", "Statut"]
        self.entete(ws, 4, 1, cols, [12, 14, 10, 14, 14, 13, 14, 10, 13, 14, 10, 10, 10, 12])

        def kpi(r, crit, obj):
            self.put(ws, f"D{r}", f"={obj}*CibleFacturation", MAD)
            self.put(ws, f"E{r}", f"=IFERROR(D{r}*JoursEcoules/JoursMois,0)", MAD)
            self.put(ws, f"F{r}", f"=SUMIFS(CC_Mt,CC_FactVeille,1{crit})", MAD)
            self.put(ws, f"G{r}", f"=SUMIFS(CC_Mt,CC_FactMois,1{crit})", MAD)
            self.put(ws, f"H{r}", f'=IFERROR(G{r}/E{r},"")', PCT)
            self.put(ws, f"I{r}", f"=G{r}-E{r}", MAD)
            self.put(ws, f"J{r}", f"=SUMIFS(CC_Mt,CC_Pris,1{crit})", MAD)
            self.put(ws, f"K{r}", f'=IFERROR(G{r}/J{r},"")', PCT)
            self.put(ws, f"L{r}", f'=IFERROR(AVERAGEIFS(CC_DelaiFact,CC_FactMois,1{crit}),"")', "0.00")
            self.put(ws, f"M{r}", f'=IFERROR(COUNTIFS(CC_FactMois,1,CC_DansDelai,1{crit})/COUNTIFS(CC_FactMois,1{crit}),"")', PCT)
            self.put(ws, f"N{r}", "=" + self.statut_ratio(f"H{r}"))

        for k in range(12):
            r = 5 + k
            code, nm, zone = self.ref_fdvt(k)
            self.put(ws, f"A{r}", f"={code}")
            self.put(ws, f"B{r}", f"={nm}")
            self.put(ws, f"C{r}", f"={zone}")
            kpi(r, f",CC_FDVT,$A{r}", f"SUMIF(O_FDVT_Lib,$A{r},O_FDVT_Val)")
        for k in range(3):
            r = 18 + k
            self.put(ws, f"A{r}", f"={self.ref_zone(k)}", None, "total")
            kpi(r, f",CC_Zone,$A{r}", f"SUMIF(O_Zone_Lib,$A{r},O_Zone_Val)")
        self.put(ws, "A21", "PÔLE", None, "total")
        kpi(21, "", "ObjectifPole")
        self.statuts(ws, "N5:N21")
        ws.conditional_formatting.add("M5:M21", FormulaRule(formula=['AND(M5<>"",M5<0.8)'], fill=F_ROUGE))

    # -------------------------------------------------------------- Performance téléphonique
    def perf_telephonie(self):
        ws = self.ws("Perf_Telephonie")
        self.titre(ws, "A1", "Performance téléphonique et qualité d'appel (saisie : Telephonie, Audit_Appels ; fiche : Fiche_Audit)")
        ws["A2"] = '="Mois en cours jusqu\'à la veille · cibles : décroché "&TEXT(CibleDecroche,"0%")&", DMT "&CibleDMT&" min, "&CibleAppelsJour&" appels/jour, qualité "&CibleQualite'
        cols = ["FDVT / Zone", "FDV terrain", "Zone", "Jours renseignés", "Appels reçus", "Appels décrochés", "Taux décroché",
                "Appels émis", "Appels traités", "DMT", "Appels / jour", "Commandes au tél.", "Score opérationnel /100",
                "Audits du mois", "Note qualité /100", "Niveau de qualité"]
        self.entete(ws, 4, 1, cols, [12, 14, 10, 9, 10, 10, 10, 9, 10, 8, 9, 10, 11, 9, 10, 13])

        def kpi(r, crit_t, crit_a):
            self.put(ws, f"D{r}", f"=COUNTIFS(T_Mois,1{crit_t})", NB)
            self.put(ws, f"E{r}", f"=SUMIFS(T_Recus,T_Mois,1{crit_t})", NB)
            self.put(ws, f"F{r}", f"=SUMIFS(T_Decroches,T_Mois,1{crit_t})", NB)
            self.put(ws, f"G{r}", f'=IFERROR(F{r}/E{r},"")', PCT)
            self.put(ws, f"H{r}", f"=SUMIFS(T_Emis,T_Mois,1{crit_t})", NB)
            self.put(ws, f"I{r}", f"=F{r}+H{r}", NB)
            self.put(ws, f"J{r}", f'=IFERROR(SUMIFS(T_Duree,T_Mois,1{crit_t})/I{r}/1440,"")', MS)
            self.put(ws, f"K{r}", f'=IFERROR(I{r}/D{r},"")', DEC)
            self.put(ws, f"L{r}", f"=SUMIFS(T_Cmd,T_Mois,1{crit_t})", NB)
            self.put(ws, f"M{r}", f'=IF(I{r}=0,"",ROUND(100*(MIN(1,G{r}/CibleDecroche)+MIN(1,K{r}/CibleAppelsJour)+MIN(1,CibleDMT/(J{r}*1440)))/3,1))', DEC)
            self.put(ws, f"N{r}", f"=COUNTIFS(AU_Mois,1{crit_a})", NB)
            self.put(ws, f"O{r}", f'=IFERROR(AVERAGEIFS(AU_Note,AU_Mois,1{crit_a}),"")', DEC)
            self.put(ws, f"P{r}", f'=IF(N{r}=0,"Non audité",IF(O{r}>=90,"Excellent",IF(O{r}>=CibleQualite,"Conforme",IF(O{r}>=70,"À améliorer","Insuffisant"))))')

        for k in range(12):
            r = 5 + k
            code, nm, zone = self.ref_fdvt(k)
            self.put(ws, f"A{r}", f"={code}")
            self.put(ws, f"B{r}", f"={nm}")
            self.put(ws, f"C{r}", f"={zone}")
            kpi(r, f",T_FDVT,$A{r}", f",AU_FDVT,$A{r}")
        for k in range(3):
            r = 18 + k
            self.put(ws, f"A{r}", f"={self.ref_zone(k)}", None, "total")
            kpi(r, f",T_Zone,$A{r}", f",AU_Zone,$A{r}")
        self.put(ws, "A21", "PÔLE", None, "total")
        kpi(21, "", "")
        self.statuts(ws, "P5:P21")
        ws.conditional_formatting.add("G5:G21", FormulaRule(formula=['AND(G5<>"",G5<CibleDecroche)'], fill=F_ROUGE))
        ws.conditional_formatting.add("M5:M21", CellIsRule(operator="greaterThanOrEqual", formula=["SeuilScoreVert"], fill=F_VERT))
        ws.conditional_formatting.add("M5:M21", CellIsRule(operator="lessThan", formula=["SeuilScoreOrange"], fill=F_ROUGE))
        # Qualité par critère
        self.sous_titre(ws, "A23", "Qualité par critère (audits du mois, % des points max)")
        self.entete(ws, 24, 1, ["Critère", "Points max", "Pôle"] + ["", "", ""])
        for k in range(3):
            ws.cell(24, 4 + k).value = f"={self.ref_zone(k)}"
        for k in range(8):
            r = 25 + k
            self.put(ws, f"A{r}", f"=Referentiel!U{4 + k}")
            self.put(ws, f"B{r}", f"=Referentiel!V{4 + k}", NB)
            self.put(ws, f"C{r}", f'=IFERROR(AVERAGEIFS(AU_C{k + 1},AU_Mois,1)/B{r},"")', PCT)
            for z in range(3):
                cl = L(4 + z)
                self.put(ws, f"{cl}{r}", f'=IFERROR(AVERAGEIFS(AU_C{k + 1},AU_Mois,1,AU_Zone,{cl}$24)/$B{r},"")', PCT)
        ws.conditional_formatting.add("C25:F32", FormulaRule(formula=['AND(C25<>"",C25<0.75)'], fill=F_ROUGE))
        ws.conditional_formatting.add("C25:F32", FormulaRule(formula=['AND(C25<>"",C25>=0.9)'], fill=F_VERT))

    # -------------------------------------------------------------- Planning et présence
    def planning(self):
        ws = self.ws("Planning_Mois")
        self.titre(ws, "A1", "Planning du mois — C congé · A absence · M maladie · R récupération · P permanence · · non ouvré")
        ws["A2"] = '="Mois de "&TEXT(MONTH(DebutMois),"00")&"/"&YEAR(DebutMois)&" · effectif présent par zone comparé à l\'effectif minimal (Referentiel)"'
        self.entete(ws, 4, 1, ["FDVT", "FDV terrain", "Zone"] + [""] * 31, [8, 14, 10])
        for i in range(31):
            cl = L(4 + i)
            ws.column_dimensions[cl].width = 4.2
            c = ws[f"{cl}4"]
            c.value = f'=IF(DebutMois+{i}<=FinMois,DebutMois+{i},"")'
            c.number_format = "dd"
            self.put(ws, f"{cl}5", f'=IF({cl}4="","",MID("LMMJVSD",WEEKDAY({cl}4,2),1))')
        codes = {t: f"Referentiel!$S${4 + k}" for k, (t, _) in enumerate(TYPES_ABS)}
        for k in range(12):
            r = 6 + k
            code, nm, zone = self.ref_fdvt(k)
            self.put(ws, f"A{r}", f"={code}")
            self.put(ws, f"B{r}", f"={nm}")
            self.put(ws, f"C{r}", f"={zone}")
            for i in range(31):
                cl = L(4 + i)
                d = f"{cl}$4"

                def cnt(t):
                    return f'COUNTIFS(AB_FDVT,$A{r},AB_Type,{ABS_NOM[t]},AB_Du,"<="&{d},AB_Au,">="&{d})>0'
                f = (f'=IF({d}="","",IF({cnt("Maladie")},{codes["Maladie"]},IF({cnt("Congé")},{codes["Congé"]},'
                     f'IF({cnt("Absence")},{codes["Absence"]},IF({cnt("Récupération")},{codes["Récupération"]},'
                     f'IF({cnt("Permanence")},{codes["Permanence"]},IF(NETWORKDAYS({d},{d},Feries)=0,"·","")))))))')
                self.put(ws, f"{cl}{r}", f)
                ws[f"{cl}{r}"].alignment = Alignment(horizontal="center")
        self.sous_titre(ws, "A19", "Effectif présent (jours ouvrés)")
        for k in range(3):
            r = 20 + k
            self.put(ws, f"A{r}", f"={self.ref_zone(k)}", None, "total")
            self.put(ws, f"B{r}", "minimum :", None, "total")
            self.put(ws, f"C{r}", f"=Referentiel!$G${4 + k}", NB, "total")
            for i in range(31):
                cl = L(4 + i)
                self.put(ws, f"{cl}{r}", f'=IF({cl}$4="","",IF(NETWORKDAYS({cl}$4,{cl}$4,Feries)=0,"",COUNTIF($C$6:$C$17,$A{r})-COUNTIFS($C$6:$C$17,$A{r},{cl}$6:{cl}$17,"?*")+COUNTIFS($C$6:$C$17,$A{r},{cl}$6:{cl}$17,Referentiel!$S$8)))', NB)
        self.put(ws, "A23", "Alerte", None, "total")
        for i in range(31):
            cl = L(4 + i)
            self.put(ws, f"{cl}23", f'=IF({cl}20="","",IF(OR({cl}20<$C$20,{cl}21<$C$21,{cl}22<$C$22),"!",""))')
        ws.conditional_formatting.add("D20:AH22", FormulaRule(formula=['AND(D20<>"",D20<$C20)'], fill=F_ROUGE))
        ws.conditional_formatting.add("D23:AH23", CellIsRule(operator="equal", formula=['"!"'], fill=F_ROUGE))
        for code, fill in (("C", "BDD7EE"), ("A", "F8CBAD"), ("M", "FFC7CE"), ("R", "E2EFDA"), ("P", "FFE699"), ("·", "D9D9D9")):
            ws.conditional_formatting.add("D6:AH17", CellIsRule(operator="equal", formula=[f'"{code}"'], fill=PatternFill("solid", fgColor=fill)))
        ws.conditional_formatting.add("D4:AH17", FormulaRule(formula=["D$4=DateSuivi"], border=Border(left=Side(style="medium", color=MARINE), right=Side(style="medium", color=MARINE))))
        ws.freeze_panes = "D6"

    def presence(self):
        ws = self.ws("Presence_Synthese")
        self.titre(ws, "A1", "Synthèse de présence du mois — absences par type, taux de présence, équité des permanences")
        cols = ["FDVT", "FDV terrain", "Zone", "Jours ouvrés", "Congés", "Absences", "Maladie", "Récupération", "Jours absents",
                "Jours présents", "Taux de présence", "Permanences", "Écart à la moyenne", "Équité"]
        self.entete(ws, 4, 1, cols, [8, 14, 10, 9, 8, 9, 8, 11, 9, 9, 10, 11, 11, 13])
        for k in range(12):
            r = 5 + k
            p = 6 + k
            code, nm, zone = self.ref_fdvt(k)
            self.put(ws, f"A{r}", f"={code}")
            self.put(ws, f"B{r}", f"={nm}")
            self.put(ws, f"C{r}", f"={zone}")
            self.put(ws, f"D{r}", "=JoursMois", NB)
            for j, t in enumerate(["Congé", "Absence", "Maladie", "Récupération"]):
                cl = L(5 + j)
                self.put(ws, f"{cl}{r}", f"=COUNTIF(Planning_Mois!$D${p}:$AH${p},Referentiel!$S${4 + j})", NB)
            self.put(ws, f"I{r}", f"=SUM(E{r}:H{r})", NB)
            self.put(ws, f"J{r}", f"=D{r}-I{r}", NB)
            self.put(ws, f"K{r}", f'=IFERROR(J{r}/D{r},1)', PCT)
            self.put(ws, f"L{r}", f"=COUNTIF(Planning_Mois!$D${p}:$AH${p},Referentiel!$S$8)", NB)
            self.put(ws, f"M{r}", f"=L{r}-AVERAGE($L$5:$L$16)", "+0.0;-0.0;0.0")
            self.put(ws, f"N{r}", f'=IF(ABS(M{r})>EcartEquiteMax,"À rééquilibrer","OK")')
        self.put(ws, "A17", "Total", None, "total")
        for c in "DEFGHIJL":
            self.put(ws, f"{c}17", f"=SUM({c}5:{c}16)", NB, "total")
        self.put(ws, "K17", '=IFERROR(J17/D17,"")', PCT, "total")
        self.statuts(ws, "N5:N16")
        self.sous_titre(ws, "A19", "Par zone")
        self.entete(ws, 20, 1, ["Zone", "FDVT", "Effectif min", "Effectif moyen présent", "Jours sous le minimum",
                                "Taux de présence", "Permanences", "Statut"])
        for k in range(3):
            r = 21 + k
            pr = 20 + k
            self.put(ws, f"A{r}", f"={self.ref_zone(k)}")
            self.put(ws, f"B{r}", f"=COUNTIF($C$5:$C$16,A{r})", NB)
            self.put(ws, f"C{r}", f"=Referentiel!$G${4 + k}", NB)
            self.put(ws, f"D{r}", f'=IFERROR(AVERAGE(Planning_Mois!$D${pr}:$AH${pr}),"")', DEC)
            self.put(ws, f"E{r}", f'=COUNTIF(Planning_Mois!$D${pr}:$AH${pr},"<"&C{r})', NB)
            self.put(ws, f"F{r}", f'=IFERROR(SUMIF($C$5:$C$16,A{r},$J$5:$J$16)/SUMIF($C$5:$C$16,A{r},$D$5:$D$16),"")', PCT)
            self.put(ws, f"G{r}", f"=SUMIF($C$5:$C$16,A{r},$L$5:$L$16)", NB)
            self.put(ws, f"H{r}", f'=IF(E{r}>0,"Sous effectif","OK")')
        self.statuts(ws, "H21:H23")

    # -------------------------------------------------------------- Scorecard
    def scorecard(self):
        ws = self.ws("Scorecard")
        self.titre(ws, "A1", "Scorecard — six composants pondérés (poids : Parametres), rang et statut")
        ws["A2"] = '="Poids : commercial "&P_Commercial&" · carnet "&P_Carnet&" · saisie "&P_Saisie&" · facturation "&P_Facturation&" · opérationnel "&P_Operationnel&" · qualité "&P_Qualite&" — composant vide = poids redistribué"'
        cols = ["FDVT / Zone", "FDV terrain", "Zone", "Commercial", "Carnet", "Saisie", "Facturation", "Opérationnel", "Qualité",
                "Score global /100", "Rang", "Statut"]
        self.entete(ws, 4, 1, cols, [12, 14, 10, 11, 9, 9, 11, 12, 9, 11, 7, 12])
        sc0 = self.pos["SC_FDVT_debut"]
        for k in range(12):
            r = 5 + k
            s = 5 + k  # même ordre de lignes dans Suivi_Journalier, Rythme, Cadence, Perf
            code, nm, zone = self.ref_fdvt(k)
            self.put(ws, f"A{r}", f"={code}")
            self.put(ws, f"B{r}", f"={nm}")
            self.put(ws, f"C{r}", f"={zone}")
            self.put(ws, f"D{r}", f'=IF(Suivi_Journalier!H{s}="","",ROUND(MIN(100,100*Suivi_Journalier!H{s}),1))', DEC)
            self.put(ws, f"E{r}", f'=IF(Synthese_Carnet!E{sc0 + k}=0,IF(Suivi_Journalier!F{s}=0,"",100),ROUND(100*(1-Synthese_Carnet!G{sc0 + k}),1))', DEC)
            self.put(ws, f"F{r}", f"=Rythme_Saisie!K{s}", DEC)
            self.put(ws, f"G{r}", f'=IF(Cadence_Facturation!H{s}="","",ROUND(50*MIN(1,Cadence_Facturation!H{s})+50*N(Cadence_Facturation!M{s}),1))', DEC)
            self.put(ws, f"H{r}", f"=Perf_Telephonie!M{s}", DEC)
            self.put(ws, f"I{r}", f'=IF(Perf_Telephonie!N{s}=0,"",Perf_Telephonie!O{s})', DEC)
        for k in range(3):
            r = 18 + k
            self.put(ws, f"A{r}", f"={self.ref_zone(k)}", None, "total")
            for c in "DEFGHI":
                self.put(ws, f"{c}{r}", f'=IFERROR(ROUND(AVERAGEIF($C$5:$C$16,$A{r},{c}$5:{c}$16),1),"")', DEC)
        self.put(ws, "A21", "PÔLE", None, "total")
        for c in "DEFGHI":
            self.put(ws, f"{c}21", f'=IFERROR(ROUND(AVERAGE({c}5:{c}16),1),"")', DEC)
        poids = [("D", "P_Commercial"), ("E", "P_Carnet"), ("F", "P_Saisie"), ("G", "P_Facturation"), ("H", "P_Operationnel"), ("I", "P_Qualite")]
        for r in list(range(5, 17)) + [18, 19, 20, 21]:
            num = "+".join(f"N({c}{r})*{p}" for c, p in poids)
            den = "+".join(f'({c}{r}<>"")*{p}' for c, p in poids)
            self.put(ws, f"J{r}", f'=IFERROR(ROUND(({num})/({den}),1),"")', DEC)
            self.put(ws, f"L{r}", f'=IF(J{r}="","",IF(J{r}>=SeuilScoreVert,"Performant",IF(J{r}>=SeuilScoreOrange,"À suivre","Prioritaire")))')
        for r in range(5, 17):
            self.put(ws, f"K{r}", f'=IF(J{r}="","",RANK(J{r},$J$5:$J$16))', NB)
            self.put(ws, f"M{r}", f'=IF(J{r}="","",J{r}+ROW()/1000000)', DEC)
        for r in range(18, 21):
            self.put(ws, f"K{r}", f'=IF(J{r}="","",RANK(J{r},$J$18:$J$20))', NB)
        ws["M4"] = "Clé de tri"
        self.statuts(ws, "L5:L21")
        ws.conditional_formatting.add("D5:I21", FormulaRule(formula=['AND(D5<>"",D5<SeuilScoreOrange)'], fill=F_ROUGE))
        ws.conditional_formatting.add("D5:I21", FormulaRule(formula=['AND(D5<>"",D5>=SeuilScoreVert)'], fill=F_VERT))
        self.note(ws, "A23", "Commercial = réalisé / attendu à date (plafonné à 100) · Carnet = 100 × (1 − part échue) · Saisie = score Rythme_Saisie · "
                             "Facturation = 50 × % cible à date (plafonné) + 50 × % facturé dans le délai · Opérationnel = score Perf_Telephonie · "
                             "Qualité = note moyenne des audits du mois. Zones = moyenne de leurs FDVT.")

    # -------------------------------------------------------------- Contrôles
    def controles(self):
        ws = self.ws("Controles")
        self.titre(ws, "A1", "Contrôles — à zéro avant toute lecture des chiffres")
        self.entete(ws, 4, 1, ["Contrôle", "Valeur A", "Valeur B", "Écart", "Statut"], [62, 16, 16, 14, 12])
        p = self.pos
        sc = lambda axe: f"Synthese_Carnet!E{p[f'SC_{axe}_total']}"
        lignes = [
            ("Carnet : total direct = Σ par DAS", "=SUMIFS(CC_Mt,CC_EnCarnet,1)", f"={sc('DAS')}"),
            ("Carnet : total direct = Σ par réseau", "=SUMIFS(CC_Mt,CC_EnCarnet,1)", f"={sc('Réseau')}"),
            ("Carnet : total direct = Σ par zone", "=SUMIFS(CC_Mt,CC_EnCarnet,1)", f"={sc('Zone')}"),
            ("Carnet : total direct = Σ par FDVT", "=SUMIFS(CC_Mt,CC_EnCarnet,1)", f"={sc('FDVT')}"),
            ("Carnet : total direct = Σ par catégorie", "=SUMIFS(CC_Mt,CC_EnCarnet,1)", f"={sc('Catégorie')}"),
            ("Carnet : matrice zone × catégorie = total", "=SUMIFS(CC_Mt,CC_EnCarnet,1)", f"=Synthese_Carnet!{p['MAT_CC_Zone_total']}"),
            ("Carnet : matrice réseau × zone = total", "=SUMIFS(CC_Mt,CC_EnCarnet,1)", f"=Synthese_Carnet!{p['MAT_CC_Reseau_total']}"),
            ("Objectifs : clés réseaux = 100 %", "=Objectifs!C14", "=1"),
            ("Objectifs : clés zones = 100 %", "=Objectifs!G10", "=1"),
            ("Objectifs : clés catégories = 100 %", "=Objectifs!B29", "=1"),
        ]
        for k in range(3):
            lignes.append((f"Objectifs : clés FDVT de la zone {k + 1} = 100 %",
                           f"=SUMIF(Objectifs!$H$15:$H$26,{self.ref_zone(k)},Objectifs!$I$15:$I$26)", "=1"))
        lignes += [
            ("Objectifs : Σ FDVT retenus = objectif du pôle", "=Objectifs!M27", "=ObjectifPole"),
            ("Objectifs : Σ réseaux = objectif du pôle", "=Objectifs!D14", "=ObjectifPole"),
            ("Objectifs : Σ catégories = objectif du pôle", "=Objectifs!C29", "=ObjectifPole"),
            ("Prise : Σ FDVT = pôle", "=SUM(Suivi_Journalier!F5:F16)", "=Suivi_Journalier!F21"),
            ("Prise : Σ zones = pôle", "=SUM(Suivi_Journalier!F18:F20)", "=Suivi_Journalier!F21"),
            ("Prise : grille jour par jour = pôle", "=Suivi_Journalier!D56", "=Suivi_Journalier!F21"),
            ("Facturation : Σ FDVT = pôle", "=SUM(Cadence_Facturation!G5:G16)", "=Cadence_Facturation!G21"),
            ("Facturation : grille jour par jour = cumul du mois", "=Suivi_Journalier!K56", "=Cadence_Facturation!G21"),
            ("Carnet_Cmd : lignes en anomalie (colonne Anomalie)", '=COUNTIF(CC_Anomalie,"?*")', "=0"),
            ("Carnet_Cmd : FDVT ou réseau non reconnu (« ? »)", '=COUNTIF(CC_DAS,"?")+COUNTIF(CC_Zone,"?")', "=0"),
            (f"Carnet_Cmd : capacité ({CAP_CARNET} lignes) atteinte", f'=COUNTA(Carnet_Cmd!A2:A{CAP_CARNET + 1})', f"={CAP_CARNET - 1}"),
            ("Absences : lignes en anomalie", '=COUNTIF(AB_Anomalie,"?*")', "=0"),
            ("Telephonie : lignes en anomalie", '=COUNTIF(T_Anomalie,"?*")', "=0"),
            ("Audit_Appels : lignes en anomalie", '=COUNTIF(AU_Anomalie,"?*")', "=0"),
            ("Paramètres : objectif du pôle renseigné", '=IF(N(ObjectifPole)>0,0,1)', "=0"),
        ]
        for i, (lib, a, b) in enumerate(lignes, 5):
            fmt = PCT if "100 %" in lib else NB
            ws.cell(i, 1, lib).border = BORD
            self.put(ws, f"B{i}", a, fmt)
            self.put(ws, f"C{i}", b, fmt)
            if "capacité" in lib:
                self.put(ws, f"D{i}", f"=MAX(0,B{i}-C{i})", NB)
            else:
                self.put(ws, f"D{i}", f"=ROUND(B{i}-C{i},4)", fmt)
            self.put(ws, f"E{i}", f'=IF(D{i}=0,"OK","À corriger")')
        fin = 4 + len(lignes)
        self.statuts(ws, f"E5:E{fin}")
        ws["A3"] = "Contrôles à corriger :"
        ws["A3"].font = Font(bold=True, size=12)
        self.put(ws, "B3", f'=COUNTIF(E5:E{fin},"À corriger")', NB)
        ws["B3"].font = Font(bold=True, size=14)
        ws.conditional_formatting.add("B3", CellIsRule(operator="equal", formula=["0"], fill=F_VERT))
        ws.conditional_formatting.add("B3", CellIsRule(operator="greaterThan", formula=["0"], fill=F_ROUGE))
        self.nom("CtrlTotal", "Controles", "$B$3")
        self.note(ws, f"A{fin + 2}", "Détail des anomalies : filtrer la colonne « Anomalie » de Carnet_Cmd, Absences, Telephonie et Audit_Appels.")

    # -------------------------------------------------------------- Brief matinal
    def brief(self):
        ws = self.wb.create_sheet("Brief_Matinal", 1)
        ws.sheet_view.showGridLines = False
        for c, w in zip("ABCDEFGH", [30, 16, 16, 16, 4, 30, 16, 16]):
            ws.column_dimensions[c].width = w
        self.titre(ws, "A1", "Brief matinal — plateforme téléphonique FDVT", 16)
        ws["A2"] = '="Suivi du "&' + JOUR("DateSuivi") + '&" "&' + DTXT("DateSuivi") + '&" · données jusqu\'au "&' + DTXT("DateVeille") + '&" · "&JoursEcoules&"/"&JoursMois&" j ouvrés écoulés"'
        ws["A3"] = '=IF(CtrlTotal=0,"✔ Contrôles à zéro : chiffres lisibles","⚠ "&CtrlTotal&" contrôle(s) à corriger avant lecture — voir onglet Controles")'
        ws["A3"].font = Font(bold=True, size=12)
        ws.conditional_formatting.add("A3", FormulaRule(formula=["CtrlTotal=0"], fill=F_VERT))
        ws.conditional_formatting.add("A3", FormulaRule(formula=["CtrlTotal>0"], fill=F_ROUGE))
        sj, cf, rs, pt = "Suivi_Journalier", "Cadence_Facturation", "Rythme_Saisie", "Perf_Telephonie"

        def bloc(ligne, col, titre, items):
            c1, c2 = col, L(ws[f"{col}1"].column + 1)
            self.sous_titre(ws, f"{c1}{ligne}", titre)
            for i, (lib, f, fmt) in enumerate(items, 1):
                r = ligne + i
                ws[f"{c1}{r}"] = lib
                ws[f"{c1}{r}"].border = BORD
                self.put(ws, f"{c2}{r}", f, fmt)
            return ligne + len(items) + 2

        g = bloc(5, "A", "Prise de commande (pôle)", [
            ("Objectif du mois", f"={sj}!D21", MAD), ("Attendu à date", f"={sj}!E21", MAD), ("Réalisé", f"={sj}!F21", MAD),
            ("Écart", f"={sj}!G21", MAD), ("% réalisation", f"={sj}!H21", PCT), ("Statut", f"={sj}!M21", None),
            ("Reste à faire", f"={sj}!I21", MAD), ("Objectif du jour recalculé", f"={sj}!J21", MAD),
            ("Projection fin de mois", f"={sj}!K21", MAD), ("% projection", f"={sj}!L21", PCT)])
        sct = self.pos["SC_DAS_total"]
        d = bloc(5, "F", "Carnet de commandes", [
            ("Carnet (valeur)", f"=Synthese_Carnet!E{sct}", MAD), ("Carnet (volume)", f"=Synthese_Carnet!D{sct}", NB),
            ("Échu (valeur)", f"=Synthese_Carnet!F{sct}", MAD), ("% échu", f"=Synthese_Carnet!G{sct}", PCT),
            ("Échu au-delà de la 3e tranche", f"=Synthese_Carnet!J{sct}", MAD),
            ("Ancienneté moyenne de l'échu (j)", f"=IFERROR(AVERAGEIFS(CC_Anc,CC_Echu,1),\"\")", DEC)])
        d = bloc(d, "F", "Facturation", [
            ("Facturé du jour (veille)", f"={cf}!F21", MAD), ("Facturé cumul du mois", f"={cf}!G21", MAD),
            ("Cible à date", f"={cf}!E21", MAD), ("% cible à date", f"={cf}!H21", PCT),
            ("Ratio facturé ÷ pris", f"={cf}!K21", PCT), ("% facturé dans le délai", f"={cf}!M21", PCT)])
        g = bloc(g, "A", "Saisie, téléphonie, qualité", [
            ("% saisie le jour même", f"={rs}!F21", PCT), ("% saisie avant midi", f"={rs}!G21", PCT),
            ("% saisie après l'heure limite", f"={rs}!H21", PCT), ("Score saisie", f"={rs}!K21", DEC),
            ("Taux de décroché", f"={pt}!G21", PCT), ("DMT", f"={pt}!J21", MS), ("Appels / jour / binôme", f"={pt}!K21", DEC),
            ("Audits du mois · note", f'={pt}!N21&" · "&IF({pt}!O21="","—",FIXED({pt}!O21,1))', None)])
        # Présence aujourd'hui
        self.sous_titre(ws, f"F{d}", "Présence aujourd'hui par zone")
        self.entete(ws, d + 1, 6, ["Zone", "Présents", "Minimum"])
        for k in range(3):
            r = d + 2 + k
            self.put(ws, f"F{r}", f"={self.ref_zone(k)}")
            self.put(ws, f"G{r}", f'=IFERROR(INDEX(Planning_Mois!$D${20 + k}:$AH${20 + k},MATCH(DateSuivi,Planning_Mois!$D$4:$AH$4,0)),"")', NB)
            self.put(ws, f"H{r}", f"=Referentiel!$G${4 + k}", NB)
        ws.conditional_formatting.add(f"G{d + 2}:G{d + 4}", FormulaRule(formula=[f'AND(G{d + 2}<>"",G{d + 2}<H{d + 2})'], fill=F_ROUGE))
        d += 6
        # Zones
        self.sous_titre(ws, f"A{g}", "Prise de commande par zone")
        self.entete(ws, g + 1, 1, ["Zone", "Réalisé", "% réalisation", "Statut"])
        for k in range(3):
            r = g + 2 + k
            self.put(ws, f"A{r}", f"={sj}!A{18 + k}")
            self.put(ws, f"B{r}", f"={sj}!F{18 + k}", MAD)
            self.put(ws, f"C{r}", f"={sj}!H{18 + k}", PCT)
            self.put(ws, f"D{r}", f"={sj}!M{18 + k}")
        self.statuts(ws, f"D{g + 2}:D{g + 4}")
        g += 6
        # Top / flop
        for titre_t, fn, col in (("3 FDVT les plus en retard (écart à date)", "SMALL", "A"), ("3 FDVT les plus en avance", "LARGE", "F")):
            rr = max(g, d)
            self.sous_titre(ws, f"{col}{rr}", titre_t)
            c2, c3 = L(ws[f"{col}1"].column + 1), L(ws[f"{col}1"].column + 2)
            for k in range(3):
                r = rr + 1 + k
                m = f"MATCH({fn}({sj}!$N$5:$N$16,{k + 1}),{sj}!$N$5:$N$16,0)"
                self.put(ws, f"{col}{r}", f'=IF({sj}!$F$21=0,"",IFERROR(INDEX({sj}!$A$5:$A$16,{m})&" · "&INDEX({sj}!$B$5:$B$16,{m}),""))')
                self.put(ws, f"{c2}{r}", f'=IF({sj}!$F$21=0,"",IFERROR(INDEX({sj}!$G$5:$G$16,{m}),""))', MAD)
                self.put(ws, f"{c3}{r}", f'=IF({sj}!$F$21=0,"",IFERROR(INDEX({sj}!$H$5:$H$16,{m}),""))', PCT)
        rr = max(g, d) + 5
        for titre_t, fn, col in (("Scorecard : 3 premiers", "LARGE", "A"), ("Scorecard : 3 prioritaires", "SMALL", "F")):
            self.sous_titre(ws, f"{col}{rr}", titre_t)
            c2, c3 = L(ws[f"{col}1"].column + 1), L(ws[f"{col}1"].column + 2)
            for k in range(3):
                r = rr + 1 + k
                m = f"MATCH({fn}(Scorecard!$M$5:$M$16,{k + 1}),Scorecard!$M$5:$M$16,0)"
                self.put(ws, f"{col}{r}", f'=IFERROR(INDEX(Scorecard!$A$5:$A$16,{m})&" · "&INDEX(Scorecard!$B$5:$B$16,{m}),"")')
                self.put(ws, f"{c2}{r}", f'=IFERROR(INDEX(Scorecard!$J$5:$J$16,{m}),"")', DEC)
                self.put(ws, f"{c3}{r}", f'=IFERROR(INDEX(Scorecard!$L$5:$L$16,{m}),"")')
            self.statuts(ws, f"{c3}{rr + 1}:{c3}{rr + 3}")
        self.statuts(ws, "B11")
        rr += 5
        self.sous_titre(ws, f"A{rr}", "Alertes du jour")
        alertes = [
            '=IF(CtrlTotal>0,"• "&CtrlTotal&" contrôle(s) à corriger (Controles)","")',
            f'=IF(Suivi_Journalier!M21="En retard","• Pôle en retard : écart "&FIXED(Suivi_Journalier!G21,0)&" MAD — objectif du jour "&FIXED(Suivi_Journalier!J21,0)&" MAD","")',
            f'=IF(COUNTIF(Suivi_Journalier!M5:M16,"En retard")>0,"• "&COUNTIF(Suivi_Journalier!M5:M16,"En retard")&" FDVT en retard sur l\'objectif à date","")',
            f'=IF(Synthese_Carnet!J{sct}>0,"• Échu ancien (> "&TrancheAnc3&" j) : "&FIXED(Synthese_Carnet!J{sct},0)&" MAD à relancer","")',
            f'=IF(OR(AND(G{d - 4}<>"",G{d - 4}<H{d - 4}),AND(G{d - 3}<>"",G{d - 3}<H{d - 3}),AND(G{d - 2}<>"",G{d - 2}<H{d - 2})),"• Zone sous l\'effectif minimal aujourd\'hui (Planning_Mois)","")',
            '=IF(COUNTIF(Presence_Synthese!N5:N16,"À rééquilibrer")>0,"• Permanences à rééquilibrer (Presence_Synthese)","")',
            f'=IF(AND({cf}!M21<>"",{cf}!M21<0.8),"• Facturation : moins de 80 % des factures dans le délai cible","")',
        ]
        for i, f in enumerate(alertes, 1):
            ws[f"A{rr + i}"] = f
            ws[f"A{rr + i}"].font = Font(color="C00000", bold=True)
        ws.print_area = f"A1:H{rr + len(alertes)}"

    # -------------------------------------------------------------- Lisez-moi
    def lisez_moi(self):
        ws = self.wb.active
        ws.title = "Lisez-moi"
        ws.sheet_view.showGridLines = False
        ws.column_dimensions["A"].width = 24
        ws.column_dimensions["B"].width = 130
        self.titre(ws, "A1", "Pilotage de la plateforme téléphonique – FDVT (binômes FDV terrain + téléphonie)", 16)
        version = ("VERSION DÉMONSTRATION : toutes les données sont fictives (octobre à novembre 2026, date de suivi figée au 26/11/2026)."
                   if self.demo else "VERSION VIERGE : date de suivi = aujourd'hui (Parametres!DateSuivi), coller les données réelles.")
        ws["A2"] = version
        ws["A2"].font = Font(bold=True, color="C00000")
        lignes = [
            ("Objectif", "Un seul classeur pour suivre chaque matin le carnet de commandes et sa distribution, l'objectif journalier de prise de commande, "
                         "le rythme de saisie, la cadence de facturation, la performance téléphonique et la qualité d'appel, la présence de l'équipe, et en tirer un scorecard."),
            ("Routine du matin", "1) Coller l'extraction du carnet dans « Carnet_Cmd » (colonnes A à L). 2) Saisir la veille dans « Telephonie », les absences et audits nouveaux. "
                                 "3) Vérifier « Controles » (à zéro). 4) Lire « Brief_Matinal ». 5) Détailler dans les onglets de synthèse."),
            ("Hiérarchie", "1 pôle → 2 DAS → 7 réseaux ; 3 zones → 12 binômes FDVT. Chaque commande porte un FDVT (donc une zone), un réseau (donc un DAS) et une catégorie. "
                           "Renommer les libellés dans « Referentiel »."),
            ("Carnet_Cmd", "A N° cmd · B date cmd · C date-heure de saisie · D date d'échéance · E client · F réseau · G FDVT · H catégorie · I qté · J montant HT · "
                           "K statut (En carnet / Facturée / Annulée) · L date facture. Colonnes M à AE calculées."),
            ("Synthese_Carnet", "Carnet en volume et valeur, dont échu (ancienneté), par DAS, réseau, zone, FDVT et catégorie ; distribution = part du carnet "
                                "et écart à la part d'objectif ; matrices zone × catégorie et réseau × zone."),
            ("Objectifs", "Objectif du pôle réparti par clés N-1 sur deux axes : réseau → DAS et zone → FDVT, plus les catégories. Ajustement à la présence (paramètre AjustPresence)."),
            ("Suivi_Journalier", "Attendu à date, réalisé, écart, reste à faire, objectif du jour recalculé, projection de fin de mois, statut ; par FDVT, zone, pôle, et grille jour par jour."),
            ("Rythme_Saisie", "Délai de saisie, part saisie le jour même, avant midi, après l'heure limite, régularité, score ; répartition horaire ; grille des saisies par jour."),
            ("Cadence_Facturation", "Facturé du jour et cumul face à la cible, délai commande → facture, part facturée dans le délai cible, ratio facturé ÷ pris ; par FDVT et zone."),
            ("Perf_Telephonie", "Décroché, DMT, appels par jour, score opérationnel ; audits du mois et niveau de qualité, qualité par critère "
                                "(fiche : « Fiche_Audit », saisie : « Audit_Appels », saisie quotidienne : « Telephonie »)."),
            ("Planning_Mois / Presence_Synthese", "Congés, absences, maladies, récupérations, permanences par jour (saisie : « Absences ») ; effectif minimal par zone ; équité des permanences."),
            ("Scorecard", "Six composants pondérés (commercial, carnet, saisie, facturation, opérationnel, qualité), rang et statut par FDVT et par zone."),
            ("Controles", "Totaux croisés (carnet, objectifs, prise, facturation) et anomalies de saisie. À zéro avant toute lecture des chiffres."),
            ("Couleurs", "Fond jaune = saisie. Fond gris = calcul. Texte bleu = paramètre. Ne pas écraser les formules."),
            ("Hypothèses à valider", "Cibles, pondérations et seuils (Parametres) ; libellés des DAS / réseaux / catégories / critères d'audit ; définition de l'échu "
                                     "(échéance dépassée et statut « En carnet ») ; jours ouvrés = lundi à vendredi hors fériés saisis ; réalisé = jusqu'à la veille."),
            ("Capacités", f"Carnet : {CAP_CARNET} lignes ; absences : {CAP_ABS} ; téléphonie : {CAP_TEL} ; audits : {CAP_AUDIT} ; 12 FDVT ; 7 réseaux ; 3 zones ; 2 DAS ; "
                          "6 catégories (structure figée)."),
            ("Coworker M", "Le rapport détaillé appel par appel d'un export du standard se fait avec scripts/kpi_plateforme.py (onglet « Pour_Telephonie » à recopier ici)."),
        ]
        for i, (a, b) in enumerate(lignes, 4):
            ws.cell(i, 1, a).font = Font(bold=True, color=MARINE)
            ws.cell(i, 2, b).alignment = Alignment(wrap_text=True, vertical="top")
            ws.cell(i, 1).alignment = Alignment(vertical="top", wrap_text=True)
            ws.row_dimensions[i].height = 32

    # -------------------------------------------------------------- assemblage
    def construire(self, data):
        self.lisez_moi()
        self.parametres()
        self.referentiel()
        self.carnet(data.get("carnet", []))
        self.absences(data.get("absences", []))
        self.telephonie(data.get("telephonie", []))
        self.audits(data.get("audits", []))
        self.fiche_audit()
        self.objectifs()
        self.synthese_carnet()
        self.suivi_journalier()
        self.rythme_saisie()
        self.cadence_facturation()
        self.perf_telephonie()
        self.planning()
        self.presence()
        self.scorecard()
        self.controles()
        self.brief()
        ordre = ["Lisez-moi", "Brief_Matinal", "Controles", "Synthese_Carnet", "Objectifs", "Suivi_Journalier", "Rythme_Saisie",
                 "Cadence_Facturation", "Perf_Telephonie", "Scorecard", "Planning_Mois", "Presence_Synthese", "Carnet_Cmd",
                 "Telephonie", "Absences", "Audit_Appels", "Fiche_Audit", "Referentiel", "Parametres"]
        self.wb._sheets = [self.wb[n] for n in ordre]
        couleurs = {"Brief_Matinal": "C00000", "Controles": "C00000", "Carnet_Cmd": "FFC000", "Telephonie": "FFC000",
                    "Absences": "FFC000", "Audit_Appels": "FFC000", "Referentiel": "1F4E9E", "Parametres": "1F4E9E"}
        for n, c in couleurs.items():
            self.wb[n].sheet_properties.tabColor = c
        self.wb.active = 1
        self.wb.calculation.fullCalcOnLoad = True


# ------------------------------------------------------------------ données de démonstration
def ouvres(d0, d1, feries=FERIES):
    d = d0
    while d <= d1:
        if d.weekday() < 5 and d not in feries:
            yield d
        d += timedelta(days=1)


def ajout_ouvres(d, n):
    while n > 0:
        d += timedelta(days=1)
        if d.weekday() < 5 and d not in FERIES:
            n -= 1
    return d


def donnees_demo():
    rnd = random.Random(2611)
    suivi = date(2026, 11, 26)
    perf = {f[0]: v for f, v in zip(FDVT, [1.12, 1.02, 0.95, 0.80, 1.05, 0.98, 0.90, 0.85, 1.15, 1.00, 0.93, 0.88])}
    rigueur = {f[0]: v for f, v in zip(FDVT, [0.92, 0.85, 0.80, 0.60, 0.88, 0.78, 0.75, 0.70, 0.95, 0.82, 0.76, 0.65])}
    zone_cle = {z: c for z, _, c in ZONES}
    absents = {("F03", d) for d in ouvres(date(2026, 11, 9), date(2026, 11, 13))} | \
              {("F07", d) for d in ouvres(date(2026, 11, 23), date(2026, 11, 27))} | \
              {("F05", date(2026, 11, 2)), ("F05", date(2026, 11, 3)), ("F06", date(2026, 11, 24)), ("F06", date(2026, 11, 25)),
               ("F12", date(2026, 11, 20)), ("F01", date(2026, 11, 27)), ("F08", date(2026, 11, 26))}
    carnet, n = [], 0
    for d in ouvres(date(2026, 10, 1), date(2026, 11, 25)):
        for code, _, _, zone, cle in FDVT:
            if (code, d) in absents:
                continue
            obj_jour = 12_000_000 * zone_cle[zone] * cle / 19
            cible = obj_jour * perf[code] * rnd.uniform(0.6, 1.4) * 0.8
            cmd = 0
            while cible > 0:
                n += 1
                cmd += 1
                num = f"C{d:%y%m%d}{code[1:]}{cmd:02d}"
                cat = rnd.choices([c for c, _ in CATEGORIES], [c for _, c in CATEGORIES])[0]
                res = rnd.choices([r for r, _, _ in RESEAUX], [c for _, _, c in RESEAUX])[0]
                pu = {"MATELAS": 2600, "SOMMIERS & BASES": 1500, "LITS & TÊTES DE LIT": 3200, "SALONS & CANAPÉS": 6800,
                      "LINGE & OREILLERS": 250, "MOUSSE & INDUSTRIEL": 900}[cat]
                qte = max(1, int(rnd.expovariate(1 / 5)))
                mt = round(qte * pu * rnd.uniform(0.85, 1.15), 2)
                cible -= mt
                # saisie
                x = rnd.random()
                if x < rigueur[code]:
                    js = d
                elif x < rigueur[code] + (1 - rigueur[code]) * 0.75:
                    js = ajout_ouvres(d, 1)
                else:
                    js = ajout_ouvres(d, 2)
                h = rnd.triangular(8.5, 18.5, 10.5 if rnd.random() < rigueur[code] else 16.5)
                saisie = datetime.combine(js, time(int(h), int((h % 1) * 60)))
                ech = d + timedelta(days=rnd.randint(5, 20))
                delai = rnd.choices([1, 2, 3, 4, 6, 9], [30, 28, 18, 10, 8, 6])[0] + (1 if rigueur[code] < 0.7 else 0)
                fact = ajout_ouvres(max(d, js), delai)
                bloque = rnd.random() < 0.03
                if rnd.random() < 0.02:
                    statut, df = "Annulée", None
                elif fact < suivi and not bloque:
                    statut, df = "Facturée", fact
                else:
                    statut, df = "En carnet", None
                carnet.append([num, d, saisie, ech, f"CL{rnd.randint(1, 420):04d}", res, code, cat, qte, mt, statut, df])
    # anomalies volontaires (onglet Controles)
    carnet[5][5] = "GROSSISTE"
    carnet[40][9] = 0
    carnet[77][10], carnet[77][11] = "Facturée", None
    absences = [["F03", "Congé", date(2026, 11, 9), date(2026, 11, 13), "Congé annuel"],
                ["F07", "Congé", date(2026, 11, 23), date(2026, 11, 27), "Congé annuel"],
                ["F05", "Maladie", date(2026, 11, 2), date(2026, 11, 3), "Certificat"],
                ["F06", "Maladie", date(2026, 11, 24), date(2026, 11, 25), "Certificat"],
                ["F12", "Absence", date(2026, 11, 20), date(2026, 11, 20), "Non justifiée"],
                ["F01", "Récupération", date(2026, 11, 27), date(2026, 11, 27), "Récupération samedi"],
                ["F08", "Absence", date(2026, 11, 26), date(2026, 11, 26), "Rendez-vous"],
                ["F10", "Congé", date(2026, 10, 12), date(2026, 10, 16), "Congé annuel"],
                ["F09", "Congé", date(2026, 12, 21), date(2026, 12, 31), "Congé fin d'année"]]
    samedis = [date(2026, 11, 7), date(2026, 11, 14), date(2026, 11, 21), date(2026, 11, 28)]
    tour = [["F01", "F05", "F09"], ["F02", "F06", "F10"], ["F01", "F08", "F11"], ["F04", "F05", "F12"]]
    for s, equipe in zip(samedis, tour):
        for c in equipe:
            absences.append([c, "Permanence", s, s, "Permanence samedi"])
    absences.append(["F09", "Permanence", date(2026, 11, 18), date(2026, 11, 18), "Permanence jour férié"])
    tel = []
    for d in ouvres(date(2026, 11, 2), date(2026, 11, 25)):
        for code, *_ in FDVT:
            if (code, d) in absents:
                continue
            rec = rnd.randint(24, 44)
            dec = int(rec * min(0.98, rnd.gauss(0.70 + 0.24 * rigueur[code], 0.03)))
            emis = rnd.randint(4, 14)
            dmt = rnd.gauss(4.2 + (1.2 - perf[code]) * 3, 0.4)
            tel.append([d, code, rec, dec, emis, round((dec + emis) * dmt, 1), rnd.randint(2, 7)])
    tel.append([date(2026, 11, 12), "F02", 20, 24, 5, 90, 3])  # anomalie : décrochés > reçus
    audits = []
    for code, *_ in FDVT:
        q = 0.75 + 0.25 * rigueur[code]
        for _ in range(rnd.randint(2, 4)):
            d = rnd.choice(list(ouvres(date(2026, 10, 1), date(2026, 11, 25))))
            notes = [max(0, min(m, round(m * rnd.uniform(q - 0.12, min(1, q + 0.1))))) for _, m, _ in CRITERES]
            elim = "Oui" if (code == "F04" and d.month == 11 and not any(a[1] == "F04" and a[12] == "Oui" for a in audits)) else "Non"
            audits.append([d, code, "Superviseur", f"APP-{rnd.randint(1000, 9999)}"] + notes + [elim, ""])
    audits.sort(key=lambda a: a[0])
    return {"carnet": carnet, "absences": absences, "telephonie": tel, "audits": audits}


def generer():
    SORTIE_VIERGE.parent.mkdir(parents=True, exist_ok=True)
    SORTIE_DEMO.parent.mkdir(parents=True, exist_ok=True)
    c = Classeur(demo=False)
    c.construire({})
    c.wb.save(SORTIE_VIERGE)
    data = donnees_demo()
    c = Classeur(demo=True)
    c.construire(data)
    c.wb.save(SORTIE_DEMO)
    return {k: len(v) for k, v in data.items()}


if __name__ == "__main__":
    print("Lignes démo :", generer())
    print("OK :", SORTIE_VIERGE.relative_to(RACINE), "et", SORTIE_DEMO.relative_to(RACINE))
