"""Coworker M — calcul des KPI de la plateforme téléphonique Richbond.

Lit l'export d'appels du standard (Excel ou CSV, onglet et ligne d'en-tête détectés seuls),
en option le classeur « Pilotage_Plateforme_FDVT.xlsx » (référentiel FDVT / téléconseillers, cibles)
et l'export du carnet de commandes. Produit un rapport Excel mis en forme, dont l'onglet
« Pour_Telephonie » à recopier dans l'onglet Telephonie du classeur.

Usage :
  python kpi_plateforme.py --appels Appels.xlsx [--classeur Pilotage_Plateforme_FDVT.xlsx]
                           [--carnet RUN.xlsx] [--du 2026-11-01 --au 2026-11-30]
                           [--sortie Rapport_KPI.xlsx]
"""
from __future__ import annotations

import argparse
import math
import re
import unicodedata
from datetime import date, datetime, time, timedelta
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------- paramètres
MARINE = "13233B"
VERT, ORANGE, ROUGE = "C6EFCE", "FFEB9C", "FFC7CE"
RESEAUX = {
    "ARTISANS ET INDUSTRIELS": "REVENTE", "CLASSIQUE": "REVENTE", "MODERNE": "REVENTE",
    "EXPERT DU SOMMEIL": "RETAIL", "HESTIA SOFA": "RETAIL", "SHOWROOM": "RETAIL",
    "SITE HESTIA": "RETAIL", "SITE INTERNET": "RETAIL",
}
# KPI, sens, objectif, alerte, poids scorecard, format  (s = secondes, % = ratio, n = nombre)
OBJECTIFS_DEFAUT = [
    ("Taux de décroché", "↑", 0.90, 0.85, 0, "%"),
    ("Niveau de service 20 s", "↑", 0.80, 0.70, 0, "%"),
    ("Taux d'abandon", "↓", 0.08, 0.12, 0, "%"),
    ("DMT", "↓", 360, 420, 15, "s"),
    ("DMA", "↓", 30, 60, 0, "s"),
    ("Résolution 1er appel", "↑", 0.75, 0.65, 20, "%"),
    ("Appels / heure", "↑", 6, 5, 20, "n"),
    ("Taux d'occupation", "↑", 0.75, 0.65, 0, "%"),
    ("Adhérence planning", "↑", 0.92, 0.85, 10, "%"),
    ("Note qualité", "↑", 85, 75, 25, "n"),
    ("Absentéisme", "↓", 0.04, 0.06, 10, "%"),
]
SYNONYMES = {
    "date": ["date", "date appel", "jour", "date heure", "horodatage", "debut appel"],
    "heure": ["heure", "heure appel", "heure debut", "debut"],
    "conseiller": ["conseiller", "agent", "operateur", "matricule", "nom agent", "utilisateur"],
    "statut": ["statut", "etat", "resultat", "issue", "statut appel"],
    "sens": ["sens", "direction", "type appel", "entrant sortant"],
    "attente": ["attente", "temps attente", "attente s", "duree attente", "temps file"],
    "conversation": ["conversation", "duree conversation", "temps de parole", "duree", "duree appel", "talk"],
    "post": ["post appel", "post-appel", "acw", "wrap up", "temps post appel"],
    "reseau": ["reseau", "canal", "reseau client"],
    "zone": ["zone", "region"],
    "motif": ["motif", "motif appel", "qualification", "categorie", "raison"],
    "resolu": ["resolu", "resolution", "resolu 1er appel", "fcr"],
    "id": ["id", "id appel", "n appel", "numero appel", "call id"],
    "client": ["client", "telephone", "numero client", "appelant", "ani"],
}
OBLIGATOIRES = ["date", "statut", "attente"]


def norm(x) -> str:
    s = unicodedata.normalize("NFKD", str(x)).encode("ascii", "ignore").decode().lower()
    return re.sub(r"[^a-z0-9]+", " ", s).strip()


# ---------------------------------------------------------------- lecture
def lire_brut(chemin: Path, mots: list[str]) -> pd.DataFrame:
    """Lit le premier onglet contenant une ligne d'en-tête qui cite au moins 2 mots-clés."""
    if chemin.suffix.lower() in (".csv", ".txt"):
        brut = {"csv": pd.read_csv(chemin, header=None, sep=None, engine="python", dtype=object)}
    else:
        brut = pd.read_excel(chemin, header=None, sheet_name=None, dtype=object)
    for _, df in brut.items():
        for i in range(min(30, len(df))):
            cellules = [norm(v) for v in df.iloc[i].tolist() if pd.notna(v)]
            if sum(any(m == c or m in c.split() for c in cellules) for m in mots) >= 2:
                out = df.iloc[i + 1:].copy()
                out.columns = [str(v).strip() if pd.notna(v) else f"col{j}" for j, v in enumerate(df.iloc[i])]
                out = out.dropna(how="all")
                out["__ligne_excel"] = out.index + 1
                return out.reset_index(drop=True)
    raise SystemExit(f"En-tête introuvable dans {chemin.name}")


def mapper(df: pd.DataFrame) -> dict[str, str]:
    cols = {norm(c): c for c in df.columns}
    res = {}
    for cle, syn in SYNONYMES.items():
        for s in syn:
            if s in cols:
                res[cle] = cols[s]
                break
        else:
            for s in syn:
                trouve = [c for n, c in cols.items() if n.startswith(s)]
                if trouve:
                    res[cle] = trouve[0]
                    break
    return res


def secondes(v) -> float:
    if v is None or (isinstance(v, float) and math.isnan(v)) or v is pd.NaT:
        return float("nan")
    if isinstance(v, (int, float)):
        return float(v) * 86400 if 0 < v < 1 else float(v)  # fraction de jour Excel
    if isinstance(v, timedelta):
        return v.total_seconds()
    if isinstance(v, time):
        return v.hour * 3600 + v.minute * 60 + v.second
    if isinstance(v, datetime):
        return v.hour * 3600 + v.minute * 60 + v.second
    s = str(v).strip().replace(",", ".")
    if re.fullmatch(r"\d+(\.\d+)?", s):
        return float(s)
    p = [float(x) for x in s.split(":") if x != ""]
    if len(p) == 3:
        return p[0] * 3600 + p[1] * 60 + p[2]
    if len(p) == 2:
        return p[0] * 60 + p[1]
    return float("nan")


def classe_statut(v) -> str:
    n = norm(v)
    if any(k in n for k in ("abandon", "perdu", "raccroch", "lost", "non repondu", "manque")):
        return "Abandonné"
    if any(k in n for k in ("decroch", "repondu", "answer", "traite", "pris", "connecte")):
        return "Décroché"
    if any(k in n for k in ("debord", "transfer", "messagerie", "rappel")):
        return "Dissuadé/transféré"
    return "Inconnu"


def lire_appels(chemin: Path) -> tuple[pd.DataFrame, list[str]]:
    mots = [s for v in SYNONYMES.values() for s in v]
    brut = lire_brut(chemin, mots)
    m = mapper(brut)
    manquantes = [c for c in OBLIGATOIRES if c not in m]
    if manquantes:
        raise SystemExit(f"Colonnes obligatoires absentes : {manquantes}. Colonnes lues : {list(brut.columns)}")
    a = pd.DataFrame({"ligne_source": brut["__ligne_excel"].values})
    dt = pd.to_datetime(brut[m["date"]], errors="coerce", dayfirst=True)
    a["date"] = dt.dt.normalize()
    if "heure" in m:
        sec = brut[m["heure"]].map(secondes)
    else:
        sec = dt.dt.hour * 3600 + dt.dt.minute * 60
    a["heure_s"] = sec
    a["creneau"] = sec.map(lambda s: "" if pd.isna(s) else f"{int(s // 1800) // 2:02d}:{'30' if int(s // 1800) % 2 else '00'}")
    a["conseiller"] = brut[m["conseiller"]].astype(str).str.strip() if "conseiller" in m else ""
    a["statut_brut"] = brut[m["statut"]]
    a["statut"] = brut[m["statut"]].map(classe_statut)
    a["sens"] = brut[m["sens"]].map(lambda v: "Sortant" if "sort" in norm(v) or "out" in norm(v) else "Entrant") if "sens" in m else "Entrant"
    for k in ("attente", "conversation", "post"):
        a[k] = brut[m[k]].map(secondes) if k in m else float("nan")
    a["traitement"] = a["conversation"].fillna(0) + a["post"].fillna(0)
    for k in ("reseau", "zone", "motif", "id", "client"):
        a[k] = brut[m[k]].astype(str).str.strip().str.upper().replace({"NAN": ""}) if k in m else ""
    if "resolu" in m:
        a["resolu"] = brut[m["resolu"]].map(lambda v: None if pd.isna(v) else norm(v) in ("o", "oui", "1", "true", "vrai", "y", "yes"))
    else:
        a["resolu"] = None
    info = [f"{k} ← « {v} »" for k, v in m.items()]
    return a, info


def lire_suivi(chemin: Path | None) -> dict[str, pd.DataFrame]:
    if not chemin or not chemin.exists():
        return {}
    feuilles = pd.read_excel(chemin, sheet_name=None, header=None)
    res = {}
    for k, v in feuilles.items():
        cle = norm(k).replace(" ", "_")
        if cle == "referentiel":  # classeur FDVT : table FDVT en colonnes I à L, en-tête ligne 3
            t = v.iloc[3:, 8:12].dropna(how="all")
            t.columns = ["Matricule", "FDV", "Nom", "Zone"]
            res["conseillers"] = t
        elif cle == "parametres":  # classeur FDVT : Paramètre / Valeur à partir de la ligne 4
            vals = dict(zip(v.iloc[3:, 0], v.iloc[3:, 1]))
            cibles = []
            for kpi_, nom, f in (("Taux de décroché", "CibleDecroche", 1), ("DMT", "CibleDMT", 60), ("Note qualité", "CibleQualite", 1)):
                if pd.notna(vals.get(nom)):
                    cibles.append({"KPI": kpi_, "Objectif": float(vals[nom]) * f})
            res["objectifs"] = pd.DataFrame(cibles)
        else:
            t = v.copy()
            t.columns = [str(c) for c in t.iloc[0]]
            res[cle] = t.iloc[1:].dropna(how="all")
    return res


def objectifs(suivi: dict) -> pd.DataFrame:
    o = pd.DataFrame(OBJECTIFS_DEFAUT, columns=["KPI", "Sens", "Objectif", "Alerte", "Poids", "Format"])
    t = suivi.get("objectifs")
    if t is not None and {"KPI", "Objectif"}.issubset(t.columns):
        for _, r in t.iterrows():
            masque = o["KPI"].str.lower() == str(r["KPI"]).strip().lower()
            for c in ("Sens", "Objectif", "Alerte", "Poids"):
                if c in t.columns and pd.notna(r.get(c)) and masque.any():
                    o.loc[masque, c] = r[c]
    return o.set_index("KPI")


# ---------------------------------------------------------------- calculs
def kpi(a: pd.DataFrame) -> dict:
    e = a[a["sens"] == "Entrant"]
    recus = len(e)
    dec = e[e["statut"] == "Décroché"]
    ab = e[(e["statut"] == "Abandonné") & (e["attente"].fillna(0) > 5)]
    r = {
        "Appels reçus": recus,
        "Appels décrochés": len(dec),
        "Appels abandonnés": len(ab),
        "Appels émis": int((a["sens"] == "Sortant").sum()),
        "Taux de décroché": len(dec) / recus if recus else None,
        "Niveau de service 20 s": (dec["attente"] <= 20).sum() / recus if recus else None,
        "Taux d'abandon": len(ab) / recus if recus else None,
        "DMT": (dec["conversation"].fillna(0) + dec["attente"].fillna(0) + dec["post"].fillna(0)).mean() if len(dec) else None,
        "DMA": dec["attente"].mean() if len(dec) else None,
    }
    res = dec["resolu"].dropna()
    r["Résolution 1er appel"] = res.mean() if len(res) else None
    return r


def statut(nom: str, val, obj: pd.DataFrame) -> str:
    if val is None or (isinstance(val, float) and math.isnan(val)) or nom not in obj.index:
        return ""
    o = obj.loc[nom]
    if o["Sens"] == "↑":
        return "Atteint" if val >= o["Objectif"] else ("À surveiller" if val >= o["Alerte"] else "Alerte")
    return "Atteint" if val <= o["Objectif"] else ("À surveiller" if val <= o["Alerte"] else "Alerte")


def table_kpi(a: pd.DataFrame, cle: str) -> pd.DataFrame:
    lignes = []
    for v, g in a.groupby(cle, dropna=False):
        lignes.append({cle.capitalize(): v if v != "" else "(vide)", **kpi(g)})
    return pd.DataFrame(lignes)


def temps_par_conseiller(suivi: dict, du, au) -> pd.DataFrame:
    t = suivi.get("temps_logue")
    if t is None or t.empty:
        return pd.DataFrame()
    t = t.copy()
    t["Date"] = pd.to_datetime(t["Date"], errors="coerce")
    t = t[(t["Date"] >= du) & (t["Date"] <= au)]
    g = t.groupby("Matricule")[["Heures_Planifiees", "Heures_Loguees", "Heures_Conformes", "Heures_Occupees"]].sum(min_count=1)
    return g


def scorecards(a, suivi, obj, du, au) -> pd.DataFrame:
    cons = suivi.get("conseillers")
    noms = {}
    if cons is not None and not cons.empty:
        for _, r in cons.iterrows():
            noms[str(r["Matricule"]).strip().upper()] = str(r["Matricule"]).strip()
            noms[str(r.get("Nom", "")).strip().upper()] = str(r["Matricule"]).strip()
    a = a.copy()
    a["matricule"] = a["conseiller"].str.upper().map(lambda x: noms.get(x, x))
    a = a[a["matricule"].astype(str).str.strip().ne("") & a["statut"].eq("Décroché")]
    temps = temps_par_conseiller(suivi, du, au)
    audits = suivi.get("audits")
    absences = suivi.get("absences")
    lignes = []
    for mat, g in a.groupby("matricule"):
        k = kpi(g.assign(sens="Entrant"))
        ligne = {"Matricule": mat, "Appels traités": len(g), "DMT": k["DMT"], "Résolution 1er appel": k["Résolution 1er appel"]}
        if mat in temps.index:
            tt = temps.loc[mat]
            ligne["Appels / heure"] = len(g) / tt["Heures_Loguees"] if tt["Heures_Loguees"] else None
            ligne["Taux d'occupation"] = tt["Heures_Occupees"] / tt["Heures_Loguees"] if tt["Heures_Loguees"] else None
            ligne["Adhérence planning"] = tt["Heures_Conformes"] / tt["Heures_Planifiees"] if tt["Heures_Planifiees"] else None
            if absences is not None and not absences.empty:
                ab = absences.assign(Date=pd.to_datetime(absences["Date"], errors="coerce"))
                ab = ab[(ab["Matricule"].astype(str) == mat) & (ab["Date"] >= du) & (ab["Date"] <= au)]
                ligne["Absentéisme"] = ab["Heures"].sum() / tt["Heures_Planifiees"] if tt["Heures_Planifiees"] else None
        if audits is not None and not audits.empty:
            au_ = audits.assign(Date=pd.to_datetime(audits["Date"], errors="coerce"))
            au_ = au_[(au_["Matricule"].astype(str) == mat) & (au_["Date"] >= du) & (au_["Date"] <= au)]
            if len(au_):
                notes = au_.apply(lambda r: 0 if norm(r.get("Eliminatoire", "")) in ("o", "oui") else r["Note"], axis=1)
                ligne["Note qualité"] = notes.mean()
                ligne["Audits"] = len(au_)
        if cons is not None and "Nom" in cons.columns:
            n = cons.loc[cons["Matricule"].astype(str) == mat, "Nom"]
            ligne["Conseiller"] = n.iloc[0] if len(n) else ""
        lignes.append(ligne)
    sc = pd.DataFrame(lignes)
    if sc.empty:
        return sc
    pts, poids_tot = pd.Series(0.0, index=sc.index), pd.Series(0.0, index=sc.index)
    for nom, o in obj[obj["Poids"] > 0].iterrows():
        if nom not in sc.columns:
            continue
        v = sc[nom].astype(float)
        ratio = (v / o["Objectif"]) if o["Sens"] == "↑" else (o["Objectif"] / v.where(v > 0))
        if o["Sens"] == "↓":
            ratio = ratio.where(v > 0, 1.0)
        ratio = ratio.clip(upper=1)
        ok = v.notna()
        pts += (ratio.fillna(0) * o["Poids"]).where(ok, 0)
        poids_tot += pd.Series(o["Poids"], index=sc.index).where(ok, 0)
    sc["Score /100"] = (pts / poids_tot.where(poids_tot > 0) * 100).round(1)
    sc["Rang"] = sc["Score /100"].rank(ascending=False, method="min").astype("Int64")
    ordre = ["Rang", "Matricule", "Conseiller", "Appels traités", "Appels / heure", "DMT", "Résolution 1er appel",
             "Note qualité", "Audits", "Adhérence planning", "Taux d'occupation", "Absentéisme", "Score /100"]
    return sc[[c for c in ordre if c in sc.columns]].sort_values("Rang")


def creneaux(a: pd.DataFrame) -> pd.DataFrame:
    e = a[(a["sens"] == "Entrant") & a["creneau"].ne("")]
    jours = max(e["date"].nunique(), 1)
    t = table_kpi(e, "creneau").rename(columns={"Creneau": "Créneau"}).sort_values("Créneau")
    t["Appels reçus / jour"] = (t["Appels reçus"] / jours).round(1)
    dmt = t["DMT"].fillna(e["traitement"].mean() or 300)
    t["Effectif nécessaire"] = (t["Appels reçus / jour"] * dmt / 1800 * 1.15).apply(math.ceil)
    return t


def pour_telephonie(a: pd.DataFrame, suivi: dict) -> pd.DataFrame:
    """Agrégat jour × FDVT au format de l'onglet Telephonie du classeur FDVT."""
    cons = suivi.get("conseillers")
    corr = {}
    if cons is not None:
        for _, r in cons.iterrows():
            corr[str(r["Matricule"]).strip().upper()] = str(r["Matricule"]).strip()
            corr[str(r["Nom"]).strip().upper()] = str(r["Matricule"]).strip()
    b = a[a["date"].notna() & a["conseiller"].ne("")].copy()
    b["FDVT"] = b["conseiller"].str.upper().map(lambda x: corr.get(x, x))
    b["dec"] = (b["sens"] == "Entrant") & (b["statut"] == "Décroché")
    b["ab"] = (b["sens"] == "Entrant") & (b["statut"] == "Abandonné")
    b["emis"] = b["sens"] == "Sortant"
    b["duree"] = (b["conversation"].fillna(0) + b["post"].fillna(0)).where(b["dec"] | b["emis"], 0) / 60
    g = b.groupby(["date", "FDVT"]).agg(dec=("dec", "sum"), ab=("ab", "sum"), emis=("emis", "sum"), duree=("duree", "sum")).reset_index()
    return pd.DataFrame({"Date": g["date"], "FDVT": g["FDVT"], "Appels reçus": g["dec"] + g["ab"],
                         "Appels décrochés": g["dec"], "Appels émis": g["emis"],
                         "Durée totale traitement (min)": g["duree"].round(1), "Commandes prises au tél.": None})


def controle(a: pd.DataFrame, suivi: dict) -> pd.DataFrame:
    pb = []
    def ajoute(masque, regle, champ):
        for _, r in a[masque].iterrows():
            pb.append({"Ligne export": r["ligne_source"], "Contrôle": regle, "Valeur": r.get(champ, "")})
    ajoute(a["date"].isna(), "Date illisible ou vide", "id")
    ajoute(a["statut"] == "Inconnu", "Statut d'appel non reconnu", "statut_brut")
    ajoute(a["attente"] < 0, "Temps d'attente négatif", "attente")
    ajoute((a["statut"] == "Décroché") & (a["conversation"].fillna(0) <= 0), "Décroché sans durée de conversation", "id")
    if (a["reseau"] != "").any():
        ajoute(~a["reseau"].isin(list(RESEAUX) + [""]), "Réseau hors liste (REVENTE / RETAIL)", "reseau")
    if (a["id"] != "").any():
        ajoute(a["id"].ne("") & a.duplicated("id", keep="first"), "Identifiant d'appel en double", "id")
    cons = suivi.get("conseillers")
    if cons is not None and not cons.empty:
        connus = set(cons["Matricule"].astype(str).str.upper()) | set(cons.get("Nom", pd.Series(dtype=str)).astype(str).str.upper())
        ajoute(a["conseiller"].ne("") & ~a["conseiller"].str.upper().isin(connus) & a["statut"].eq("Décroché"), "Conseiller inconnu de la feuille Conseillers", "conseiller")
    return pd.DataFrame(pb, columns=["Ligne export", "Contrôle", "Valeur"])


def carnet(chemin: Path) -> dict[str, pd.DataFrame]:
    brut = lire_brut(chemin, ["reseau", "n cmd", "date d origi", "prix total", "qte", "statut exped", "zone"])
    c = {norm(k): k for k in brut.columns}
    def col(*noms):
        for n in noms:
            for k, v in c.items():
                if k.startswith(n):
                    return v
        return None
    rs, dt, mt, st, bl, zn, cmd, mag, qte = (col("reseau"), col("date d origi", "date d origine"), col("prix total"),
                                             col("statut exped"), col("cde bloca"), col("zone"), col("n cmd"), col("magasin"), col("qte"))
    d = pd.DataFrame({
        "Réseau": brut[rs].astype(str).str.strip().str.upper(), "Zone": brut[zn] if zn else "",
        "Magasin": brut[mag] if mag else "", "N° cmd": brut[cmd] if cmd else "",
        "Date d'origine": pd.to_datetime(brut[dt], errors="coerce", dayfirst=True),
        "Montant": pd.to_numeric(brut[mt], errors="coerce").fillna(0), "Qte": pd.to_numeric(brut[qte], errors="coerce").fillna(0) if qte else 0,
        "Statut": brut[st].astype(str).str.replace(r"\.0$", "", regex=True) if st else "",
        "Code blocage": brut[bl].fillna("").astype(str).str.strip() if bl else "",
    })
    d["DAS"] = d["Réseau"].map(RESEAUX).fillna("NON AFFECTÉ")
    auj = pd.Timestamp(date.today())
    fin_m1 = (auj + pd.offsets.MonthBegin(1)) + pd.offsets.MonthEnd(1)
    fin_m = auj + pd.offsets.MonthEnd(0)
    d["Échu"] = d["Date d'origine"] < auj
    d["Livrable mois"] = d["Date d'origine"] <= fin_m
    d["Livrable 3 jours"] = d["Date d'origine"] <= auj + pd.Timedelta(days=3)
    d["Carnet"] = d["Date d'origine"] <= fin_m1
    d["Bloqué"] = (d["Statut"] == "20") | d["Code blocage"].ne("")
    agg = {}
    for axe in (["DAS", "Réseau"], ["DAS", "Réseau", "Zone"]):
        g = d[d["Carnet"]].groupby(axe)
        t = pd.DataFrame({
            "Carnet total": g["Montant"].sum(),
            "Échus": g.apply(lambda x: x.loc[x["Échu"], "Montant"].sum()),
            "Livrable 3 jours": g.apply(lambda x: x.loc[x["Livrable 3 jours"], "Montant"].sum()),
            "Livrable mois": g.apply(lambda x: x.loc[x["Livrable mois"], "Montant"].sum()),
            "Bloqué": g.apply(lambda x: x.loc[x["Bloqué"], "Montant"].sum()),
            "Commandes à relancer": g.apply(lambda x: x.loc[x["Échu"] | x["Bloqué"], "N° cmd"].nunique()),
        }).reset_index()
        agg["_".join(axe)] = t
    rel = d[d["Carnet"] & (d["Échu"] | d["Bloqué"])].groupby(["DAS", "Réseau", "Zone", "Magasin", "N° cmd"]).agg(
        **{"Date d'origine": ("Date d'origine", "min"), "Montant": ("Montant", "sum"), "Lignes": ("Montant", "size"),
           "Bloqué": ("Bloqué", "max")}).reset_index()
    rel["Bloqué"] = rel["Bloqué"].map({True: "Oui", False: ""})
    rel["Jours de retard"] = (auj - rel["Date d'origine"]).dt.days.clip(lower=0)
    agg["A_relancer"] = rel.sort_values(["Bloqué", "Jours de retard", "Montant"], ascending=False)
    return agg


# ---------------------------------------------------------------- écriture
def mise_en_forme(ws, formats: dict[str, str], statut_col: str | None = None):
    entete = PatternFill("solid", fgColor=MARINE)
    for c in ws[1]:
        c.fill, c.font = entete, Font(bold=True, color="FFFFFF")
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    noms = [c.value for c in ws[1]]
    for j, nom in enumerate(noms, 1):
        lettre = get_column_letter(j)
        ws.column_dimensions[lettre].width = max(12, min(40, len(str(nom)) + 4))
        f = formats.get(nom)
        for row in ws.iter_rows(min_row=2, min_col=j, max_col=j):
            for c in row:
                if f == "%":
                    c.number_format = "0.0%"
                elif f == "s":
                    if isinstance(c.value, (int, float)):
                        c.value = c.value / 86400
                    c.number_format = "[mm]:ss"
                elif f == "n":
                    c.number_format = "# ##0.0"
                elif f == "mad":
                    c.number_format = "# ##0"
                elif f == "date":
                    c.number_format = "dd/mm/yyyy"
    couleurs = {"Atteint": VERT, "À surveiller": ORANGE, "Alerte": ROUGE}
    for row in ws.iter_rows(min_row=2):
        for c in row:
            if c.value in couleurs:
                c.fill = PatternFill("solid", fgColor=couleurs[c.value])


def colorer_vs_objectif(ws, obj: pd.DataFrame):
    noms = [c.value for c in ws[1]]
    for j, nom in enumerate(noms, 1):
        if nom not in obj.index:
            continue
        o = obj.loc[nom]
        for row in ws.iter_rows(min_row=2, min_col=j, max_col=j):
            for c in row:
                v = c.value
                if not isinstance(v, (int, float)):
                    continue
                v = v * 86400 if o["Format"] == "s" else v
                s = statut(nom, v, obj)
                if s:
                    c.fill = PatternFill("solid", fgColor={"Atteint": VERT, "À surveiller": ORANGE, "Alerte": ROUGE}[s])


def main():
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("--appels", required=True, type=Path)
    p.add_argument("--classeur", "--suivi", dest="suivi", type=Path)
    p.add_argument("--carnet", type=Path)
    p.add_argument("--du")
    p.add_argument("--au")
    p.add_argument("--sortie", type=Path)
    x = p.parse_args()

    a, mapping = lire_appels(x.appels)
    suivi = lire_suivi(x.suivi)
    obj = objectifs(suivi)
    du = pd.Timestamp(x.du) if x.du else a["date"].min()
    au = pd.Timestamp(x.au) if x.au else a["date"].max()
    a = a[a["date"].isna() | ((a["date"] >= du) & (a["date"] <= au))]
    periode = f"{du:%d/%m/%Y} au {au:%d/%m/%Y}"
    sortie = x.sortie or x.appels.with_name(f"Rapport_KPI_{du:%Y%m%d}_{au:%Y%m%d}.xlsx")

    glob = kpi(a)
    sc = scorecards(a, suivi, obj, du, au)
    if not sc.empty:
        for nom in ("Appels / heure", "Taux d'occupation", "Adhérence planning", "Note qualité", "Absentéisme"):
            if nom in sc.columns:
                if nom == "Appels / heure":
                    glob[nom] = sc["Appels traités"].sum() / (sc["Appels traités"] / sc[nom]).sum()
                elif nom == "Note qualité":
                    glob[nom] = (sc[nom] * sc.get("Audits", 1)).sum() / sc.get("Audits", pd.Series([1])).sum()
                else:
                    glob[nom] = sc[nom].mean()
    synth = []
    for nom, val in glob.items():
        o = obj.loc[nom] if nom in obj.index else None
        synth.append({"KPI": nom, "Réalisé": val, "Objectif": None if o is None else o["Objectif"],
                      "Écart": None if o is None or val is None else val - o["Objectif"],
                      "Statut": statut(nom, val, obj), "_f": "n0" if o is None else o["Format"]})
    synth = pd.DataFrame(synth)

    ctrl = controle(a, suivi)
    jour = table_kpi(a, "date").rename(columns={"Date": "Date"})
    tables = {
        "Synthese": synth.drop(columns="_f"),
        "Par_Jour": jour,
        "Par_Creneau": creneaux(a),
        "Scorecards": sc,
        "Par_Reseau": table_kpi(a.assign(reseau=a["reseau"].replace("", "(vide)")), "reseau").assign(
            DAS=lambda t: t["Reseau"].map(RESEAUX).fillna("")).rename(columns={"Reseau": "Réseau"}),
        "Par_Zone": table_kpi(a, "zone"),
        "Par_Motif": None,
        "Controle": ctrl,
    }
    mot = a[a["sens"] == "Entrant"].groupby(a["motif"].replace("", "(vide)")).size().sort_values(ascending=False)
    pm = mot.rename("Appels").reset_index().rename(columns={"motif": "Motif"})
    pm["Part"] = pm["Appels"] / pm["Appels"].sum() if len(pm) else []
    pm["Part cumulée"] = pm["Part"].cumsum() if len(pm) else []
    tables["Par_Motif"] = pm
    tables["Pour_Telephonie"] = pour_telephonie(a, suivi)
    if x.carnet:
        for k, t in carnet(x.carnet).items():
            tables[f"Carnet_{k}"[:31]] = t

    lisez = pd.DataFrame({"Coworker M — rapport KPI plateforme": [
        f"Période : {periode}", f"Source appels : {x.appels.name} ({len(a)} lignes)",
        f"Classeur de pilotage : {x.suivi.name if x.suivi else 'non fourni (conseillers non rattachés aux FDVT)'}",
        "Pour_Telephonie : une ligne par jour et par FDVT, à recopier dans l'onglet Telephonie du classeur (colonnes A à F).",
        f"Carnet : {x.carnet.name if x.carnet else 'non fourni'}", f"Généré le {datetime.now():%d/%m/%Y %H:%M}",
        "Colonnes reconnues : " + " ; ".join(mapping),
        "Statuts : Atteint (vert) / À surveiller (orange, entre objectif et alerte) / Alerte (rouge).",
        "Abandon = appel entrant abandonné après plus de 5 s d'attente. Niveau de service = décrochés en 20 s ou moins / reçus.",
        "DMT = attente + conversation + post-appel des appels décrochés. Score /100 = Σ poids × min(réalisé/objectif ; 1).",
        f"Contrôle : {len(ctrl)} anomalie(s) — voir onglet Controle.",
    ]})
    with pd.ExcelWriter(sortie, engine="openpyxl") as w:
        lisez.to_excel(w, sheet_name="Lisez-moi", index=False)
        for nom, t in tables.items():
            if t is not None:
                t.to_excel(w, sheet_name=nom, index=False)
    wb = load_workbook(sortie)
    formats = {r[0]: r[5] for r in OBJECTIFS_DEFAUT}
    formats.update({"Date": "date", "Date d'origine": "date", "Part": "%", "Part cumulée": "%",
                    "Carnet total": "mad", "Échus": "mad", "Livrable 3 jours": "mad", "Livrable mois": "mad",
                    "Bloqué": "mad", "Montant": "mad"})
    for ws in wb.worksheets:
        if ws.title == "Lisez-moi":
            ws.column_dimensions["A"].width = 120
            ws["A1"].font = Font(bold=True, size=14, color=MARINE)
            continue
        mise_en_forme(ws, formats)
        if ws.title in ("Par_Jour", "Par_Creneau", "Scorecards", "Par_Reseau", "Par_Zone"):
            colorer_vs_objectif(ws, obj)
    ws = wb["Synthese"]
    for i, f in enumerate(synth["_f"], 2):
        for col in (2, 3, 4):
            c = ws.cell(i, col)
            if f == "%":
                c.number_format = "0.0%"
            elif f == "s" and isinstance(c.value, (int, float)):
                if col == 4:
                    c.value = round(c.value)
                    c.number_format = '+0" s";-0" s";0" s"'
                else:
                    c.value = c.value / 86400
                    c.number_format = "[mm]:ss"
            elif f == "n":
                c.number_format = "0.0"
            else:
                c.number_format = "# ##0"
    ws.column_dimensions["A"].width = 26
    wb.save(sortie)
    print(f"Rapport : {sortie}")
    print(f"Période {periode} — reçus {glob['Appels reçus']} — décroché "
          f"{(glob['Taux de décroché'] or 0):.1%} — NS20 {(glob['Niveau de service 20 s'] or 0):.1%} — anomalies {len(ctrl)}")


if __name__ == "__main__":
    main()
