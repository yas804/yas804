"""Génère le projet Power BI (PBIP) complet : powerbi/Carnet_PMC/

  Carnet_PMC.pbip                  -> à ouvrir dans Power BI Desktop
  Carnet_PMC.SemanticModel/        -> modèle (TMDL : requêtes, tables, relation, mesures)
  Carnet_PMC.Report/               -> rapport (PBIR : pages « Carnet PMC », « Paramètres », « Contrôle »)

Usage : cd outils && python3 generer_pbip.py
Les fichiers JSON du rapport sont validés contre les schémas officiels Microsoft si le
dossier des schémas est fourni (variable SCHEMAS_PBIR ou argument --schemas).
"""
from __future__ import annotations

import hashlib
import json
import shutil
import sys
import uuid
from pathlib import Path

from generer_tmdl import MESURES, T, objets_modele

RACINE = Path(__file__).resolve().parents[1]
PROJET = RACINE / "powerbi" / "Carnet_PMC"
NOM = "Carnet_PMC"
THEME = RACINE / "powerbi" / "theme_carnet.json"
INSPIRATION = RACINE / "docs" / "inspiration_visuels"
# Thème appliqué au rapport (couleurs fixes des graphiques) : "V1" à "V5" (planches docs/inspiration_visuels) ou "carnet".
# Modifiable en ligne de commande : python generer_pbip.py --theme V3
THEME_RAPPORT = "V2"
if "--theme" in sys.argv:
    THEME_RAPPORT = sys.argv[sys.argv.index("--theme") + 1]
THEME_BASE = Path(__file__).resolve().parent / "ressources" / "CY24SU10.json"

URL = "https://developer.microsoft.com/json-schemas/fabric"
S_VISUAL = f"{URL}/item/report/definition/visualContainer/2.0.0/schema.json"
S_PAGE = f"{URL}/item/report/definition/page/1.4.0/schema.json"
S_PAGES = f"{URL}/item/report/definition/pagesMetadata/1.0.0/schema.json"
S_REPORT = f"{URL}/item/report/definition/report/1.3.0/schema.json"
S_VERSION = f"{URL}/item/report/definition/versionMetadata/1.0.0/schema.json"
S_PBIR = f"{URL}/item/report/definitionProperties/2.0.0/schema.json"
S_PBISM = f"{URL}/item/semanticModel/definitionProperties/1.0.0/schema.json"
S_PBIP = f"{URL}/pbip/pbipProperties/1.0.0/schema.json"
S_PLATFORM = f"{URL}/gitIntegration/platformProperties/2.0.0/schema.json"

NOMS_MESURES = {m[0] for m in MESURES}


def _palette() -> list[str]:
    """Couleurs des séries : 0 = carnet, 1 = échu, 2 = M+1, 3 = livrable 3 jours, 5 = total (thème choisi)."""
    f = INSPIRATION / f"theme_{THEME_RAPPORT}.json"
    if THEME_RAPPORT != "carnet" and f.exists():
        return json.loads(f.read_text(encoding="utf-8"))["dataColors"]
    return [S_CARNET, S_ECHU, S_M1, S_3J, "#94A3B8", S_TOTAL]


SERIE = _palette()
S_CARNET, S_ECHU, S_M1, S_3J, S_TOTAL = SERIE[0], SERIE[1], SERIE[2], SERIE[3], SERIE[5]
# Filtres (segments déroulants synchronisés sur les pages Carnet et Produit) : (table, colonne, libellé)
FILTRES = [("Carnet", "DAS", "DAS"), ("Carnet", "Reseau", "Réseau"), ("Carnet", "Zone", "Zone"),
           ("Carnet", "Categorie", "Catégorie"), ("Carnet", "Societe", "Société")]

# Couleurs de la maquette
# Couleurs : jetons de style (mesures « Style … » du modèle, choisies par le segment « Style » ou Style_Defaut)
MARINE, BLEU, TEAL, ORANGE = "Style titre", "Style accent", "Style accent 2", "Style échu"
TEXTE, GRIS, GRIS_CLAIR, BORD, FOND_PAGE = "Style texte", "Style texte doux", "Style bandeau texte doux", "Style bordure", "#F4F7FB"
JAUNE, VERT_F = "Style échus fond", "#DCFCE7"
CARTE, BANDEAU, BANDEAU_TX = "Style carte", "Style bandeau", "Style bandeau texte"
ENTETE, ENTETE_TX, TOTAL, LIGNE_CAT, PAGE = "Style entête", "Style entête texte", "Style total fond", "Style ligne catégorie", "Style page"
# Zones de texte : la couleur du texte ne peut pas suivre le style -> gris neutre lisible sur fond clair et sombre
NEUTRE = "#8A94A6"


# Noms de polices au format attendu par Power BI (pile CSS) : un nom simple donne une police à empattements
POLICES = {
    "Segoe UI": "'Segoe UI', wf_segoe-ui_normal, helvetica, arial, sans-serif",
    "Segoe UI Semibold": "'Segoe UI Semibold', wf_segoe-ui_semibold, helvetica, arial, sans-serif",
    "Segoe UI Bold": "'Segoe UI Bold', wf_segoe-ui_bold, helvetica, arial, sans-serif",
}


# ====================================================================== briques JSON
def lit(v):
    """Littéral PBIR : bool -> true/false, int -> 12L, float -> 12D, str -> 'texte'."""
    if isinstance(v, bool):
        val = "true" if v else "false"
    elif isinstance(v, int):
        val = f"{v}L"
    elif isinstance(v, float):
        val = f"{v:g}D"
    else:
        val = "'" + str(v).replace("'", "''") + "'"
    return {"expr": {"Literal": {"Value": val}}}


def mesure(m: str) -> dict:
    assert m in NOMS_MESURES, f"Mesure inconnue : {m}"
    return {"Measure": {"Expression": {"SourceRef": {"Entity": "Mesures"}}, "Property": m}}


def col(t: str, c: str) -> dict:
    return {"Column": {"Expression": {"SourceRef": {"Entity": t}}, "Property": c}}


def couleur(c) -> dict:
    """Couleur fixe ('#xxxxxx') ou mise en forme conditionnelle par valeur de champ (nom de mesure)."""
    if isinstance(c, str) and c.startswith("#"):
        return {"solid": {"color": lit(c)}}
    return {"solid": {"color": {"expr": mesure(c)}}}


def texte(t) -> dict:
    """Texte fixe ou mesure (préfixe '=')."""
    if isinstance(t, str) and t.startswith("="):
        return {"expr": mesure(t[1:])}
    return lit(t)


def qref(champ: dict) -> str:
    if "Measure" in champ:
        return f"Mesures.{champ['Measure']['Property']}"
    if "Column" in champ:
        return f"{champ['Column']['Expression']['SourceRef']['Entity']}.{champ['Column']['Property']}"
    sp = champ["SparklineData"]
    m = sp["Measure"]["Measure"]["Property"]
    g = sp["Groupings"][0]["Column"]
    return f"SparklineData(Mesures.{m}_[{g['Expression']['SourceRef']['Entity']}.{g['Property']}])"


def projection(champ: dict, affichage: str | None = None, actif: bool | None = None) -> dict:
    p = {"field": champ, "queryRef": qref(champ)}
    if "Measure" in champ:
        p["nativeQueryRef"] = champ["Measure"]["Property"]
    elif "Column" in champ:
        p["nativeQueryRef"] = champ["Column"]["Property"]
    if affichage:
        p["displayName"] = affichage
    if actif is not None:
        p["active"] = actif
    return p


def sparkline(m: str) -> dict:
    return {"SparklineData": {"Measure": mesure(m), "Groupings": [col("Extraction", "Date_Extraction")]}}


def ident(*parts) -> str:
    return hashlib.sha1("|".join(map(str, parts)).encode()).hexdigest()[:20]


def filtre_segment(ordre: int) -> dict:
    """Filtre de niveau visuel Segments[Ordre] = ordre (colonne de cartes / périmètre)."""
    return {"filters": [{
        "name": ident("seg", ordre),
        "field": col("Segments", "Ordre"),
        "type": "Categorical",
        "filter": {
            "Version": 2,
            "From": [{"Name": "s", "Entity": "Segments", "Type": 0}],
            "Where": [{"Condition": {"In": {
                "Expressions": [{"Column": {"Expression": {"SourceRef": {"Source": "s"}}, "Property": "Ordre"}}],
                "Values": [[{"Literal": {"Value": f"{ordre}L"}}]],
            }}}],
        },
        "howCreated": "User",
        "isHiddenInViewMode": True,
    }]}


def conteneur(titre=None, fond=None, bordure=True, rayon=12, sous_titre=None, taille_titre=11.0,
              couleur_titre=MARINE, marge=None, titre_gras=True):
    o = {
        "title": [{"properties": {"show": lit(titre is not None)}}],
        "background": [{"properties": {"show": lit(fond is not None)}}],
        "border": [{"properties": {"show": lit(bool(bordure))}}],
        "dropShadow": [{"properties": {"show": lit(bool(bordure) and fond is not None and fond != PAGE),
                                       "angle": lit(90), "shadowDistance": lit(2), "shadowBlur": lit(10), "shadowSpread": lit(0), "transparency": lit(88)}}],
        "visualHeader": [{"properties": {"show": lit(False)}}],
    }
    if titre is not None:
        o["title"][0]["properties"].update({"text": texte(titre), "fontColor": couleur(couleur_titre),
                                            "fontSize": lit(taille_titre), "bold": lit(titre_gras)})
    if sous_titre:
        o["subTitle"] = [{"properties": {"show": lit(True), "text": lit(sous_titre), "fontColor": couleur(GRIS), "fontSize": lit(8.0)}}]
    if fond is not None:
        o["background"][0]["properties"].update({"color": couleur(fond), "transparency": lit(0.0)})
    if bordure:
        o["border"][0]["properties"].update({"color": couleur(BORD if bordure is True else bordure), "radius": lit(float(rayon))})
    if marge is not None:
        o["padding"] = [{"properties": {k: lit(float(marge)) for k in ("top", "bottom", "left", "right")}}]
    return o


class Page:
    def __init__(self, nom: str, affichage: str, largeur: int, hauteur: int):
        self.nom, self.affichage, self.largeur, self.hauteur = nom, affichage, largeur, hauteur
        self.visuels: list[dict] = []

    def ajouter(self, nom, x, y, l, h, visual, filtre=None):
        assert len(nom) <= 50 and nom.replace("_", "").isalnum(), nom
        assert all(v["name"] != nom for v in self.visuels), f"doublon {nom}"
        z = (len(self.visuels) + 1) * 100
        v = {"$schema": S_VISUAL, "name": nom,
             "position": {"x": float(x), "y": float(y), "z": z, "height": float(h), "width": float(l), "tabOrder": z},
             "visual": visual}
        if filtre:
            v["filterConfig"] = filtre
        self.visuels.append(v)
        return v

    # ---------------------------------------------------------------- types de visuels
    def fond(self, nom, x, y, l, h, fond=CARTE, bordure=True, rayon=12):
        """Rectangle de fond : carte vide dont le fond et la bordure suivent le style."""
        visual = {
            "visualType": "card",
            "query": {"queryState": {"Values": {"projections": [projection(mesure("Style vide"))]}}},
            "objects": {"labels": [{"properties": {"fontSize": lit(8.0), "color": couleur(fond)}}],
                        "categoryLabels": [{"properties": {"show": lit(False)}}]},
            "visualContainerObjects": conteneur(fond=fond, bordure=BORD if bordure is True else bordure, rayon=rayon, marge=0),
            "drillFilterOtherVisuals": True,
        }
        return self.ajouter(nom, x, y, l, h, visual)

    def zone(self, nom, x, y, l, h, fond=CARTE, bordure=True, rayon=12, texte_zone=None, style=None, align="left"):
        """Fond (optionnel, suit le style) + texte fixe sur fond transparent."""
        if fond is not None:
            self.fond(f"{nom}_f" if texte_zone else nom, x, y, l, h, fond, bordure, rayon)
            if not texte_zone:
                return None
        run = {"value": texte_zone or " "}
        if style:
            st = dict(style)
            if not str(st.get("color", "#")).startswith("#"):
                st["color"] = NEUTRE
            run["textStyle"] = st
        visual = {"visualType": "textbox",
                  "objects": {"general": [{"properties": {"paragraphs": [{"textRuns": [run], "horizontalTextAlignment": align}]}}]},
                  "visualContainerObjects": conteneur(fond=None, bordure=False, marge=4),
                  "drillFilterOtherVisuals": True}
        return self.ajouter(nom, x, y, l, h, visual)

    def separateur(self, nom, x, y, l, epaisseur=3, fond=BLEU):
        """Ligne de séparation (couleur d'accent du style)."""
        return self.fond(nom, x, y, l, epaisseur, fond, False, 2)

    def selecteur_style(self, x, y, l=160, h=30):
        """Segment « Style » (liste déroulante), synchronisé sur toutes les pages."""
        visual = {
            "visualType": "slicer",
            "query": {"queryState": {"Values": {"projections": [projection(col("Styles", "Libelle"), "Style", actif=True)]}}},
            "objects": {
                "data": [{"properties": {"mode": lit("Dropdown")}}],
                "selection": [{"properties": {"singleSelect": lit(True), "strictSingleSelect": lit(True)}}],
                "header": [{"properties": {"show": lit(False)}}],
                "items": [{"properties": {"fontColor": couleur(NEUTRE), "textSize": lit(9.0)}}],
            },
            "visualContainerObjects": conteneur(fond=None, bordure=NEUTRE, rayon=6, marge=0),
            "syncGroup": {"groupName": "Style", "fieldChanges": True, "filterChanges": True},
            "drillFilterOtherVisuals": True,
        }
        return self.ajouter("selecteur_style", x, y, l, h, visual)

    def filtres(self, x, y, l, h=46):
        """Segments déroulants DAS, Réseau, Zone, Catégorie, Société (multi-sélection, synchronisés entre les pages)."""
        n, ecart = len(FILTRES), 8
        w = (l - ecart * (n - 1)) / n
        for i, (t, c, lib) in enumerate(FILTRES):
            visual = {
                "visualType": "slicer",
                "query": {"queryState": {"Values": {"projections": [projection(col(t, c), lib, actif=True)]}}},
                "objects": {
                    "data": [{"properties": {"mode": lit("Dropdown")}}],
                    "selection": [{"properties": {"singleSelect": lit(False), "selectAllCheckboxEnabled": lit(True)}}],
                    "header": [{"properties": {"show": lit(True), "fontColor": couleur(NEUTRE), "textSize": lit(8.0), "text": lit(lib)}}],
                    "items": [{"properties": {"fontColor": couleur(NEUTRE), "textSize": lit(9.0)}}],
                },
                "visualContainerObjects": conteneur(fond=None, bordure=False, marge=0),
                "syncGroup": {"groupName": f"Filtre_{c}", "fieldChanges": True, "filterChanges": True},
                "drillFilterOtherVisuals": True,
            }
            self.ajouter(f"filtre_{c.lower()}", round(x + i * (w + ecart)), y, round(w), h, visual)

    def carte(self, nom, x, y, l, h, m, taille=18.0, couleur_valeur=TEXTE, police="Segoe UI Semibold", filtre=None,
              titre=None, fond=None, bordure=False, rayon=12, couleur_titre=GRIS, taille_titre=9.0):
        visual = {
            "visualType": "card",
            "query": {"queryState": {"Values": {"projections": [projection(mesure(m))]}}},
            "objects": {
                "labels": [{"properties": {"color": couleur(couleur_valeur), "fontSize": lit(float(taille)), "fontFamily": lit(POLICES.get(police, police))}}],
                "categoryLabels": [{"properties": {"show": lit(False)}}],
            },
            "visualContainerObjects": conteneur(titre=titre, fond=fond, bordure=bordure, rayon=rayon, couleur_titre=couleur_titre,
                                                taille_titre=taille_titre, marge=2, titre_gras=False),
            "drillFilterOtherVisuals": True,
        }
        return self.ajouter(nom, x, y, l, h, visual, filtre)

    def image(self, nom, x, y, l, h, m):
        visual = {"visualType": "image",
                  "objects": {"general": [{"properties": {"imageUrl": {"expr": mesure(m)}}}],
                              "imageScaling": [{"properties": {"imageScalingType": lit("Fit")}}]},
                  "visualContainerObjects": conteneur(fond=None, bordure=False),
                  "drillFilterOtherVisuals": True}
        return self.ajouter(nom, x, y, l, h, visual)

    def tendance(self, nom, x, y, l, h, m, trait=BLEU, filtre=None):
        """Mini courbe (sparkline) : mesure par date d'extraction, sans axes ni légende."""
        cat = col("Extraction", "Date_Extraction")
        visual = {
            "visualType": "lineChart",
            "query": {
                "queryState": {"Category": {"projections": [projection(cat, actif=True)]},
                               "Y": {"projections": [projection(mesure(m))]}},
                "sortDefinition": {"sort": [{"field": cat, "direction": "Ascending"}], "isDefaultSort": True},
            },
            "objects": {
                "categoryAxis": [{"properties": {"show": lit(False), "axisType": lit("Categorical")}}],
                "valueAxis": [{"properties": {"show": lit(False), "gridlineShow": lit(False)}}],
                "legend": [{"properties": {"show": lit(False)}}],
                "dataPoint": [{"properties": {"fill": couleur(trait)}}],
                "lineStyles": [{"properties": {"strokeWidth": lit(2)}}],
                "labels": [{"properties": {"show": lit(False)}}],
            },
            "visualContainerObjects": conteneur(bordure=False, marge=0),
            "drillFilterOtherVisuals": True,
        }
        return self.ajouter(nom, x, y, l, h, visual, filtre)

    def tableau(self, nom, x, y, l, h, colonnes, tri, titre, sous_titre=None, filtre=None, mef=(), largeurs=None, spark=None, sans_bordure=False):
        """colonnes : liste de (champ, libellé). mef : (nom de mesure, police, fond) appliqués à une colonne."""
        projs = [projection(c, a) for c, a in colonnes]
        if spark:
            projs.append(projection(sparkline(spark), "Tendance"))
        objets = {
            "grid": [{"properties": {"gridHorizontal": lit(False), "gridVertical": lit(False), "rowPadding": lit(3.0)}}],
            "columnHeaders": [{"properties": {"fontColor": couleur(GRIS), "backColor": couleur(CARTE), "fontSize": lit(8.0)}}],
            "values": [{"properties": {"fontSize": lit(9.0), "fontColorPrimary": couleur(TEXTE), "fontColorSecondary": couleur(TEXTE),
                                       "backColorPrimary": couleur(CARTE), "backColorSecondary": couleur(CARTE)}}],
            "total": [{"properties": {"totals": lit(False)}}],
        }
        for cible, police, fond in mef:
            props = {}
            if police:
                props["fontColor"] = couleur(police)
            if fond:
                props["backColor"] = couleur(fond)
            objets["values"].append({"properties": props, "selector": {"data": [{"dataViewWildcard": {"matchingOption": 1}}], "metadata": cible}})
        if largeurs:
            objets["columnWidth"] = [{"properties": {"value": lit(float(w))}, "selector": {"metadata": k}} for k, w in largeurs.items()]
        if spark:
            objets["sparklines"] = [{"properties": {"dataColor": couleur(BLEU), "strokeWidth": lit(2)},
                                     "selector": {"metadata": qref(sparkline(spark))}}]
        visual = {
            "visualType": "tableEx",
            "query": {"queryState": {"Values": {"projections": projs}},
                      "sortDefinition": {"sort": [{"field": tri[0], "direction": tri[1]}], "isDefaultSort": True}},
            "objects": objets,
            "visualContainerObjects": conteneur(titre=titre, fond=CARTE, sous_titre=sous_titre, marge=12, bordure=not sans_bordure),
            "drillFilterOtherVisuals": True,
        }
        return self.ajouter(nom, x, y, l, h, visual, filtre)

    def barres(self, nom, x, y, l, h, categorie, series, filtre, titre=None, axe=True, legende=True, tri=None, empile=False):
        """Barres horizontales épurées (groupées par défaut) : couleurs douces, étiquettes, pas d'axe des valeurs."""
        projs = [projection(mesure(m), a) for m, a, _ in series]
        visual = {
            "visualType": "barChart" if empile else "clusteredBarChart",
            "query": {"queryState": {"Category": {"projections": [projection(categorie, actif=True)]}, "Y": {"projections": projs}},
                      "sortDefinition": {"sort": [{"field": (tri or (mesure(series[0][0]), "Descending"))[0],
                                                   "direction": (tri or (None, "Descending"))[1]}], "isDefaultSort": True}},
            "objects": {
                "categoryAxis": [{"properties": {"show": lit(axe), "labelColor": couleur(NEUTRE), "fontSize": lit(9.0), "showAxisTitle": lit(False),
                                                 "innerPadding": lit(28.0)}}],
                "valueAxis": [{"properties": {"show": lit(False), "gridlineShow": lit(False)}}],
                "legend": [{"properties": {"show": lit(legende), "position": lit("TopRight"), "labelColor": couleur(NEUTRE), "fontSize": lit(8.0)}}],
                "labels": [{"properties": {"show": lit(not empile), "color": couleur(NEUTRE), "fontSize": lit(8.0), "labelDisplayUnits": lit(1.0),
                                           "labelPrecision": lit(1)}}],
                "dataPoint": [{"properties": {"fill": couleur(c)}, "selector": {"metadata": f"Mesures.{m}"}} for m, _, c in series],
            },
            "visualContainerObjects": conteneur(titre=titre, fond=CARTE if titre else None, bordure=bool(titre), marge=10),
            "drillFilterOtherVisuals": True,
        }
        return self.ajouter(nom, x, y, l, h, visual, filtre)

    def colonnes_filtre(self, nom, x, y, l, h, series, titre, filtre):
        v = self.colonnes(nom, x, y, l, h, series, titre)
        v["filterConfig"] = filtre
        return v

    def colonnes(self, nom, x, y, l, h, series, titre):
        """Histogramme groupé : une colonne par mesure (échéancier)."""
        visual = {
            "visualType": "clusteredColumnChart",
            "query": {"queryState": {"Y": {"projections": [projection(mesure(m), a) for m, a, _ in series]}}},
            "objects": {
                "valueAxis": [{"properties": {"show": lit(False), "gridlineShow": lit(False)}}],
                "legend": [{"properties": {"show": lit(True), "position": lit("Bottom"), "labelColor": couleur(NEUTRE), "fontSize": lit(9.0)}}],
                "labels": [{"properties": {"show": lit(True), "color": couleur(NEUTRE), "fontSize": lit(10.0), "labelDisplayUnits": lit(1.0)}}],
                "dataPoint": [{"properties": {"fill": couleur(c)}, "selector": {"metadata": f"Mesures.{m}"}} for m, _, c in series],
            },
            "visualContainerObjects": conteneur(titre=titre, fond=CARTE, sous_titre="M€ · carnet total = échus + M + M+1", marge=12),
            "drillFilterOtherVisuals": True,
        }
        return self.ajouter(nom, x, y, l, h, visual)

    def matrice(self, nom, x, y, l, h, titre, filtre):
        lignes = col("Carnet", "Magasin_Groupe")
        colonnes = col("Colonnes_Matrice", "Colonne")
        valeur = mesure("Valeur matrice (col)")
        cible = qref(valeur)
        visual = {
            "visualType": "pivotTable",
            "query": {
                "queryState": {"Rows": {"projections": [projection(lignes, "Magasin usine", actif=True)]},
                               "Columns": {"projections": [projection(colonnes, actif=True)]},
                               "Values": {"projections": [projection(valeur, "M€")]}},
                "sortDefinition": {"sort": [{"field": lignes, "direction": "Ascending"}], "isDefaultSort": True},
            },
            "objects": {
                "subTotals": [{"properties": {"rowSubtotals": lit(True), "columnSubtotals": lit(False)}}],
                "columnHeaders": [{"properties": {"fontColor": couleur(ENTETE_TX), "backColor": couleur(ENTETE), "fontSize": lit(9.0), "bold": lit(True)}}],
                "rowHeaders": [{"properties": {"fontSize": lit(9.0), "bold": lit(True), "fontColor": couleur(TEXTE), "backColor": couleur(CARTE)}}],
                "values": [
                    {"properties": {"fontSize": lit(9.0)}},
                    {"properties": {"backColor": couleur("Fond matrice (col)"), "fontColor": couleur("Couleur police matrice (col)")},
                     "selector": {"data": [{"dataViewWildcard": {"matchingOption": 0}}], "metadata": cible}},
                ],
                "total": [{"properties": {"backColor": couleur(TOTAL), "fontColor": couleur(MARINE), "bold": lit(True)}}],
                "grid": [{"properties": {"rowPadding": lit(5.0), "gridHorizontal": lit(True), "gridHorizontalColor": couleur(BORD)}}],
                "columnWidth": [{"properties": {"value": lit(150.0)}, "selector": {"metadata": "Carnet.Magasin_Groupe"}}],
            },
            "visualContainerObjects": conteneur(titre=titre, fond=CARTE, sous_titre="M€ · magasins principaux puis « Autres » · dégradé de bleu : poids du carnet par famille · pastille : % échu par magasin", marge=12),
            "drillFilterOtherVisuals": True,
        }
        return self.ajouter(nom, x, y, l, h, visual, filtre)

    def matrice_zones(self, nom, x, y, l, h, filtre):
        """Lignes produit (filtre périmètre) × zones : CA carnet, qté carnet, qté échue."""
        lignes = col("Lignes_Produit", "Libelle_Affiche")
        zone = col("Carnet", "Zone")
        valeurs = [("CA carnet M (ligne)", "CA (M€)"), ("Qté carnet (ligne)", "Qté"), ("Qté échue (ligne)", "Qté échue")]
        visual = {
            "visualType": "pivotTable",
            "query": {
                "queryState": {"Rows": {"projections": [projection(lignes, "Produit", actif=True)]},
                               "Columns": {"projections": [projection(zone, "Zone", actif=True)]},
                               "Values": {"projections": [projection(mesure(m), a) for m, a in valeurs]}},
                "sortDefinition": {"sort": [{"field": lignes, "direction": "Ascending"}], "isDefaultSort": True},
            },
            "objects": {
                "subTotals": [{"properties": {"rowSubtotals": lit(False), "columnSubtotals": lit(True)}}],
                "columnHeaders": [{"properties": {"fontColor": couleur(ENTETE_TX), "backColor": couleur(ENTETE), "fontSize": lit(8.0), "bold": lit(True), "wordWrap": lit(True)}}],
                "rowHeaders": [{"properties": {"fontSize": lit(9.0), "fontColor": couleur(TEXTE), "backColor": couleur(CARTE)}}],
                "values": [{"properties": {"fontSize": lit(9.0), "fontColorPrimary": couleur(TEXTE), "fontColorSecondary": couleur(TEXTE), "backColorPrimary": couleur(CARTE), "backColorSecondary": couleur(CARTE)}}]
                + [{"properties": {"backColor": couleur("Fond ligne produit")},
                    "selector": {"data": [{"dataViewWildcard": {"matchingOption": 1}}], "metadata": f"Mesures.{m}"}} for m, _ in valeurs[1:]]
                + [{"properties": {"backColor": couleur("Fond chaleur zone (ligne)"), "fontColor": couleur("Couleur chaleur zone (ligne)")},
                    "selector": {"data": [{"dataViewWildcard": {"matchingOption": 1}}], "metadata": "Mesures.CA carnet M (ligne)"}}]
                + [{"properties": {"fontColor": couleur(ORANGE)},
                    "selector": {"data": [{"dataViewWildcard": {"matchingOption": 1}}], "metadata": "Mesures.Qté échue (ligne)"}}],
                "total": [{"properties": {"backColor": couleur(TOTAL), "fontColor": couleur(MARINE), "bold": lit(True)}}],
                "grid": [{"properties": {"rowPadding": lit(3.0), "gridHorizontal": lit(True), "gridHorizontalColor": couleur(BORD)}}],
                "columnWidth": [{"properties": {"value": lit(240.0)}, "selector": {"metadata": "Lignes_Produit.Libelle_Affiche"}}],
            },
            "visualContainerObjects": conteneur(fond=CARTE, marge=10),
            "drillFilterOtherVisuals": True,
        }
        return self.ajouter(nom, x, y, l, h, visual, filtre)

    def matrice_analyse(self, nom, x, y, l, h, colonne, libelle, titre):
        """Lignes = valeur produit, colonnes = les 6 périmètres (Segments), valeur = part du CA du périmètre."""
        lignes = col("Carnet", colonne)
        per = col("Segments", "Libelle")
        valeur = mesure("Part CA ventilation (col)")
        visual = {
            "visualType": "pivotTable",
            "query": {
                "queryState": {"Rows": {"projections": [projection(lignes, libelle, actif=True)]},
                               "Columns": {"projections": [projection(per, "Périmètre", actif=True)]},
                               "Values": {"projections": [projection(valeur, "Part du CA")]}},
                "sortDefinition": {"sort": [{"field": lignes, "direction": "Ascending"}], "isDefaultSort": True},
            },
            "objects": {
                "subTotals": [{"properties": {"rowSubtotals": lit(False), "columnSubtotals": lit(False)}}],
                "columnHeaders": [{"properties": {"fontColor": couleur(ENTETE_TX), "backColor": couleur(ENTETE), "fontSize": lit(9.0), "bold": lit(True), "wordWrap": lit(True)}}],
                "rowHeaders": [{"properties": {"fontSize": lit(9.0), "fontColor": couleur(TEXTE), "backColor": couleur(CARTE)}}],
                "values": [{"properties": {"fontSize": lit(9.0), "fontColorPrimary": couleur(TEXTE), "fontColorSecondary": couleur(TEXTE), "backColorPrimary": couleur(CARTE), "backColorSecondary": couleur(CARTE)}},
                           {"properties": {"backColor": couleur("Fond part ventilation (col)"), "fontColor": couleur("Couleur part ventilation (col)")},
                            "selector": {"data": [{"dataViewWildcard": {"matchingOption": 1}}], "metadata": qref(valeur)}}],
                "grid": [{"properties": {"rowPadding": lit(3.0), "gridHorizontal": lit(True), "gridHorizontalColor": couleur(BORD),
                                         "gridVertical": lit(True), "gridVerticalColor": couleur(CARTE)}}],
                "columnWidth": [{"properties": {"value": lit(260.0)}, "selector": {"metadata": f"Carnet.{colonne}"}}],
            },
            "visualContainerObjects": conteneur(titre=titre, fond=CARTE, sous_titre="Part du CA carnet de chaque valeur dans le périmètre (colonne = 100 %)", marge=10),
            "drillFilterOtherVisuals": True,
        }
        return self.ajouter(nom, x, y, l, h, visual)

    def finaliser(self):
        """Fond de page lié au style (z = 0, sous tous les visuels) et segment « Style » en haut à droite."""
        if any(v["name"] == "fond_page" for v in self.visuels):
            return
        if not any(v["name"] == "selecteur_style" for v in self.visuels):
            self.selecteur_style(1424 if self.nom != "CarnetPMC" else 1110, 20 if self.nom != "CarnetPMC" else 4, 152, 28)
        self.separateur("ligne_bandeau", 0, 88 if self.nom == "CarnetPMC" else 70, self.largeur, 3)
        bg = self.fond("fond_page", 0, 0, self.largeur, self.hauteur, PAGE, False, 0)
        self.visuels.remove(bg)
        bg["position"]["z"] = 0
        bg["position"]["tabOrder"] = 0
        self.visuels.insert(0, bg)

    def json(self) -> dict:
        return {
            "$schema": S_PAGE, "name": self.nom, "displayName": self.affichage, "displayOption": "FitToPage" if self.hauteur <= 900 else "FitToWidth",
            "height": float(self.hauteur), "width": float(self.largeur),
            "objects": {"background": [{"properties": {"color": couleur(FOND_PAGE), "transparency": lit(0.0)}}],
                        "outspace": [{"properties": {"color": couleur(FOND_PAGE)}}]},
        }


# ====================================================================== page « Carnet PMC »
def page_carnet() -> Page:
    """Page CA : 8 chiffres clés, synthèse par périmètre + composition, échéancier, 3 graphiques en barres (maquette validée)."""
    p = Page("CarnetPMC", "Carnet PMC", 1600, 900)
    # --- bandeau
    p.zone("bandeau_fond", 0, 0, 1600, 88, fond=BANDEAU, bordure=False, rayon=0)
    p.image("logo_societe_1", 24, 16, 120, 56, "Logo société 1")
    p.carte("societe_1_code", 152, 18, 210, 26, "Libellé société 1", 11, BANDEAU_TX, "Segoe UI Bold")
    p.carte("societe_1_nom", 152, 44, 210, 24, "Nom société 1", 9, GRIS_CLAIR, "Segoe UI")
    p.carte("titre_page", 460, 2, 640, 52, "Titre page", 20, BANDEAU_TX, "Segoe UI Bold")
    p.carte("bandeau_sous_titre", 460, 54, 640, 28, "Bandeau", 10, GRIS_CLAIR, "Segoe UI")
    p.carte("mise_a_jour", 1110, 34, 150, 28, "Libellé mise à jour", 9, BANDEAU_TX, "Segoe UI Semibold")
    p.carte("societe_2_code", 1262, 18, 200, 26, "Libellé société 2", 11, BANDEAU_TX, "Segoe UI Bold")
    p.carte("societe_2_nom", 1262, 44, 200, 24, "Nom société 2", 9, GRIS_CLAIR, "Segoe UI")
    p.image("logo_societe_2", 1456, 16, 120, 56, "Logo société 2")

    # --- 8 chiffres clés (pôle)
    kpis = [("CARNET TOTAL", "Carnet total M", TEXTE, "Info carnet"), ("DONT M+1", "Carnet M+1 M", TEXTE, "Info M+1"),
            ("LIVRABLE MOIS", "Carnet livrable (échus + mois) M", TEXTE, "Info livrable"),
            ("LIVRABLE 3 JOURS", "Livrable 3 jours M", TEXTE, "Info livrable 3 jours"),
            ("CARNET ÉCHUS", "Carnet échus M", ORANGE, None), ("RETARD MOYEN", "Retard moyen des échus (j)", TEXTE, "Info retard"),
            ("COMMANDES", "Nb commandes", TEXTE, "Info commandes"), ("CARNET BLOQUÉ", "Carnet bloqué M", TEXTE, "Info bloqué")]
    p.filtres(24, 94, 1080)
    yk, lk, hk = 144, 183, 76
    for i, (titre, m, coul, sous) in enumerate(kpis):
        x = 24 + i * (lk + 12)
        fond = JAUNE if titre == "CARNET ÉCHUS" else CARTE
        p.carte(f"kpi{i + 1}", x, yk, lk, hk, m, 22, coul, "Segoe UI Bold", titre=titre, fond=fond, bordure=True)
        if sous:
            p.carte(f"kpi{i + 1}_info", x + 6, yk + hk - 26, lk - 12, 20, sous, 7, GRIS, "Segoe UI")
        else:
            p.carte(f"kpi{i + 1}_pct", x + 12, yk + hk - 28, 64, 22, "% échu", 8, "Couleur % échu", "Segoe UI Bold", fond="Fond % échu", rayon=10)

    # --- synthèse par périmètre (tableau + barre de composition) et échéancier
    p.separateur("sep_kpi", 24, yk + hk + 7, 1552, 2, BORD)
    ys, hs = 234, 282
    p.fond("synthese_f", 24, ys, 1080, hs)
    p.carte("synthese_titre", 36, ys + 6, 400, 28, "Titre synthèse", 12, MARINE, "Segoe UI Bold")
    seg = col("Segments", "Libelle_Synthese")
    p.tableau("synthese_tableau", 30, ys + 36, 740, hs - 70,
              [(seg, " "), (mesure("Carnet total M (col)"), "CARNET TOTAL"), (mesure("Carnet livrable (échus + mois) M (col)"), "LIVRABLE MOIS"),
               (mesure("Livrable 3 jours M (col)"), "LIVRABLE 3 J"), (mesure("Carnet échus M (col)"), "ÉCHUS"), (mesure("% échu (col)"), "% ÉCHU")],
              (seg, "Ascending"), None, None, None,
              [("Mesures.Carnet échus M (col)", ORANGE, None), ("Mesures.% échu (col)", "Couleur % échu (col)", "Fond % échu (col)")],
              {"Segments.Libelle_Synthese": 210}, sans_bordure=True)
    p.barres("synthese_composition", 772, ys + 36, 326, hs - 70, seg,
             [("Carnet échus M (col)", "Échus", S_ECHU), ("Carnet mois M (hors échus) M (col)", "Mois M (hors échus)", S_CARNET),
              ("Carnet M+1 M (col)", "Mois M+1", S_M1)], None, titre=None, axe=False, legende=True, tri=(seg, "Ascending"), empile=True)
    p.zone("synthese_note", 36, ys + hs - 30, 700, 24, fond=None, bordure=False,
           texte_zone="Composition du carnet : échus · mois M (hors échus) · mois M+1",
           style={"fontFamily": "Segoe UI", "fontSize": "8pt", "color": GRIS})
    p.colonnes("echeancier", 1116, ys, 460, hs,
               [("Carnet échus M", "Échus", S_ECHU), ("Carnet livrable (échus + mois) M", "Livrable mois", S_CARNET),
                ("Livrable 3 jours M", "Livrable 3 jours", S_3J), ("Carnet total M", "Carnet total", S_TOTAL)],
               "Échéancier du carnet · pôle")

    # --- 3 graphiques en barres (échu / reste du carnet)
    p.separateur("sep_synthese", 24, ys + hs + 7, 1552, 2, BORD)
    yb, hb = ys + hs + 14, 262
    series = [("Carnet total M (col)", "Carnet", S_CARNET), ("Carnet échus M (col)", "Échu", S_ECHU)]
    p.barres("barres_type_client", 24, yb, 508, hb, col("Carnet", "Type_Client"), series, filtre_segment(4), titre="=Titre type client")
    p.barres("barres_statut", 546, yb, 508, hb, col("Carnet", "Statut_Affiche"), series, filtre_segment(2), titre="=Titre statut",
             tri=(col("Carnet", "Statut_Affiche"), "Ascending"))
    p.barres("barres_categorie", 1068, yb, 508, hb, col("Carnet", "Categorie_Groupe"), series, filtre_segment(1), titre="=Titre catégorie",
             tri=(col("Carnet", "Categorie_Groupe"), "Ascending"))
    p.separateur("sep_barres", 24, yb + hb + 7, 1552, 2, BORD)
    yf = yb + hb + 12
    p.zone("renvoi_produit", 24, yf, 1552, 26, fond=LIGNE_CAT, bordure=False, rayon=8,
           texte_zone="Détail produit : pages « Produit · PMC · Revente · Retail », « Produit · Classique », « Produit · Moderne », « Produit · BtoB »",
           style={"fontFamily": "Segoe UI Semibold", "fontSize": "9pt", "color": MARINE})
    p.carte("pied_de_page", 24, yf + 30, 1552, 24, "Pied de page", 8, GRIS, "Segoe UI")
    p.hauteur = 900
    return p


# ====================================================================== page « Carnet par produit »
def filtre_entier(table: str, colonne: str, valeur: int) -> dict:
    return {"filters": [{
        "name": ident("int", table, colonne, valeur),
        "field": col(table, colonne),
        "type": "Categorical",
        "filter": {"Version": 2, "From": [{"Name": "t", "Entity": table, "Type": 0}],
                   "Where": [{"Condition": {"In": {"Expressions": [{"Column": {"Expression": {"SourceRef": {"Source": "t"}}, "Property": colonne}}],
                                                   "Values": [[{"Literal": {"Value": f"{valeur}L"}}]]}}}]},
        "howCreated": "User",
        "isHiddenInViewMode": True,
    }]}


PAGES_PRODUIT = [  # (nom technique, nom affiché, périmètres = Ordre dans Colonnes_Cartes, matrice par zone)
    ("ProduitPMC", "Produit · PMC · Revente · Retail", [1, 2, 3], False),
    ("ProduitClassique", "Produit · Classique", [4], True),
    ("ProduitModerne", "Produit · Moderne", [5], False),
    ("ProduitBtoB", "Produit · BtoB", [6], False),
]

LIB = "Mesures."
COLS_PRODUIT = [(col("Lignes_Produit", "Libelle_Affiche"), "Produit"),
                (mesure("CA carnet M (ligne)"), "CA carnet (M€)"), (mesure("Part du CA (ligne)"), "Part du CA"),
                (mesure("Qté carnet (ligne)"), "Qté carnet"), (mesure("Qté échue (ligne)"), "Qté échue"),
                (mesure("% qté échue (ligne)"), "% qté échue")]
MEF_PRODUIT = ([("Lignes_Produit.Libelle_Affiche", "Couleur libellé produit", "Fond ligne produit")]
               + [(LIB + m, None, "Fond ligne produit") for m in ("CA carnet M (ligne)", "Part du CA (ligne)", "Qté carnet (ligne)")]
               + [(LIB + "Qté échue (ligne)", ORANGE, "Fond ligne produit"),
                  (LIB + "% qté échue (ligne)", "Couleur % qté échue (ligne)", "Fond % qté échue (ligne)")])


def entete_produit(p: Page, affichage: str) -> None:
    p.zone("bandeau_fond", 0, 0, 1600, 70, fond=BANDEAU, bordure=False, rayon=0)
    p.carte("titre_page", 24, 4, 600, 40, "Titre page", 18, BANDEAU_TX, "Segoe UI Bold")
    p.zone("sous_titre", 24, 42, 600, 24, fond=None, bordure=False,
           texte_zone=f"{affichage} · CA carnet (échus + M + M+1) en M€ · quantités",
           style={"fontFamily": "Segoe UI", "fontSize": "9pt", "color": GRIS_CLAIR})
    p.filtres(640, 12, 600)
    p.carte("mise_a_jour", 1250, 20, 166, 30, "Libellé mise à jour", 9, BANDEAU_TX, "Segoe UI Semibold")


def page_groupe(nom: str, affichage: str, ordres: list[int]) -> Page:
    """PMC · Revente · Retail : trois colonnes (titre, 3 chiffres clés, tableau produit) sur une page 16:9."""
    p = Page(nom, affichage, 1600, 900)
    entete_produit(p, affichage)
    cols = [COLS_PRODUIT[0], COLS_PRODUIT[1], COLS_PRODUIT[3], COLS_PRODUIT[4]]
    mef = [m for m in MEF_PRODUIT if "Part" not in m[0] and "% qté" not in m[0]]
    larg = {"Lignes_Produit.Libelle_Affiche": 196, LIB + "CA carnet M (ligne)": 88, LIB + "Qté carnet (ligne)": 88, LIB + "Qté échue (ligne)": 88}
    for c, k in enumerate(ordres):
        x, w = 24 + c * 522, 508
        fseg, fprod = filtre_segment(k), filtre_entier("Lignes_Produit", "Ordre_Perimetre", k)
        p.carte(f"p{k}_titre", x, 86, w, 36, "Libellé colonne", 13, "#FFFFFF", "Segoe UI Bold", filtre=fseg, fond="Couleur en-tête colonne", rayon=8)
        for i, (t, m, coul) in enumerate([("CA CARNET", "Carnet total M (col)", TEXTE), ("LIVRABLE MOIS", "Carnet livrable (échus + mois) M (col)", TEXTE),
                                           ("ÉCHUS", "Carnet échus M (col)", ORANGE)]):
            p.carte(f"p{k}_kpi{i + 1}", x + i * 172, 130, 164, 72, m, 17, coul, "Segoe UI Bold", filtre=fseg, titre=t,
                    fond=JAUNE if t == "ÉCHUS" else CARTE, bordure=True)
        p.tableau(f"p{k}_tableau", x, 212, w, 640, cols, (col("Lignes_Produit", "Libelle_Affiche"), "Ascending"), None, None, fprod, mef, larg)
    p.carte("pied_de_page", 24, 862, 1552, 24, "Pied de page", 8, GRIS, "Segoe UI")
    return p


def page_reseau(nom: str, affichage: str, k: int, zones: bool) -> Page:
    """Réseau : résumé CA carnet (6 chiffres clés), tableau produit, échéancier et type de client ; zones en dessous (Classique)."""
    from generer_classeur import LIGNES_PRODUIT, SEGMENTS
    n = {sg[0]: len(l) for sg in SEGMENTS for per, l in LIGNES_PRODUIT if per == sg[5]}.get(k, 10)
    p = Page(nom, affichage, 1600, 900)
    entete_produit(p, affichage)
    fseg, fprod = filtre_segment(k), filtre_entier("Lignes_Produit", "Ordre_Perimetre", k)
    p.carte("titre_reseau", 24, 86, 1552, 36, "Libellé colonne", 13, "#FFFFFF", "Segoe UI Bold", filtre=fseg, fond="Couleur en-tête colonne", rayon=8)
    kpis = [("CA CARNET", "Carnet total M (col)", TEXTE, "Info carnet total (col)"), ("LIVRABLE MOIS", "Carnet livrable (échus + mois) M (col)", TEXTE, "Info livrable (col)"),
            ("LIVRABLE 3 JOURS", "Livrable 3 jours M (col)", TEXTE, "Info livrable 3 jours (col)"), ("CARNET ÉCHUS", "Carnet échus M (col)", ORANGE, None),
            ("QTÉ CARNET", "Volume (col)", TEXTE, None), ("QTÉ ÉCHUE", "Qté échue (col)", ORANGE, None)]
    for i, (t, m, coul, info) in enumerate(kpis):
        x = 24 + i * 261
        p.carte(f"kpi{i + 1}", x, 130, 248, 86, m, 20, coul, "Segoe UI Bold", filtre=fseg, titre=t,
                fond=JAUNE if t == "CARNET ÉCHUS" else CARTE, bordure=True)
        if info:
            p.carte(f"kpi{i + 1}_info", x + 6, 190, 236, 20, info, 7, GRIS, "Segoe UI", filtre=fseg)
        elif t == "CARNET ÉCHUS":
            p.carte(f"kpi{i + 1}_pct", x + 12, 188, 64, 22, "% échu (col)", 8, "Couleur % échu (col)", "Segoe UI Bold",
                    filtre=fseg, fond="Fond % échu (col)", rayon=10)
    larg = {"Lignes_Produit.Libelle_Affiche": 300, LIB + "CA carnet M (ligne)": 120, LIB + "Part du CA (ligne)": 100,
            LIB + "Qté carnet (ligne)": 110, LIB + "Qté échue (ligne)": 110, LIB + "% qté échue (ligne)": 110}
    p.tableau("tableau_produit", 24, 228, 980, 620, COLS_PRODUIT, (col("Lignes_Produit", "Libelle_Affiche"), "Ascending"),
              "Carnet par produit", None, fprod, MEF_PRODUIT, larg)
    p.colonnes_filtre("echeancier", 1016, 228, 560, 300,
                      [("Carnet échus M (col)", "Échus", S_ECHU), ("Carnet livrable (échus + mois) M (col)", "Livrable mois", S_CARNET),
                       ("Livrable 3 jours M (col)", "Livrable 3 jours", S_3J), ("Carnet total M (col)", "Carnet total", S_TOTAL)],
                      "Échéancier du carnet", fseg)
    p.barres("barres_type_client", 1016, 540, 560, 308, col("Carnet", "Type_Client"),
             [("Carnet total M (col)", "Carnet", S_CARNET), ("Carnet échus M (col)", "Échu", S_ECHU)], fseg, titre="=Titre type client")
    y = 860
    if zones:
        p.zone("zones_titre", 24, y, 1552, 32, fond=LIGNE_CAT, bordure=False, rayon=8, texte_zone="Détail par zone (CA M€ · qté · qté échue)",
               style={"fontFamily": "Segoe UI Bold", "fontSize": "11pt", "color": MARINE})
        hz = 76 + 25 * max(n, 3)
        p.matrice_zones("zones", 24, y + 40, 1552, hz, fprod)
        y += 40 + hz + 12
    p.carte("pied_de_page", 24, y, 1552, 24, "Pied de page", 8, GRIS, "Segoe UI")
    p.hauteur = max(900, y + 34)
    return p


# ====================================================================== page « Analyse des ventilations »
def page_analyse() -> Page:
    p = Page("AnalyseVentilations", "Analyse des ventilations", 1600, 100)
    p.zone("bandeau_fond", 0, 0, 1600, 70, fond=BANDEAU, bordure=False, rayon=0)
    p.carte("titre", 24, 4, 760, 40, "Titre analyse", 18, BANDEAU_TX, "Segoe UI Bold")
    p.zone("sous_titre", 24, 42, 1300, 24, fond=None, bordure=False,
           texte_zone="Repérez les valeurs qui pèsent dans chaque périmètre, puis reportez-les dans la feuille Lignes_Produit (colonne Libelle = nom affiché, Valeur = valeur d'origine).",
           style={"fontFamily": "Segoe UI", "fontSize": "9pt", "color": GRIS_CLAIR})
    p.carte("mise_a_jour", 1150, 20, 260, 30, "Libellé mise à jour", 10, BANDEAU_TX, "Segoe UI Semibold")
    p.zone("legende", 24, 80, 1552, 30, fond=CARTE, bordure=True, rayon=8,
           texte_zone="Couleur : vert foncé ≥ 10 % du CA du périmètre · vert moyen ≥ 5 % · vert clair ≥ 2 % · pâle < 2 % (à ne pas afficher en général)",
           style={"fontFamily": "Segoe UI Semibold", "fontSize": "9pt", "color": MARINE})
    y = 122
    for cle, colonne, libelle, titre, h in [
        ("categorie", "Categorie", "Catégorie", "Part du CA par catégorie (colonne Categorie)", 400),
        ("famille", "Famille_Produit", "Famille", "Part du CA par famille (colonne FAMILLE_EXT)", 600),
        ("sous_famille", "Sous_Famille", "Sous-famille", "Part du CA par sous-famille (colonne SS_FAMILLE_EXT)", 700),
    ]:
        p.matrice_analyse(f"analyse_{cle}", 24, y, 1552, h, colonne, libelle, titre)
        y += h + 16
    p.hauteur = y + 10
    return p


# ====================================================================== pages Paramètres et Contrôle
def page_parametres() -> Page:
    p = Page("Parametres", "Paramètres", 1600, 1100)
    p.fond("titre_f", 0, 0, 1600, 70, BANDEAU, False, 0)
    p.carte("titre", 24, 14, 760, 40, "Titre paramètres", 18, BANDEAU_TX, "Segoe UI Bold")
    p.zone("aide", 24, 84, 1552, 44, fond=CARTE,
           texte_zone="Les paramètres se modifient dans Carnet_Modele.xlsx puis Accueil › Actualiser. Chemins des fichiers : Accueil › Transformer les données › Modifier les paramètres "
                      "(CheminParametres = Carnet_Modele.xlsx · CheminDonnees = export du carnet · CheminReferentiel = classeur PMC CA 2026).",
           style={"fontFamily": "Segoe UI", "fontSize": "10pt", "color": TEXTE})
    p.tableau("param_generaux", 24, 140, 1000, 560,
              [(col("Param_Liste", "Parametre"), "Paramètre"), (col("Param_Liste", "Valeur"), "Valeur"), (col("Param_Liste", "Description"), "Description")],
              (col("Param_Liste", "Parametre"), "Ascending"), "Paramètres généraux (feuille Parametres_Generaux)")
    p.tableau("param_reseaux", 1040, 344, 536, 170,
              [(col("Reseaux", "Reseau"), "Réseau (export)"), (col("Reseaux", "DAS"), "DAS")],
              (col("Reseaux", "DAS"), "Ascending"), "Réseaux → DAS (feuille Reseaux)")
    p.tableau("param_segments", 1040, 140, 536, 190,
              [(col("Segments", "Libelle"), "Colonne"), (col("Segments", "Niveau"), "Niveau"), (col("Segments", "Valeur"), "Valeur dans les données")],
              (col("Segments", "Libelle"), "Ascending"), "Colonnes de cartes (feuille Colonnes_Cartes)")
    p.tableau("param_statuts", 1040, 528, 536, 172,
              [(col("Statuts", "Code"), "Code"), (col("Statuts", "Libelle"), "Libellé"), (col("Statuts", "Afficher"), "Affiché"), (col("Statuts", "Couleur"), "Couleur")],
              (col("Statuts", "Libelle"), "Ascending"), "Statuts d'expédition (feuille Statuts)")
    p.tableau("param_colonnes", 24, 714, 1552, 370,
              [(col("Param_Colonnes", "Champ_Modele"), "Champ du modèle"), (col("Param_Colonnes", "Colonne_Source"), "Colonne de votre export"),
               (col("Param_Colonnes", "Type"), "Type"), (col("Param_Colonnes", "Obligatoire"), "Obligatoire"), (col("Param_Colonnes", "Description"), "Description")],
              (col("Param_Colonnes", "Champ_Modele"), "Ascending"), "Correspondance des colonnes (feuille Parametres_Colonnes)")
    p.tableau("param_lignes_produit", 24, 1100, 1552, 520,
              [(col("Lignes_Produit", "Perimetre"), "Périmètre"), (col("Lignes_Produit", "Libelle_Affiche"), "Ligne produit"),
               (col("Lignes_Produit", "Colonne_Source"), "Colonne PMC CA 2026"), (col("Lignes_Produit", "Valeur_Cible"), "Valeur recherchée")],
              (col("Lignes_Produit", "Libelle_Affiche"), "Ascending"), "Lignes produit par périmètre (feuille Lignes_Produit)")
    p.hauteur = 1640
    return p


def filtre_valeur(table: str, colonne: str, valeur: str) -> dict:
    return {"filters": [{
        "name": ident("val", table, colonne, valeur),
        "field": col(table, colonne),
        "type": "Categorical",
        "filter": {"Version": 2, "From": [{"Name": "t", "Entity": table, "Type": 0}],
                   "Where": [{"Condition": {"In": {"Expressions": [{"Column": {"Expression": {"SourceRef": {"Source": "t"}}, "Property": colonne}}],
                                                   "Values": [[{"Literal": {"Value": "'" + valeur.replace("'", "''") + "'"}}]]}}}]},
        "howCreated": "User",
    }]}


def page_controle() -> Page:
    p = Page("Controle", "Contrôle", 1600, 1000)
    p.fond("titre_f", 0, 0, 1600, 70, BANDEAU, False, 0)
    p.carte("titre", 24, 14, 900, 40, "Titre contrôle", 18, BANDEAU_TX, "Segoe UI Bold")
    cartes = [("Nb lignes export", "Lignes dans l'export", MARINE), ("Montant export M", "Montant total de l'export", MARINE),
              ("Nb lignes hors horizon", "Lignes au-delà de M+1 (hors carnet)", ORANGE), ("Montant hors horizon M", "Montant au-delà de M+1", ORANGE),
              ("Nb lignes sans date d'origine", "Lignes sans date d'origine", "#B91C1C"),
              ("Nb lignes réseau non affecté", "Lignes : réseau absent de la feuille Reseaux", "#B91C1C"),
              ("Nb lignes article non référencé", "Lignes : article absent de PMC CA 2026", "#B91C1C"),
              ("Nb articles non référencés", "Articles absents de PMC CA 2026", "#B91C1C"),
              ("Nb lignes statut inconnu", "Lignes : statut absent de la feuille Statuts", ORANGE),
              ("Nb lignes montant nul ou négatif", "Lignes à montant ≤ 0", ORANGE)]
    for i, (m, titre, coul) in enumerate(cartes):
        x, y = 24 + (i % 5) * 312, 92 + (i // 5) * 104
        p.carte(f"ctrl_{i + 1}", x, y, 300, 92, m, 20, coul, "Segoe UI Bold", titre=titre, fond=CARTE, bordure=True)
    yt = 312
    p.tableau("ctrl_echeances", 24, yt, 500, 260,
              [(col("Carnet", "Tranche_Echeance"), "Échéance (date d'origine)"), (mesure("Montant export M"), "Montant M€"),
               (mesure("Nb lignes export"), "Lignes")],
              (col("Carnet", "Tranche_Echeance"), "Ascending"), "Répartition de l'export par échéance",
              "Carnet total = Échus + Mois M + Mois M+1")
    p.tableau("ctrl_reseaux", 540, yt, 500, 660,
              [(col("Carnet", "DAS"), "DAS"), (col("Carnet", "Reseau"), "Réseau"), (mesure("Montant export M"), "Montant M€"),
               (mesure("Nb lignes export"), "Lignes")],
              (col("Carnet", "DAS"), "Ascending"), "Réseaux de l'export et DAS affecté",
              "NON AFFECTÉ = réseau à ajouter dans la feuille Reseaux")
    p.tableau("ctrl_articles", 1056, yt, 520, 660,
              [(col("Carnet", "Code_Article"), "Article"), (col("Carnet", "Designation_Article"), "Description"),
               (mesure("Montant export M"), "Montant M€"), (mesure("Nb lignes export"), "Lignes")],
              (mesure("Montant export M"), "Descending"), "Articles absents du référentiel PMC CA 2026",
              "À ajouter dans PMC CA 2026 (sinon classés « Non référencé »)", filtre_valeur("Carnet", "Univers", "Non référencé"))
    p.tableau("ctrl_statuts", 24, yt + 276, 500, 384,
              [(col("Carnet", "Code_Statut"), "Statut Expéd"), (col("Carnet", "Libelle_Statut"), "Libellé"),
               (mesure("Montant export M"), "Montant M€"), (mesure("Nb lignes export"), "Lignes")],
              (mesure("Montant export M"), "Descending"), "Statuts d'expédition présents dans l'export",
              "Libellé vide = code à ajouter dans la feuille Statuts")
    p.tableau("ctrl_lignes_produit", 24, 990, 1552, 520,
              [(col("Lignes_Produit", "Perimetre"), "Périmètre"), (col("Lignes_Produit", "Libelle_Affiche"), "Ligne produit"),
               (col("Lignes_Produit", "Colonne_Source"), "Colonne PMC CA 2026"), (col("Lignes_Produit", "Valeur_Cible"), "Valeur recherchée"),
               (mesure("Nb lignes export (ligne)"), "Lignes trouvées"), (mesure("Correspondance (ligne)"), "Statut")],
              (col("Lignes_Produit", "Libelle_Affiche"), "Ascending"), "Lignes produit : correspondance avec les données",
              "« Aucune ligne trouvée » = valeur absente du référentiel ou mal orthographiée (feuille Lignes_Produit, colonne Valeur)", None,
              [("Mesures.Correspondance (ligne)", "Couleur correspondance (ligne)", None)])
    p.hauteur = 1530
    return p


# ====================================================================== écriture du projet
def ecrire_json(chemin: Path, contenu: dict) -> None:
    chemin.parent.mkdir(parents=True, exist_ok=True)
    chemin.write_text(json.dumps(contenu, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def plateforme(type_, nom) -> dict:
    return {"$schema": S_PLATFORM, "metadata": {"type": type_, "displayName": nom},
            "config": {"version": "2.0", "logicalId": str(uuid.uuid5(uuid.NAMESPACE_URL, f"carnet-pmc/{type_}"))}}


def ecrire_modele(dossier: Path) -> None:
    ecrire_json(dossier / "definition.pbism", {"$schema": S_PBISM, "version": "4.2", "settings": {}})
    ecrire_json(dossier / ".platform", plateforme("SemanticModel", NOM))
    d = dossier / "definition"
    (d / "tables").mkdir(parents=True, exist_ok=True)
    (d / "database.tmdl").write_text("database\n\tcompatibilityLevel: 1601\n\n", encoding="utf-8")
    objets = objets_modele()

    def desindente(t: str) -> str:
        return "\n".join(l[1:] if l.startswith(T) else l for l in t.splitlines()) + "\n"

    tables = [n for k, n, _ in objets if k == "table"]
    requetes = [n for k, n, t in objets if k == "expression" or (k == "table" and "= calculated" not in t)]
    model = [
        "model Model",
        "\tculture: fr-FR",
        "\tdefaultPowerBIDataSourceVersion: powerBI_V3",
        "\tdiscourageImplicitMeasures",
        "\tsourceQueryCulture: fr-FR",
        "\tdataAccessOptions",
        "\t\tlegacyRedirects",
        "\t\treturnErrorValuesAsNull",
        "",
        "annotation __PBI_TimeIntelligenceEnabled = 0",
        "",
        "annotation PBI_QueryOrder = " + json.dumps(requetes, ensure_ascii=False),
        "",
    ] + [f"ref table {n}" for n in tables] + [""]
    (d / "model.tmdl").write_text("\n".join(model) + "\n", encoding="utf-8")
    (d / "expressions.tmdl").write_text("\n".join(desindente(t) for k, _, t in objets if k == "expression"), encoding="utf-8")
    (d / "relationships.tmdl").write_text("\n".join(desindente(t) for k, _, t in objets if k == "relationship"), encoding="utf-8")
    for k, n, t in objets:
        if k == "table":
            (d / "tables" / f"{n}.tmdl").write_text(desindente(t), encoding="utf-8")


def ecrire_rapport(dossier: Path, pages: list[Page]) -> list[Path]:
    fichiers = []
    ecrire_json(dossier / "definition.pbir", {"$schema": S_PBIR, "version": "4.0",
                                              "datasetReference": {"byPath": {"path": f"../{NOM}.SemanticModel"}}})
    ecrire_json(dossier / ".platform", plateforme("Report", NOM))
    d = dossier / "definition"
    ecrire_json(d / "version.json", {"$schema": S_VERSION, "version": "2.0.0"})
    fichiers.append(d / "version.json")
    ecrire_json(d / "report.json", {
        "$schema": S_REPORT,
        "themeCollection": {
            "baseTheme": {"name": "CY24SU10", "reportVersionAtImport": "5.61", "type": "SharedResources"},
            "customTheme": {"name": "theme_carnet.json", "reportVersionAtImport": "5.61", "type": "RegisteredResources"},
        },
        "layoutOptimization": "None",
        "objects": {"outspacePane": [{"properties": {"expanded": lit(False), "visible": lit(True)}}]},
        "resourcePackages": [
            {"name": "SharedResources", "type": "SharedResources", "items": [{"name": "CY24SU10", "path": "BaseThemes/CY24SU10.json", "type": "BaseTheme"}]},
            {"name": "RegisteredResources", "type": "RegisteredResources", "items": [{"name": "theme_carnet.json", "path": "theme_carnet.json", "type": "CustomTheme"}]},
        ],
        "settings": {"useStylableVisualContainerHeader": True, "exportDataMode": "AllowSummarizedAndUnderlying",
                     "defaultDrillFilterOtherVisuals": True, "allowChangeFilterTypes": True, "useEnhancedTooltips": True},
    })
    fichiers.append(d / "report.json")
    ecrire_json(d / "pages" / "pages.json", {"$schema": S_PAGES, "pageOrder": [pg.nom for pg in pages], "activePageName": pages[0].nom})
    fichiers.append(d / "pages" / "pages.json")
    for pg in pages:
        pg.finaliser()
        ecrire_json(d / "pages" / pg.nom / "page.json", pg.json())
        fichiers.append(d / "pages" / pg.nom / "page.json")
        for v in pg.visuels:
            f = d / "pages" / pg.nom / "visuals" / v["name"] / "visual.json"
            ecrire_json(f, v)
            fichiers.append(f)
    ressources = dossier / "StaticResources"
    (ressources / "SharedResources" / "BaseThemes").mkdir(parents=True, exist_ok=True)
    (ressources / "RegisteredResources").mkdir(parents=True, exist_ok=True)
    shutil.copy(THEME_BASE, ressources / "SharedResources" / "BaseThemes" / "CY24SU10.json")
    theme = json.loads(THEME.read_text(encoding="utf-8"))
    f = INSPIRATION / f"theme_{THEME_RAPPORT}.json"
    if THEME_RAPPORT != "carnet" and f.exists():
        v = json.loads(f.read_text(encoding="utf-8"))
        theme.update({k: v[k] for k in ("name", "dataColors", "good", "neutral", "bad", "maximum", "center", "minimum")})
    (ressources / "RegisteredResources" / "theme_carnet.json").write_text(json.dumps(theme, ensure_ascii=False, indent=2), encoding="utf-8")
    return fichiers


def valider(fichiers: list[Path], schemas: Path) -> int:
    """Valide chaque JSON contre son $schema (copie locale du dépôt microsoft/json-schemas)."""
    import jsonschema
    from referencing import Registry, Resource
    from referencing.jsonschema import DRAFT7

    registre = Registry()
    for f in schemas.rglob("*.json"):
        try:
            contenu = json.loads(f.read_text(encoding="utf-8"))
        except (json.JSONDecodeError, UnicodeDecodeError):
            continue
        ressource = Resource.from_contents(contenu, default_specification=DRAFT7)
        registre = registre.with_resource(f"{URL}/" + f.relative_to(schemas).as_posix(), ressource)
    erreurs = 0
    for f in fichiers:
        doc = json.loads(f.read_text(encoding="utf-8"))
        schema = registre.get_or_retrieve(doc["$schema"]).value.contents
        v = jsonschema.Draft7Validator(schema, registry=registre)
        for e in v.iter_errors(doc):
            erreurs += 1
            if erreurs <= 25:
                print(f"  {f.relative_to(PROJET)} : {e.json_path} : {e.message[:200]}")
    return erreurs


def main() -> None:
    if PROJET.exists():
        shutil.rmtree(PROJET)
    PROJET.mkdir(parents=True)
    ecrire_json(PROJET / f"{NOM}.pbip", {"$schema": S_PBIP, "version": "1.0",
                                          "artifacts": [{"report": {"path": f"{NOM}.Report"}}],
                                          "settings": {"enableAutoRecovery": True}})
    (PROJET / ".gitignore").write_text("**/.pbi/localSettings.json\n**/.pbi/cache.abf\n", encoding="utf-8")
    ecrire_modele(PROJET / f"{NOM}.SemanticModel")
    pages = ([page_carnet()] + [page_groupe(n, a, o) if len(o) > 1 else page_reseau(n, a, o[0], z) for n, a, o, z in PAGES_PRODUIT]
             + [page_analyse(), page_parametres(), page_controle()])
    fichiers = ecrire_rapport(PROJET / f"{NOM}.Report", pages)
    print(f"{PROJET.relative_to(RACINE)} : {sum(len(p.visuels) for p in pages)} visuels sur {len(pages)} pages")

    schemas = None
    if "--schemas" in sys.argv:
        schemas = Path(sys.argv[sys.argv.index("--schemas") + 1])
    if schemas:
        n = valider(fichiers, schemas)
        print(f"Validation schémas : {len(fichiers)} fichiers, {n} erreur(s)")
        if n:
            sys.exit(1)


if __name__ == "__main__":
    main()
