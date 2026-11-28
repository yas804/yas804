"""Génère powerbi/modele_carnet.tmdl : script à coller dans la vue TMDL de Power BI Desktop.

Le script crée en une fois : paramètres de chemin, requêtes Power Query, tables,
relations et mesures DAX. Usage : python outils/generer_tmdl.py
"""
from __future__ import annotations

import textwrap
from pathlib import Path

from generer_classeur import COLONNES

RACINE = Path(__file__).resolve().parents[1]
SORTIE = RACINE / "powerbi" / "modele_carnet.tmdl"
T = "\t"

TYPES_TMDL = {"Texte": "string", "Date": "dateTime", "Nombre": "double"}


def bloc(texte: str, niveau: int) -> str:
    lignes = textwrap.dedent(texte).strip("\n").splitlines()
    return "\n".join((T * niveau + l) if l.strip() else "" for l in lignes)


def nom(n: str) -> str:
    return n if n.replace("_", "").isalnum() and n.isascii() else "'" + n.replace("'", "''") + "'"


def colonne(n, type_, fmt=None, cache=False, tri=None, resume="none", categorie=None):
    l = [f"{T*2}column {nom(n)}", f"{T*3}dataType: {type_}"]
    if fmt:
        l.append(f"{T*3}formatString: {fmt}")
    if cache:
        l.append(f"{T*3}isHidden")
    if categorie:
        l.append(f"{T*3}dataCategory: {categorie}")
    l.append(f"{T*3}summarizeBy: {resume}")
    l.append(f"{T*3}sourceColumn: {n}")
    if tri:
        l.append(f"{T*3}sortByColumn: {tri}")
    return "\n".join(l)


def partition(nom_table, m):
    return f"{T*2}partition {nom_table} = m\n{T*3}mode: import\n{T*3}source =\n{bloc(m, 4)}"


def table(nom_table, colonnes, m, cache=False):
    entete = f"{T}table {nom_table}" + (f"\n{T*2}isHidden" if cache else "")
    return "\n\n".join([entete] + colonnes + [partition(nom_table, m)])


def mesure(n, expr, fmt=None, dossier=None, categorie=None, cache=False):
    l = [f"{T*2}measure {nom(n)} =", bloc(expr, 4)]
    if fmt:
        l.append(f"{T*3}formatString: {fmt}")
    if dossier:
        l.append(f"{T*3}displayFolder: {dossier}")
    if categorie:
        l.append(f"{T*3}dataCategory: {categorie}")
    if cache:
        l.append(f"{T*3}isHidden")
    return "\n".join(l)


# ====================================================================== M
M_PARAM_COLONNES = """
let
    Source = Excel.Workbook(File.Contents(CheminParametres), null, true),
    T = Source{[Item = "T_Colonnes", Kind = "Table"]}[Data],
    Typage = Table.TransformColumnTypes(T, {{"Champ_Modele", type text}, {"Colonne_Source", type text}, {"Type", type text}, {"Obligatoire", type text}, {"Description", type text}}),
    Lignes = Table.SelectRows(Typage, each [Champ_Modele] <> null)
in
    Lignes
"""

M_PARAMETRES = """
let
    Source = Excel.Workbook(File.Contents(CheminParametres), null, true),
    T = Source{[Item = "T_Parametres", Kind = "Table"]}[Data],
    Paires = Table.SelectRows(Table.SelectColumns(T, {"Parametre", "Valeur"}), each [Parametre] <> null),
    UneLigne = Table.FromRecords({Record.FromList(Paires[Valeur], List.Transform(Paires[Parametre], Text.Trim))}),
    Typage = Table.TransformColumnTypes(UneLigne, {
        {"Titre_Page", type text}, {"Pole", type text}, {"Direction", type text}, {"Plateforme", type text},
        {"Societe_1_Nom", type text}, {"Societe_1_Logo", type text}, {"Societe_2_Nom", type text}, {"Societe_2_Logo", type text},
        {"Date_Reference", type date}, {"Jours_Livrable_Court", Int64.Type},
        {"Seuil_Echu_Vert", type number}, {"Seuil_Echu_Orange", type number},
        {"Libelle_Revente", type text}, {"Libelle_Statut_Bloque", type text},
        {"Feuille_Donnees", type text}, {"Separateur_CSV", type text}}, "fr-FR")
in
    Typage
"""

M_PARAM_LISTE = """
let
    Source = Excel.Workbook(File.Contents(CheminParametres), null, true),
    T = Source{[Item = "T_Parametres", Kind = "Table"]}[Data],
    Lignes = Table.SelectRows(T, each [Parametre] <> null),
    Texte = Table.TransformColumns(Lignes, {{"Valeur", each
        if _ = null then "(vide)"
        else if Value.Is(_, type number) then Number.ToText(_, "G", "fr-FR")
        else let t = Text.From(_, "fr-FR") in if Text.StartsWith(t, "data:") then "(image intégrée)" else t, type text}}),
    Index = Table.AddIndexColumn(Texte, "Ordre", 1, 1, Int64.Type),
    Typage = Table.TransformColumnTypes(Index, {{"Parametre", type text}, {"Description", type text}})
in
    Typage
"""

M_PERIMETRES = """
let
    Source = Excel.Workbook(File.Contents(CheminParametres), null, true),
    T = Source{[Item = "T_Perimetres", Kind = "Table"]}[Data],
    Lignes = Table.SelectRows(T, each [Code] <> null),
    Typage = Table.TransformColumnTypes(Lignes, {{"Code", type text}, {"Libelle", type text}, {"Ordre", Int64.Type}, {"Couleur", type text}})
in
    Typage
"""

M_CARNET = """
let
    P = Parametres{0},
    JoursCourt = if P[Jours_Livrable_Court] = null then 3 else P[Jours_Livrable_Court],
    DateParDefaut = if P[Date_Reference] = null then Date.From(DateTime.LocalNow()) else P[Date_Reference],

    // 1. Lecture du fichier (Excel : feuille paramétrée ; CSV : séparateur paramétré)
    Extension = Text.Lower(List.Last(Text.Split(CheminDonnees, "."))),
    Brut =
        if Extension = "csv" then
            Csv.Document(File.Contents(CheminDonnees), [Delimiter = P[Separateur_CSV], Encoding = 65001, QuoteStyle = QuoteStyle.Csv])
        else
            Excel.Workbook(File.Contents(CheminDonnees), null, true){[Item = P[Feuille_Donnees], Kind = "Sheet"]}[Data],
    Entetes = Table.TransformColumnNames(Table.PromoteHeaders(Brut, [PromoteAllScalars = true]), Text.Trim),

    // 2. Correspondance des colonnes depuis Parametres_Colonnes
    Mapping = Table.SelectRows(Param_Colonnes, each [Colonne_Source] <> null and Text.Trim([Colonne_Source]) <> ""),
    Sources = List.Transform(Mapping[Colonne_Source], Text.Trim),
    Obligatoires = Table.SelectRows(Param_Colonnes, each [Obligatoire] = "Oui")[Champ_Modele],
    NonRenseignes = List.Difference(Obligatoires, Mapping[Champ_Modele]),
    Introuvables = List.Difference(Sources, Table.ColumnNames(Entetes)),
    Controle =
        if not List.IsEmpty(NonRenseignes) then
            error Error.Record("Paramétrage incomplet", "Champs obligatoires sans Colonne_Source : " & Text.Combine(NonRenseignes, ", "))
        else if not List.IsEmpty(Introuvables) then
            error Error.Record("Colonnes introuvables", "Colonnes absentes du fichier de données : " & Text.Combine(Introuvables, ", "))
        else
            Entetes,
    Garde = Table.SelectColumns(Controle, Sources),
    Renomme = Table.RenameColumns(Garde, List.Zip({Sources, Mapping[Champ_Modele]})),
    Manquants = List.Difference(Param_Colonnes[Champ_Modele], Table.ColumnNames(Renomme)),
    Complete = List.Accumulate(Manquants, Renomme, (t, c) => Table.AddColumn(t, c, each null)),
    Ordonne = Table.SelectColumns(Complete, Param_Colonnes[Champ_Modele]),
    Types = [Texte = type text, Date = type date, Nombre = type number],
    Typage = Table.TransformColumnTypes(Ordonne, List.Transform(Table.ToRecords(Param_Colonnes), each {[Champ_Modele], Record.FieldOrDefault(Types, [Type], type text)}), "fr-FR"),
    SansExtraction = Table.ReplaceValue(Typage, null, DateParDefaut, Replacer.ReplaceValue, {"Date_Extraction"}),
    Nettoye = Table.ReplaceValue(SansExtraction, null, 0, Replacer.ReplaceValue, {"Montant_HT"}),

    // 3. Colonnes calculées (référence = date d'extraction de chaque ligne)
    Ecart = Table.AddColumn(Nettoye, "Jours_Ecart", each if [Date_Livraison_Prevue] = null then null else Duration.Days([Date_Livraison_Prevue] - [Date_Extraction]), Int64.Type),
    Echu = Table.AddColumn(Ecart, "Est_Echu", each [Jours_Ecart] <> null and [Jours_Ecart] < 0, type logical),
    LivM = Table.AddColumn(Echu, "Est_Livrable_M", each [Date_Livraison_Prevue] <> null and [Date_Livraison_Prevue] <= Date.EndOfMonth([Date_Extraction]), type logical),
    LivCourt = Table.AddColumn(LivM, "Est_Livrable_Court", each [Jours_Ecart] <> null and [Jours_Ecart] <= JoursCourt, type logical),
    Retard = Table.AddColumn(LivCourt, "Jours_Retard", each if [Est_Echu] then -[Jours_Ecart] else 0, Int64.Type),
    Anciennete = Table.AddColumn(Retard, "Anciennete_Jours", each if [Date_Commande] = null then null else Duration.Days([Date_Extraction] - [Date_Commande]), Int64.Type),
    OrdreEch = Table.AddColumn(Anciennete, "Ordre_Echeance", each
        if [Date_Livraison_Prevue] = null then 6
        else if [Est_Echu] then 0
        else List.Min({4, (Date.Year([Date_Livraison_Prevue]) - Date.Year([Date_Extraction])) * 12 + Date.Month([Date_Livraison_Prevue]) - Date.Month([Date_Extraction])}) + 1, Int64.Type),
    TrancheEch = Table.AddColumn(OrdreEch, "Tranche_Echeance", each {"Échu", "M", "M+1", "M+2", "M+3", "> M+3", "Sans date"}{[Ordre_Echeance]}, type text),
    OrdreRet = Table.AddColumn(TrancheEch, "Ordre_Retard", each
        if not [Est_Echu] then 0 else if [Jours_Retard] <= 7 then 1 else if [Jours_Retard] <= 30 then 2 else if [Jours_Retard] <= 90 then 3 else 4, Int64.Type),
    TrancheRet = Table.AddColumn(OrdreRet, "Tranche_Retard", each {"Non échu", "1-7 j", "8-30 j", "31-90 j", "> 90 j"}{[Ordre_Retard]}, type text),
    Bloque = Table.AddColumn(TrancheRet, "Est_Bloque", each [Statut_Expedition] <> null and [Statut_Expedition] = P[Libelle_Statut_Bloque], type logical),
    Revente = Table.AddColumn(Bloque, "Est_Revente", each [Type_Flux] <> null and [Type_Flux] = P[Libelle_Revente], type logical)
in
    Revente
"""

M_EXTRACTION = """
let
    Source = Table.Distinct(Table.SelectColumns(Carnet, {"Date_Extraction"})),
    Libelle = Table.AddColumn(Source, "Libelle_Extraction", each Date.ToText([Date_Extraction], "dd/MM/yyyy"), type text),
    Tri = Table.Sort(Libelle, {{"Date_Extraction", Order.Descending}})
in
    Tri
"""

M_MESURES = """
#table(type table [Colonne = text], {})
"""

# ====================================================================== DAX
F_MONTANT = "#,0 €"
F_PCT = "0.0%"
F_JOURS = "#,0"
F_NB = "#,0"

BASE = "VAR _d = [Date extraction retenue]\nRETURN\n    CALCULATE ( {agg}, KEEPFILTERS ( Carnet[Date_Extraction] = _d ) )"

MESURES = [
    # ---- 0. Contexte
    ("Date extraction retenue", "MAX ( Extraction[Date_Extraction] )", "dd/mm/yyyy", "0. Contexte"),
    ("Date extraction précédente", """
        VAR _d = [Date extraction retenue]
        RETURN
            CALCULATE ( MAX ( Extraction[Date_Extraction] ), REMOVEFILTERS ( Extraction ), Extraction[Date_Extraction] < _d )
     """, "dd/mm/yyyy", "0. Contexte"),
    ("Titre page", "MAX ( Parametres[Titre_Page] )", None, "0. Contexte"),
    ("Bandeau en-tête", 'MAX ( Parametres[Pole] ) & "   ·   " & MAX ( Parametres[Direction] ) & "   ·   " & MAX ( Parametres[Plateforme] )', None, "0. Contexte"),
    ("Libellé extraction", '"Carnet au " & FORMAT ( [Date extraction retenue], "dd/mm/yyyy" ) & "   ·   " & FORMAT ( [Nb lignes], "#,0" ) & " lignes ouvertes"', None, "0. Contexte"),
    ("Libellé livrable court", '"Livrable à " & MAX ( Parametres[Jours_Livrable_Court] ) & " jours"', None, "0. Contexte"),
    ("Pied de page", '"Source : export ERP du " & FORMAT ( [Date extraction retenue], "dd/mm/yyyy" ) & "   ·   Carnet en cours uniquement (aucune ligne facturée)   ·   Montants HT en euros   ·   Échu = date de livraison prévue dépassée"', None, "0. Contexte"),
    ("Nom société 1", "MAX ( Parametres[Societe_1_Nom] )", None, "0. Contexte"),
    ("Nom société 2", "MAX ( Parametres[Societe_2_Nom] )", None, "0. Contexte"),
    ("Logo société 1", "MAX ( Parametres[Societe_1_Logo] )", None, "0. Contexte", "ImageUrl"),
    ("Logo société 2", "MAX ( Parametres[Societe_2_Logo] )", None, "0. Contexte", "ImageUrl"),
    ("Seuil échu vert", "MAX ( Parametres[Seuil_Echu_Vert] )", F_PCT, "0. Contexte"),
    ("Seuil échu orange", "MAX ( Parametres[Seuil_Echu_Orange] )", F_PCT, "0. Contexte"),
    # ---- 1. Carnet
    ("Carnet total", BASE.format(agg="SUM ( Carnet[Montant_HT] )"), F_MONTANT, "1. Carnet"),
    ("Carnet échu", "CALCULATE ( [Carnet total], Carnet[Est_Echu] = TRUE () )", F_MONTANT, "1. Carnet"),
    ("Carnet non échu", "[Carnet total] - [Carnet échu]", F_MONTANT, "1. Carnet"),
    ("Carnet livrable M", "CALCULATE ( [Carnet total], Carnet[Est_Livrable_M] = TRUE () )", F_MONTANT, "1. Carnet"),
    ("Carnet livrable court terme", "CALCULATE ( [Carnet total], Carnet[Est_Livrable_Court] = TRUE () )", F_MONTANT, "1. Carnet"),
    ("Carnet au-delà de M", "[Carnet total] - [Carnet livrable M]", F_MONTANT, "1. Carnet"),
    ("Carnet échu > 30 j", "CALCULATE ( [Carnet total], Carnet[Jours_Retard] > 30 )", F_MONTANT, "1. Carnet"),
    ("Carnet bloqué", "CALCULATE ( [Carnet total], Carnet[Est_Bloque] = TRUE () )", F_MONTANT, "1. Carnet"),
    ("Carnet revente", "CALCULATE ( [Carnet total], Carnet[Est_Revente] = TRUE () )", F_MONTANT, "1. Carnet"),
    # ---- 2. Ratios
    ("% échu", "DIVIDE ( [Carnet échu], [Carnet total] )", F_PCT, "2. Ratios"),
    ("% livrable M", "DIVIDE ( [Carnet livrable M], [Carnet total] )", F_PCT, "2. Ratios"),
    ("% livrable court terme", "DIVIDE ( [Carnet livrable court terme], [Carnet total] )", F_PCT, "2. Ratios"),
    ("% bloqué", "DIVIDE ( [Carnet bloqué], [Carnet total] )", F_PCT, "2. Ratios"),
    ("% échu > 30 j (sur échu)", "DIVIDE ( [Carnet échu > 30 j], [Carnet échu] )", F_PCT, "2. Ratios"),
    ("Concentration top 10 clients", """
        VAR _top = TOPN ( 10, VALUES ( Carnet[Code_Client] ), [Carnet total] )
        RETURN
            DIVIDE ( CALCULATE ( [Carnet total], _top ), [Carnet total] )
     """, F_PCT, "2. Ratios"),
    # ---- 3. Volumes & délais
    ("Nb commandes", BASE.format(agg="DISTINCTCOUNT ( Carnet[N_Commande] )"), F_NB, "3. Volumes et délais"),
    ("Nb lignes", BASE.format(agg="COUNTROWS ( Carnet )"), F_NB, "3. Volumes et délais"),
    ("Nb clients", BASE.format(agg="DISTINCTCOUNT ( Carnet[Code_Client] )"), F_NB, "3. Volumes et délais"),
    ("Nb commandes échues", "CALCULATE ( [Nb commandes], Carnet[Est_Echu] = TRUE () )", F_NB, "3. Volumes et délais"),
    ("Quantité en carnet", BASE.format(agg="SUM ( Carnet[Quantite] )"), F_NB, "3. Volumes et délais"),
    ("Valeur moyenne commande", "DIVIDE ( [Carnet total], [Nb commandes] )", F_MONTANT, "3. Volumes et délais"),
    ("Retard moyen pondéré (j)", """
        VAR _d = [Date extraction retenue]
        VAR _pondere =
            CALCULATE (
                SUMX ( Carnet, Carnet[Montant_HT] * Carnet[Jours_Retard] ),
                KEEPFILTERS ( Carnet[Date_Extraction] = _d ),
                Carnet[Est_Echu] = TRUE ()
            )
        RETURN
            DIVIDE ( _pondere, [Carnet échu] )
     """, "#,0.0", "3. Volumes et délais"),
    ("Ancienneté moyenne pondérée (j)", """
        VAR _d = [Date extraction retenue]
        VAR _pondere =
            CALCULATE (
                SUMX ( Carnet, Carnet[Montant_HT] * Carnet[Anciennete_Jours] ),
                KEEPFILTERS ( Carnet[Date_Extraction] = _d ),
                NOT ISBLANK ( Carnet[Anciennete_Jours] )
            )
        VAR _base =
            CALCULATE ( [Carnet total], NOT ISBLANK ( Carnet[Anciennete_Jours] ) )
        RETURN
            DIVIDE ( _pondere, _base )
     """, "#,0.0", "3. Volumes et délais"),
    # ---- 4. Évolution
    ("Carnet extraction précédente", """
        VAR _p = [Date extraction précédente]
        RETURN
            IF (
                NOT ISBLANK ( _p ),
                CALCULATE ( SUM ( Carnet[Montant_HT] ), REMOVEFILTERS ( Extraction ), Carnet[Date_Extraction] = _p )
            )
     """, F_MONTANT, "4. Évolution"),
    ("Échu extraction précédente", "CALCULATE ( [Carnet extraction précédente], Carnet[Est_Echu] = TRUE () )", F_MONTANT, "4. Évolution"),
    ("Variation carnet", "IF ( NOT ISBLANK ( [Date extraction précédente] ), [Carnet total] - [Carnet extraction précédente] )", "+#,0 €;-#,0 €;0 €", "4. Évolution"),
    ("Variation carnet %", "DIVIDE ( [Variation carnet], [Carnet extraction précédente] )", "+0.0%;-0.0%;0.0%", "4. Évolution"),
    ("Variation échu", "IF ( NOT ISBLANK ( [Date extraction précédente] ), [Carnet échu] - [Échu extraction précédente] )", "+#,0 €;-#,0 €;0 €", "4. Évolution"),
    ("Variation échu %", "DIVIDE ( [Variation échu], [Échu extraction précédente] )", "+0.0%;-0.0%;0.0%", "4. Évolution"),
    ("Tendance carnet", """
        VAR _v = [Variation carnet %]
        RETURN
            IF (
                ISBLANK ( _v ),
                "Pas d'extraction précédente",
                IF ( _v > 0, "▲ ", IF ( _v < 0, "▼ ", "► " ) ) & FORMAT ( _v, "+0.0%;-0.0%;0.0%" ) & " vs " & FORMAT ( [Date extraction précédente], "dd/mm" )
            )
     """, None, "4. Évolution"),
    ("Tendance échu", """
        VAR _v = [Variation échu %]
        RETURN
            IF (
                ISBLANK ( _v ),
                "Pas d'extraction précédente",
                IF ( _v > 0, "▲ ", IF ( _v < 0, "▼ ", "► " ) ) & FORMAT ( _v, "+0.0%;-0.0%;0.0%" ) & " vs " & FORMAT ( [Date extraction précédente], "dd/mm" )
            )
     """, None, "4. Évolution"),
    # ---- 5. Mise en forme conditionnelle (couleurs hexadécimales)
    ("Couleur % échu", """
        VAR _p = [% échu]
        RETURN
            SWITCH ( TRUE (),
                ISBLANK ( _p ), "#9CA3AF",
                _p <= [Seuil échu vert], "#15803D",
                _p <= [Seuil échu orange], "#D97706",
                "#B91C1C"
            )
     """, None, "5. Mise en forme"),
    ("Fond % échu", """
        VAR _p = [% échu]
        RETURN
            SWITCH ( TRUE (),
                ISBLANK ( _p ), "#FFFFFF",
                _p <= [Seuil échu vert], "#DCFCE7",
                _p <= [Seuil échu orange], "#FEF3C7",
                "#FEE2E2"
            )
     """, None, "5. Mise en forme"),
    ("Couleur tendance carnet", """
        VAR _v = [Variation carnet %]
        RETURN
            SWITCH ( TRUE (), ISBLANK ( _v ), "#6B7280", _v > 0, "#15803D", _v < 0, "#B91C1C", "#6B7280" )
     """, None, "5. Mise en forme"),
    ("Couleur tendance échu", """
        VAR _v = [Variation échu %]
        RETURN
            SWITCH ( TRUE (), ISBLANK ( _v ), "#6B7280", _v > 0, "#B91C1C", _v < 0, "#15803D", "#6B7280" )
     """, None, "5. Mise en forme"),
    ("Couleur périmètre", 'COALESCE ( MAX ( Perimetres[Couleur] ), "#1F3A5F" )', None, "5. Mise en forme"),
    # ---- 6. Contrôle des données
    ("Nb extractions", "COUNTROWS ( Extraction )", F_NB, "6. Contrôle"),
    ("Nb lignes sans date de livraison", "CALCULATE ( [Nb lignes], ISBLANK ( Carnet[Date_Livraison_Prevue] ) ) + 0", F_NB, "6. Contrôle"),
    ("Nb lignes périmètre inconnu", """
        VAR _d = [Date extraction retenue]
        RETURN
            CALCULATE (
                COUNTROWS ( Carnet ),
                KEEPFILTERS ( Carnet[Date_Extraction] = _d ),
                FILTER ( Carnet, ISBLANK ( RELATED ( Perimetres[Libelle] ) ) )
            ) + 0
     """, F_NB, "6. Contrôle"),
    ("Nb lignes montant nul ou négatif", "CALCULATE ( [Nb lignes], Carnet[Montant_HT] <= 0 ) + 0", F_NB, "6. Contrôle"),
    ("Montant lignes sans date", "CALCULATE ( [Carnet total], ISBLANK ( Carnet[Date_Livraison_Prevue] ) ) + 0", F_MONTANT, "6. Contrôle"),
]


def main() -> None:
    parties = []
    # paramètres Power Query (chemins)
    parties.append(
        f'{T}expression CheminParametres = "C:\\Carnet\\Carnet_Modele.xlsx" meta [IsParameterQuery = true, Type = "Text", IsParameterQueryRequired = true]\n'
        f"{T*2}annotation PBI_ResultType = Text"
    )
    parties.append(
        f'{T}expression CheminDonnees = "C:\\Carnet\\Carnet_Modele.xlsx" meta [IsParameterQuery = true, Type = "Text", IsParameterQueryRequired = true]\n'
        f"{T*2}annotation PBI_ResultType = Text"
    )

    parties.append(table("Param_Colonnes", [
        colonne("Champ_Modele", "string"), colonne("Colonne_Source", "string"), colonne("Type", "string"),
        colonne("Obligatoire", "string"), colonne("Description", "string")], M_PARAM_COLONNES))

    parties.append(table("Parametres", [
        colonne("Titre_Page", "string"), colonne("Pole", "string"), colonne("Direction", "string"), colonne("Plateforme", "string"),
        colonne("Societe_1_Nom", "string"), colonne("Societe_1_Logo", "string", categorie="ImageUrl"),
        colonne("Societe_2_Nom", "string"), colonne("Societe_2_Logo", "string", categorie="ImageUrl"),
        colonne("Date_Reference", "dateTime", "dd/mm/yyyy"), colonne("Jours_Livrable_Court", "int64"),
        colonne("Seuil_Echu_Vert", "double", F_PCT), colonne("Seuil_Echu_Orange", "double", F_PCT),
        colonne("Libelle_Revente", "string"), colonne("Libelle_Statut_Bloque", "string"),
        colonne("Feuille_Donnees", "string"), colonne("Separateur_CSV", "string")], M_PARAMETRES))

    parties.append(table("Param_Liste", [
        colonne("Parametre", "string", tri="Ordre"), colonne("Valeur", "string"), colonne("Description", "string"),
        colonne("Ordre", "int64", cache=True)], M_PARAM_LISTE))

    parties.append(table("Perimetres", [
        colonne("Code", "string"), colonne("Libelle", "string", tri="Ordre"), colonne("Ordre", "int64", cache=True),
        colonne("Couleur", "string", cache=True)], M_PERIMETRES))

    cols = []
    for champ, _src, type_, *_ in COLONNES:
        tt = TYPES_TMDL[type_]
        fmt = "dd/mm/yyyy" if tt == "dateTime" else (F_MONTANT if champ == "Montant_HT" else ("#,0" if tt == "double" else None))
        cols.append(colonne(champ, tt, fmt, resume="sum" if champ in ("Montant_HT", "Quantite") else "none"))
    cols += [
        colonne("Jours_Ecart", "int64", cache=True),
        colonne("Est_Echu", "boolean"),
        colonne("Est_Livrable_M", "boolean"),
        colonne("Est_Livrable_Court", "boolean"),
        colonne("Jours_Retard", "int64"),
        colonne("Anciennete_Jours", "int64"),
        colonne("Ordre_Echeance", "int64", cache=True),
        colonne("Tranche_Echeance", "string", tri="Ordre_Echeance"),
        colonne("Ordre_Retard", "int64", cache=True),
        colonne("Tranche_Retard", "string", tri="Ordre_Retard"),
        colonne("Est_Bloque", "boolean"),
        colonne("Est_Revente", "boolean"),
    ]
    parties.append(table("Carnet", cols, M_CARNET))

    parties.append(table("Extraction", [
        colonne("Date_Extraction", "dateTime", "dd/mm/yyyy"),
        colonne("Libelle_Extraction", "string", tri="Date_Extraction")], M_EXTRACTION))

    mesures = [mesure(m[0], m[1], m[2], m[3], m[4] if len(m) > 4 else None) for m in MESURES]
    parties.append("\n\n".join([f"{T}table Mesures"] + mesures + [colonne("Colonne", "string", cache=True), partition("Mesures", M_MESURES)]))

    parties.append(f"{T}relationship Carnet_Perimetres\n{T*2}fromColumn: Carnet.Perimetre\n{T*2}toColumn: Perimetres.Code")
    parties.append(f"{T}relationship Carnet_Extraction\n{T*2}fromColumn: Carnet.Date_Extraction\n{T*2}toColumn: Extraction.Date_Extraction")

    contenu = "createOrReplace\n\n" + "\n\n".join(parties) + "\n"
    SORTIE.write_text(contenu, encoding="utf-8")
    print(f"{SORTIE.relative_to(RACINE)} : {len(MESURES)} mesures")


if __name__ == "__main__":
    main()
