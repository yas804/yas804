"""Génère le modèle Power BI « Carnet de commandes – Pilotage ».

Sorties :
  powerbi/modele_carnet.tmdl : script complet (paramètres, requêtes, tables, relation, mesures)
                               à coller dans la vue TMDL de Power BI Desktop ;
  powerbi/mesures.dax        : les mêmes mesures pour la vue Requête DAX (plan B).
Usage : cd outils && python3 generer_tmdl.py
"""
from __future__ import annotations

import textwrap
from pathlib import Path

from generer_classeur import COLONNES, PARAMETRES

RACINE = Path(__file__).resolve().parents[1]
SORTIE = RACINE / "powerbi" / "modele_carnet.tmdl"
SORTIE_DAX = RACINE / "powerbi" / "mesures.dax"
T = "\t"
TYPES_TMDL = {"Texte": "string", "Date": "dateTime", "Nombre": "double"}

# Couleurs (alignées sur la maquette de référence)
VERT, VERT_F = "#15803D", "#DCFCE7"
ORANGE, ORANGE_F = "#B45309", "#FEF3C7"
ROUGE, ROUGE_F = "#B91C1C", "#FEE2E2"
GRIS = "#64748B"


def bloc(texte: str, niveau: int) -> str:
    lignes = textwrap.dedent(texte).strip("\n").splitlines()
    return "\n".join((T * niveau + l) if l.strip() else "" for l in lignes)


def nom(n: str) -> str:
    return n if n.replace("_", "").isalnum() and n.isascii() else "'" + n.replace("'", "''") + "'"


def colonne(n, type_, fmt=None, cache=False, tri=None, resume="none", categorie=None, calc=False):
    l = [f"{T*2}column {nom(n)}", f"{T*3}dataType: {type_}"]
    if fmt:
        l.append(f"{T*3}formatString: {fmt}")
    if cache:
        l.append(f"{T*3}isHidden")
    if categorie:
        l.append(f"{T*3}dataCategory: {categorie}")
    l.append(f"{T*3}summarizeBy: {resume}")
    if calc:
        l.append(f"{T*3}isNameInferred")
    l.append(f"{T*3}sourceColumn: [{n}]" if calc else f"{T*3}sourceColumn: {n}")
    if tri:
        l.append(f"{T*3}sortByColumn: {tri}")
    return "\n".join(l)


def partition(nom_table, m):
    return f"{T*2}partition {nom_table} = m\n{T*3}mode: import\n{T*3}source =\n{bloc(m, 5)}"


def table_calculee(nom_table, colonnes, dax):
    """Table calculée DAX (pas de relecture du fichier source à l'actualisation)."""
    part = f"{T*2}partition {nom_table} = calculated\n{T*3}mode: import\n{T*3}source =\n{bloc(dax, 5)}"
    return "\n\n".join([f"{T}table {nom_table}"] + colonnes + [part])


def table(nom_table, colonnes, m):
    return "\n\n".join([f"{T}table {nom_table}"] + colonnes + [partition(nom_table, m)])


# ====================================================================== Power Query (M)
M_PARAM_COLONNES = """
let
    Source = Excel.Workbook(File.Contents(CheminParametres), null, true),
    T = Source{[Item = "T_Colonnes", Kind = "Table"]}[Data],
    Typage = Table.TransformColumnTypes(T, {{"Champ_Modele", type text}, {"Colonne_Source", type text}, {"Type", type text}, {"Obligatoire", type text}, {"Description", type text}}),
    Lignes = Table.SelectRows(Typage, each [Champ_Modele] <> null)
in
    Lignes
"""

TYPES_PARAMS = {
    "Date_Reference": "type date",
    "Jours_Livrable_Court": "Int64.Type",
    "Seuil_Echu_Vert": "type number", "Seuil_Echu_Orange": "type number",
    "Seuil_Retard_Vert": "type number", "Seuil_Retard_Orange": "type number",
    "Seuil_Age_Vert": "type number", "Seuil_Age_Orange": "type number",
    "Nb_Magasins_Principaux": "Int64.Type", "Nb_Familles_Principales": "Int64.Type", "Nb_Categories_Principales": "Int64.Type",
}
TYPES_TMDL_PARAMS = {"type date": "dateTime", "Int64.Type": "int64", "type number": "double", "type text": "string"}


def type_param(p):
    return TYPES_PARAMS.get(p, "type text")


M_PARAMETRES = """
let
    Source = Excel.Workbook(File.Contents(CheminParametres), null, true),
    T = Source{[Item = "T_Parametres", Kind = "Table"]}[Data],
    Paires = Table.SelectRows(Table.SelectColumns(T, {"Parametre", "Valeur"}), each [Parametre] <> null),
    UneLigne = Table.FromRecords({Record.FromList(Paires[Valeur], List.Transform(Paires[Parametre], Text.Trim))}),
    Typage = Table.TransformColumnTypes(UneLigne, {
        %s}, "fr-FR")
in
    Typage
""" % ",\n        ".join(f'{{"{p}", {type_param(p)}}}' for p, *_ in PARAMETRES)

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

M_STATUTS = """
let
    Source = Excel.Workbook(File.Contents(CheminParametres), null, true),
    T = Source{[Item = "T_Statuts", Kind = "Table"]}[Data],
    Lignes = Table.SelectRows(T, each [Code] <> null),
    CodeTexte = Table.TransformColumns(Lignes, {{"Code", each Text.Trim(Text.From(_, "fr-FR")), type text}}),
    Typage = Table.TransformColumnTypes(CodeTexte, {{"Libelle", type text}, {"Afficher", type text}, {"Ordre", Int64.Type}, {"Couleur", type text}})
in
    Typage
"""

M_SEGMENTS = """
let
    Source = Excel.Workbook(File.Contents(CheminParametres), null, true),
    T = Source{[Item = "T_Segments", Kind = "Table"]}[Data],
    Lignes = Table.SelectRows(T, each [Libelle] <> null),
    Typage = Table.TransformColumnTypes(Lignes, {{"Ordre", Int64.Type}, {"Libelle", type text}, {"Niveau", type text}, {"Valeur", type text}, {"Couleur", type text}})
in
    Typage
"""

M_CARNET = """
let
    // 0. Paramètres lus directement dans le classeur (requête autonome : évite l'erreur Formula.Firewall)
    Classeur = Excel.Workbook(File.Contents(CheminParametres), null, true),
    TParam = Table.SelectRows(Classeur{[Item = "T_Parametres", Kind = "Table"]}[Data], each [Parametre] <> null),
    P = Record.FromList(TParam[Valeur], List.Transform(TParam[Parametre], Text.Trim)),
    Param_Colonnes = Table.Buffer(Table.SelectRows(Table.TransformColumnTypes(Classeur{[Item = "T_Colonnes", Kind = "Table"]}[Data],
        {{"Champ_Modele", type text}, {"Colonne_Source", type text}, {"Type", type text}, {"Obligatoire", type text}}), each [Champ_Modele] <> null)),
    Statuts = Table.Buffer(Table.TransformColumns(Table.SelectRows(Classeur{[Item = "T_Statuts", Kind = "Table"]}[Data], each [Code] <> null),
        {{"Code", each Text.Trim(Text.From(_, "fr-FR")), type text}})),
    CodeBloque = Text.Trim(Text.From(P[Code_Statut_Bloque], "fr-FR")),
    JoursCourt = if P[Jours_Livrable_Court] = null then 3 else P[Jours_Livrable_Court],
    DateParDefaut = if P[Date_Reference] = null then Date.From(DateTime.LocalNow()) else Date.From(P[Date_Reference]),

    // 1. Lecture du fichier (Excel : feuille paramétrée ; CSV : séparateur paramétré)
    Extension = Text.Lower(List.Last(Text.Split(CheminDonnees, "."))),
    Brut =
        if Extension = "csv" then
            Csv.Document(File.Contents(CheminDonnees), [Delimiter = P[Separateur_CSV], Encoding = 65001, QuoteStyle = QuoteStyle.Csv])
        else
            Excel.Workbook(File.Contents(CheminDonnees), null, true){[Item = P[Feuille_Donnees], Kind = "Sheet"]}[Data],
    Entetes = Table.TransformColumnNames(Table.PromoteHeaders(Brut, [PromoteAllScalars = true]), Text.Trim),

    // 2. Correspondance des colonnes (feuille Parametres_Colonnes)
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
    Nettoye = Table.TransformColumns(Typage, {
        {"Date_Extraction", each if _ = null then DateParDefaut else _, type date},
        {"Montant_HT", each if _ = null then 0 else _, type number},
        {"Code_Statut", each if _ = null then null else Text.Trim(_), type text}}),
    Base = Table.Buffer(Nettoye),

    // 3. Indicateurs par ligne (référence = date d'extraction de la ligne, calcul sur la date d'origine)
    Ecart = Table.AddColumn(Base, "Jours_Ecart", each if [Date_Livraison_Origine] = null then null else Duration.Days([Date_Livraison_Origine] - [Date_Extraction]), Int64.Type),
    Echu = Table.AddColumn(Ecart, "Est_Echu", each [Jours_Ecart] <> null and [Jours_Ecart] < 0, type logical),
    LivM = Table.AddColumn(Echu, "Est_Livrable_M", each [Date_Livraison_Origine] <> null and [Date_Livraison_Origine] <= Date.EndOfMonth([Date_Extraction]), type logical),
    LivCourt = Table.AddColumn(LivM, "Est_Livrable_Court", each [Jours_Ecart] <> null and [Jours_Ecart] <= JoursCourt, type logical),
    Retard = Table.AddColumn(LivCourt, "Jours_Retard", each if [Est_Echu] then -[Jours_Ecart] else 0, Int64.Type),
    Age = Table.AddColumn(Retard, "Age_Jours", each if [Date_Commande] = null then null else Duration.Days([Date_Extraction] - [Date_Commande]), Int64.Type),
    Bloque = Table.AddColumn(Age, "Est_Bloque", each [Code_Statut] <> null and [Code_Statut] = CodeBloque, type logical),

    // 4. Statuts d'expédition (feuille Statuts) : libellé, regroupement « Autres », couleur
    AvecStatut = Table.NestedJoin(Bloque, {"Code_Statut"}, Statuts, {"Code"}, "S", JoinKind.LeftOuter),
    Etendu = Table.ExpandTableColumn(AvecStatut, "S", {"Libelle", "Afficher", "Ordre", "Couleur"}, {"Libelle_Statut", "S_Afficher", "S_Ordre", "Couleur_Statut"}),
    StatutAff = Table.AddColumn(Etendu, "Statut_Affiche", each
        if [S_Afficher] = "Oui" then [Libelle_Statut] & " (" & [Code_Statut] & ")" else "Autres statuts (regroupés)", type text),
    StatutOrdre = Table.AddColumn(StatutAff, "Ordre_Statut", each if [S_Afficher] = "Oui" then [S_Ordre] else 99, Int64.Type),
    StatutCouleur = Table.TransformColumns(StatutOrdre, {{"Couleur_Statut", each if _ = null then "#94A3B8" else _, type text}}),
    SansTech = Table.RemoveColumns(StatutCouleur, {"S_Afficher", "S_Ordre"}),

    // 5. Regroupements « principaux + Autres » (classés sur la dernière extraction)
    Derniere = List.Max(Base[Date_Extraction]),
    Recents = Table.Buffer(Table.SelectRows(Base, each [Date_Extraction] = Derniere)),
    Principaux = (col as text, n as nullable number) as list =>
        let
            G = Table.Group(Table.SelectRows(Recents, each Record.Field(_, col) <> null), {col}, {{"M", each List.Sum([Montant_HT]), type number}}),
            S = Table.Sort(G, {{"M", Order.Descending}})
        in
            List.Buffer(List.FirstN(Table.Column(S, col), if n = null then 3 else n)),
    TopMag = Principaux("Magasin_Usine", P[Nb_Magasins_Principaux]),
    TopFam = Principaux("Famille_Produit", P[Nb_Familles_Principales]),
    TopCat = Principaux("Categorie", P[Nb_Categories_Principales]),
    Groupe = (t as table, src as text, top as list, autres as text, nomG as text, nomO as text) as table =>
        let
            A = Table.AddColumn(t, nomG, each let v = Record.Field(_, src) in if List.Contains(top, v) then v else autres, type text),
            B = Table.AddColumn(A, nomO, each let i = List.PositionOf(top, Record.Field(_, src)) in if i < 0 then 99 else i + 1, Int64.Type)
        in
            B,
    G1 = Groupe(SansTech, "Magasin_Usine", TopMag, "Autres", "Magasin_Groupe", "Ordre_Magasin"),
    G2 = Groupe(G1, "Famille_Produit", TopFam, "Autres familles", "Famille_Groupe", "Ordre_Famille"),
    G3 = Groupe(G2, "Categorie", TopCat, "Autres catégories", "Categorie_Groupe", "Ordre_Categorie")
in
    G3
"""

M_EXTRACTION = """
let
    Source = Table.Distinct(Table.SelectColumns(Carnet, {"Date_Extraction"})),
    Libelle = Table.AddColumn(Source, "Libelle_Extraction", each Date.ToText([Date_Extraction], "dd/MM/yyyy"), type text),
    Tri = Table.Sort(Libelle, {{"Date_Extraction", Order.Ascending}})
in
    Tri
"""

M_COLONNES_MATRICE = """
let
    Familles = Table.Distinct(Table.SelectColumns(Carnet, {"Famille_Groupe", "Ordre_Famille"})),
    Renomme = Table.RenameColumns(Familles, {{"Famille_Groupe", "Colonne"}, {"Ordre_Famille", "Ordre"}}),
    Type = Table.AddColumn(Renomme, "Type", each "Famille", type text),
    Fixes = #table(type table [Colonne = text, Ordre = Int64.Type, Type = text], {{"Total", 101, "Total"}, {"Échu", 102, "Échu"}, {"% échu", 103, "% échu"}}),
    Tout = Table.Combine({Type, Fixes})
in
    Tout
"""

DAX_EXTRACTION = """
ADDCOLUMNS (
    DISTINCT ( SELECTCOLUMNS ( Carnet, "Date_Extraction", Carnet[Date_Extraction] ) ),
    "Libelle_Extraction", FORMAT ( [Date_Extraction], "dd/mm/yyyy" )
)
"""

DAX_COLONNES_MATRICE = """
UNION (
    SELECTCOLUMNS (
        SUMMARIZE ( Carnet, Carnet[Famille_Groupe], Carnet[Ordre_Famille] ),
        "Colonne", Carnet[Famille_Groupe],
        "Ordre", Carnet[Ordre_Famille],
        "Type", "Famille"
    ),
    DATATABLE (
        "Colonne", STRING, "Ordre", INTEGER, "Type", STRING,
        { { "Total", 101, "Total" }, { "Échu", 102, "Échu" }, { "% échu", 103, "% échu" } }
    )
)
"""

M_MESURES = "#table(type table [Colonne = text], {})"

# ====================================================================== DAX
F_EUR = "#,0 €"
F_PCT = "0.0 %"
F_J = "#,0.0"
F_NB = "#,0"

BASE = """
VAR _d = [Date extraction retenue]
RETURN
    CALCULATE ( {agg}, KEEPFILTERS ( Carnet[Date_Extraction] = _d ) )
"""


def pastille(mesure_val, seuil_v, seuil_o, vert, orange, rouge, strict=True, vide="#FFFFFF"):
    op = "<" if strict else "<="
    return f"""
        VAR _v = {mesure_val}
        RETURN
            SWITCH ( TRUE (),
                ISBLANK ( _v ), "{vide}",
                _v {op} {seuil_v}, "{vert}",
                _v {op} {seuil_o}, "{orange}",
                "{rouge}"
            )
    """


MESURES: list[tuple] = [
    # ---------------------------------------------------------------- 0. Contexte
    ("Date extraction retenue", "MAX ( Extraction[Date_Extraction] )", "dd/mm/yyyy", "0. Contexte"),
    ("Date extraction M-1", """
        VAR _d = [Date extraction retenue]
        RETURN
            CALCULATE ( MAX ( Extraction[Date_Extraction] ), REMOVEFILTERS ( Extraction ), Extraction[Date_Extraction] <= EOMONTH ( _d, -1 ) )
     """, "dd/mm/yyyy", "0. Contexte"),
    ("Titre page", "MAX ( Parametres[Titre_Page] )", None, "0. Contexte"),
    ("Bandeau", '"Pôle " & MAX ( Parametres[Pole] ) & "  ·  " & MAX ( Parametres[Direction] ) & "  ·  " & MAX ( Parametres[Plateforme] )', None, "0. Contexte"),
    ("Libellé pôle", '"Pôle " & MAX ( Parametres[Pole] )', None, "0. Contexte"),
    ("Libellé mise à jour", '"Mise à jour " & FORMAT ( [Date extraction retenue], "dd/mm/yyyy" )', None, "0. Contexte"),
    ("Libellé société 1", '"Société " & MAX ( Parametres[Societe_1_Code] )', None, "0. Contexte"),
    ("Libellé société 2", '"Société " & MAX ( Parametres[Societe_2_Code] )', None, "0. Contexte"),
    ("Nom société 1", "MAX ( Parametres[Societe_1_Nom] )", None, "0. Contexte"),
    ("Nom société 2", "MAX ( Parametres[Societe_2_Nom] )", None, "0. Contexte"),
    ("Logo société 1", "MAX ( Parametres[Societe_1_Logo] )", None, "0. Contexte", "ImageUrl"),
    ("Logo société 2", "MAX ( Parametres[Societe_2_Logo] )", None, "0. Contexte", "ImageUrl"),
    ("Libellé livrable court", '"Livrable " & MAX ( Parametres[Jours_Livrable_Court] ) & " jours"', None, "0. Contexte"),
    ("Seuil échu vert", "MAX ( Parametres[Seuil_Echu_Vert] )", F_PCT, "0. Contexte"),
    ("Seuil échu orange", "MAX ( Parametres[Seuil_Echu_Orange] )", F_PCT, "0. Contexte"),
    ("Seuil retard vert", "MAX ( Parametres[Seuil_Retard_Vert] )", F_NB, "0. Contexte"),
    ("Seuil retard orange", "MAX ( Parametres[Seuil_Retard_Orange] )", F_NB, "0. Contexte"),
    ("Seuil âge vert", "MAX ( Parametres[Seuil_Age_Vert] )", F_NB, "0. Contexte"),
    ("Seuil âge orange", "MAX ( Parametres[Seuil_Age_Orange] )", F_NB, "0. Contexte"),
    ("Libellé seuil échu", '"seuil vert < " & FORMAT ( [Seuil échu vert], "0.0 %" )', None, "0. Contexte"),
    ("Libellé seuil retard", '"vert ≤ " & [Seuil retard vert] & " j · orange ≤ " & [Seuil retard orange] & " j"', None, "0. Contexte"),
    ("Libellé seuil âge", '"vert ≤ " & [Seuil âge vert] & " j · orange ≤ " & [Seuil âge orange] & " j"', None, "0. Contexte"),
    ("Libellé commandes échues", '"dont échues : " & FORMAT ( [Nb commandes échues], "#,0" ) & " (" & FORMAT ( [% commandes échues], "0.0 %" ) & ")"', None, "0. Contexte"),
    ("Libellé bloqué", '"Statut bloqué " & MAX ( Parametres[Code_Statut_Bloque] ) & " · suivi prioritaire"', None, "0. Contexte"),
    ("Titre carte bloqué", '"Carnet bloqué (statut " & MAX ( Parametres[Code_Statut_Bloque] ) & ")"', None, "0. Contexte"),
    ("Pied de page", """
        "Mise en forme conditionnelle : pastille % échu verte < " & FORMAT ( [Seuil échu vert], "0.0 %" )
            & " · orange < " & FORMAT ( [Seuil échu orange], "0.0 %" )
            & " · rouge au-delà (seuils modifiables dans la page Paramètres). Dates calculées sur la date d'origine. Extraction du "
            & FORMAT ( [Date extraction retenue], "dd/mm/yyyy" ) & " – carnet en cours uniquement (aucune ligne facturée)."
     """, None, "0. Contexte"),
    # ---------------------------------------------------------------- 1. Carnet
    ("Carnet total", BASE.format(agg="SUM ( Carnet[Montant_HT] )"), F_EUR, "1. Carnet"),
    ("Carnet livrable (échus + mois)", "CALCULATE ( [Carnet total], Carnet[Est_Livrable_M] = TRUE () )", F_EUR, "1. Carnet"),
    ("Livrable 3 jours", "CALCULATE ( [Carnet total], Carnet[Est_Livrable_Court] = TRUE () )", F_EUR, "1. Carnet"),
    ("Carnet échus", "CALCULATE ( [Carnet total], Carnet[Est_Echu] = TRUE () )", F_EUR, "1. Carnet"),
    ("Reste du carnet", "[Carnet total] - [Carnet échus]", F_EUR, "1. Carnet"),
    ("Carnet bloqué", "CALCULATE ( [Carnet total], Carnet[Est_Bloque] = TRUE () )", F_EUR, "1. Carnet"),
    # ---------------------------------------------------------------- 2. Ratios
    ("% échu", "DIVIDE ( [Carnet échus], [Carnet total] )", F_PCT, "2. Ratios"),
    ("Part livrable 3 jours", "DIVIDE ( [Livrable 3 jours], [Carnet total] )", F_PCT, "2. Ratios"),
    ("% livrable (échus + mois)", "DIVIDE ( [Carnet livrable (échus + mois)], [Carnet total] )", F_PCT, "2. Ratios"),
    ("% bloqué", "DIVIDE ( [Carnet bloqué], [Carnet total] )", F_PCT, "2. Ratios"),
    ("% du carnet (statut)", """
        DIVIDE (
            [Carnet total],
            CALCULATE ( [Carnet total], REMOVEFILTERS ( Carnet[Statut_Affiche], Carnet[Ordre_Statut], Carnet[Code_Statut], Carnet[Libelle_Statut] ) )
        )
     """, F_PCT, "2. Ratios"),
    ("% commandes échues", "DIVIDE ( [Nb commandes échues], [Nb commandes] )", F_PCT, "2. Ratios"),
    # ---------------------------------------------------------------- 3. Volumes et délais
    ("Nb commandes", BASE.format(agg="DISTINCTCOUNT ( Carnet[N_Commande] )"), F_NB, "3. Volumes et délais"),
    ("Nb commandes échues", "CALCULATE ( [Nb commandes], Carnet[Est_Echu] = TRUE () )", F_NB, "3. Volumes et délais"),
    ("Nb lignes", BASE.format(agg="COUNTROWS ( Carnet )"), F_NB, "3. Volumes et délais"),
    ("Nb clients", BASE.format(agg="DISTINCTCOUNT ( Carnet[Code_Client] )"), F_NB, "3. Volumes et délais"),
    ("Retard moyen des échus (j)", """
        VAR _d = [Date extraction retenue]
        VAR _pondere =
            CALCULATE (
                SUMX ( Carnet, Carnet[Montant_HT] * Carnet[Jours_Retard] ),
                KEEPFILTERS ( Carnet[Date_Extraction] = _d ),
                Carnet[Est_Echu] = TRUE ()
            )
        RETURN
            DIVIDE ( _pondere, [Carnet échus] )
     """, F_J, "3. Volumes et délais"),
    ("Âge moyen du carnet (j)", """
        VAR _d = [Date extraction retenue]
        VAR _pondere =
            CALCULATE (
                SUMX ( Carnet, Carnet[Montant_HT] * Carnet[Age_Jours] ),
                KEEPFILTERS ( Carnet[Date_Extraction] = _d ),
                NOT ISBLANK ( Carnet[Age_Jours] )
            )
        VAR _base = CALCULATE ( [Carnet total], NOT ISBLANK ( Carnet[Age_Jours] ) )
        RETURN
            DIVIDE ( _pondere, _base )
     """, F_J, "3. Volumes et délais"),
]

# ---------------------------------------------------------------- 4. Évolution vs M-1 (4 indicateurs des cartes)
for base, hausse_bonne in [("Carnet total", True), ("Carnet livrable (échus + mois)", True), ("Livrable 3 jours", True), ("Carnet échus", False)]:
    MESURES += [
        (f"{base} M-1", f"""
            VAR _p = [Date extraction M-1]
            RETURN
                IF ( NOT ISBLANK ( _p ), CALCULATE ( [{base}], REMOVEFILTERS ( Extraction ), Extraction[Date_Extraction] = _p ) )
         """, F_EUR, "4. Évolution vs M-1"),
        (f"Var. {base} vs M-1", f"DIVIDE ( [{base}] - [{base} M-1], [{base} M-1] )", "+0 %;-0 %;0 %", "4. Évolution vs M-1"),
        (f"Tendance {base}", f"""
            VAR _v = [Var. {base} vs M-1]
            RETURN
                IF (
                    ISBLANK ( _v ),
                    "pas d'historique M-1",
                    IF ( _v > 0, "▲ ", IF ( _v < 0, "▼ ", "► " ) ) & FORMAT ( ABS ( _v ) * 100, "0" ) & " % vs M-1"
                )
         """, None, "4. Évolution vs M-1"),
        (f"Couleur tendance {base}", f"""
            VAR _v = [Var. {base} vs M-1]
            RETURN
                SWITCH ( TRUE (), ISBLANK ( _v ) || _v = 0, "{GRIS}", _v > 0, "{VERT if hausse_bonne else ROUGE}", "{ROUGE if hausse_bonne else VERT}" )
         """, None, "4. Évolution vs M-1"),
    ]

# ---------------------------------------------------------------- 5. Mise en forme conditionnelle (définies plus bas)
CARTES = ["Carnet total", "Carnet livrable (échus + mois)", "Livrable 3 jours", "Carnet échus", "% échu"]
CARTES_TXT = [f"Tendance {b}" for b in CARTES[:4]] + [f"Couleur tendance {b}" for b in CARTES[:4]] + ["Couleur % échu", "Fond % échu"]


def par_colonne(m: str) -> str:
    return f"""
        VAR _niv = SELECTEDVALUE ( Segments[Niveau] )
        VAR _val = SELECTEDVALUE ( Segments[Valeur] )
        RETURN
            SWITCH ( _niv,
                "DAS", CALCULATE ( [{m}], KEEPFILTERS ( TREATAS ( {{ _val }}, Carnet[DAS] ) ) ),
                "Réseau", CALCULATE ( [{m}], KEEPFILTERS ( TREATAS ( {{ _val }}, Carnet[Reseau] ) ) ),
                [{m}]
            )
    """
MESURES += [
    ("Couleur % échu", pastille("[% échu]", "[Seuil échu vert]", "[Seuil échu orange]", VERT, ORANGE, ROUGE, vide=GRIS), None, "5. Mise en forme"),
    ("Fond % échu", pastille("[% échu]", "[Seuil échu vert]", "[Seuil échu orange]", VERT_F, ORANGE_F, ROUGE_F), None, "5. Mise en forme"),
    ("Couleur retard", pastille("[Retard moyen des échus (j)]", "[Seuil retard vert]", "[Seuil retard orange]", VERT, ORANGE, ROUGE, strict=False, vide=GRIS), None, "5. Mise en forme"),
    ("Fond retard", pastille("[Retard moyen des échus (j)]", "[Seuil retard vert]", "[Seuil retard orange]", VERT_F, ORANGE_F, ROUGE_F, strict=False), None, "5. Mise en forme"),
    ("Couleur âge", pastille("[Âge moyen du carnet (j)]", "[Seuil âge vert]", "[Seuil âge orange]", VERT, ORANGE, ROUGE, strict=False, vide=GRIS), None, "5. Mise en forme"),
    ("Fond âge", pastille("[Âge moyen du carnet (j)]", "[Seuil âge vert]", "[Seuil âge orange]", VERT_F, ORANGE_F, ROUGE_F, strict=False), None, "5. Mise en forme"),
    ("Fond bloqué", f'IF ( [Carnet bloqué] > 0, "{ROUGE_F}", "#FFFFFF" )', None, "5. Mise en forme"),
    ("Couleur statut", 'COALESCE ( MAX ( Carnet[Couleur_Statut] ), "#94A3B8" )', None, "5. Mise en forme"),
    ("Valeur matrice", """
        VAR _type = SELECTEDVALUE ( Colonnes_Matrice[Type] )
        VAR _col = SELECTEDVALUE ( Colonnes_Matrice[Colonne] )
        RETURN
            SWITCH ( _type,
                "Famille", CALCULATE ( [Carnet total], KEEPFILTERS ( TREATAS ( { _col }, Carnet[Famille_Groupe] ) ) ) / 1000000,
                "Total", [Carnet total] / 1000000,
                "Échu", [Carnet échus] / 1000000,
                "% échu", [% échu]
            )
     """, None, "5. Mise en forme", None,
     'IF ( SELECTEDVALUE ( Colonnes_Matrice[Type] ) = "% échu", "0.0 %", "#,0.0" )'),
    ("Fond matrice", f"""
        VAR _type = SELECTEDVALUE ( Colonnes_Matrice[Type] )
        VAR _v = [Valeur matrice]
        VAR _max =
            MAXX (
                CROSSJOIN ( ALLSELECTED ( Carnet[Magasin_Groupe] ), FILTER ( ALLSELECTED ( Colonnes_Matrice ), Colonnes_Matrice[Type] = "Famille" ) ),
                [Valeur matrice]
            )
        VAR _r = DIVIDE ( _v, _max )
        RETURN
            SWITCH ( TRUE (),
                _type = "% échu", [Fond % échu],
                NOT ISINSCOPE ( Carnet[Magasin_Groupe] ), "#EEF2F7",
                _type <> "Famille" || ISBLANK ( _v ), "#FFFFFF",
                _r >= 0.8, "#8FB0DC",
                _r >= 0.6, "#A9C2E5",
                _r >= 0.4, "#C3D5EE",
                _r >= 0.2, "#DCE6F5",
                "#EEF3FA"
            )
     """, None, "5. Mise en forme"),
    ("Couleur police matrice", f"""
        SWITCH ( SELECTEDVALUE ( Colonnes_Matrice[Type] ),
            "Échu", "{ORANGE}",
            "% échu", [Couleur % échu],
            "#1E293B"
        )
     """, None, "5. Mise en forme"),
    ("Couleur en-tête colonne", 'COALESCE ( SELECTEDVALUE ( Segments[Couleur] ), "#1E5AA8" )', None, "7. Cartes par colonne"),
    # ---------------------------------------------------------------- 6. Contrôle
    ("Nb extractions", "COUNTROWS ( Extraction )", F_NB, "6. Contrôle"),
    ("Nb lignes sans date d'origine", "CALCULATE ( [Nb lignes], ISBLANK ( Carnet[Date_Livraison_Origine] ) ) + 0", F_NB, "6. Contrôle"),
    ("Montant sans date d'origine", "CALCULATE ( [Carnet total], ISBLANK ( Carnet[Date_Livraison_Origine] ) ) + 0", F_EUR, "6. Contrôle"),
    ("Nb lignes DAS vide", "CALCULATE ( [Nb lignes], ISBLANK ( Carnet[DAS] ) ) + 0", F_NB, "6. Contrôle"),
    ("Nb lignes statut inconnu", "CALCULATE ( [Nb lignes], ISBLANK ( Carnet[Libelle_Statut] ) ) + 0", F_NB, "6. Contrôle"),
    ("Nb lignes montant nul ou négatif", "CALCULATE ( [Nb lignes], Carnet[Montant_HT] <= 0 ) + 0", F_NB, "6. Contrôle"),
]


# Montants en millions (affichage « 48,2 M » sans réglage d'unités dans les visuels)
F_M = '#,0.0 " M"'
M_BASES = ["Carnet total", "Carnet livrable (échus + mois)", "Livrable 3 jours", "Carnet échus", "Carnet bloqué"]
MESURES += [(f"{b} M", f"DIVIDE ( [{b}], 1000000 )", F_M, "1. Carnet") for b in M_BASES]

# Libellés de la colonne / du périmètre filtré (table Segments, filtre de niveau visuel)
MESURES += [
    ("Libellé colonne", 'COALESCE ( SELECTEDVALUE ( Segments[Libelle] ), "Pôle " & MAX ( Parametres[Pole] ) )', None, "7. Cartes par colonne"),
    ("Titre type client", '"Carnet par type de client · " & [Libellé colonne]', None, "7. Cartes par colonne"),
    ("Titre statut", '"Carnet par statut d\'expédition · " & [Libellé colonne]', None, "7. Cartes par colonne"),
    ("Titre matrice", '"Carnet par magasin usine / famille de produit · " & [Libellé colonne]', None, "7. Cartes par colonne"),
    ("Titre catégorie", '"Carnet par catégorie · " & [Libellé colonne]', None, "7. Cartes par colonne"),
]

FORMATS = {m[0]: m[2] for m in MESURES}
FORMATS_DYN = {m[0]: m[5] for m in MESURES if len(m) > 5}
A_ENVELOPPER = (CARTES + CARTES_TXT + [f"{b} M" for b in M_BASES[:4]]
                + ["% du carnet (statut)", "Valeur matrice", "Fond matrice", "Couleur police matrice"])
MESURES += [(f"{m} (col)", par_colonne(m), FORMATS.get(m), "7. Cartes par colonne", None, FORMATS_DYN.get(m)) for m in A_ENVELOPPER]


def mesure_tmdl(m) -> str:
    n, expr, fmt, dossier = m[:4]
    categorie = m[4] if len(m) > 4 else None
    fmt_dyn = m[5] if len(m) > 5 else None
    l = [f"{T*2}measure {nom(n)} =", bloc(expr, 4)]
    if fmt:
        l.append(f"{T*3}formatString: {fmt}")
    if dossier:
        l.append(f"{T*3}displayFolder: {dossier}")
    if categorie:
        l.append(f"{T*3}dataCategory: {categorie}")
    if fmt_dyn:
        l.append(f"{T*3}formatStringDefinition = {fmt_dyn}")
    return "\n".join(l)


def objets_modele() -> list[tuple[str, str, str]]:
    """Liste (type, nom, texte TMDL indenté d'un niveau) : expression, table ou relationship."""
    parties = []
    for p in ("CheminParametres", "CheminDonnees"):
        parties.append(("expression", p,
            f'{T}expression {p} = "C:\\Carnet\\Carnet_Modele.xlsx" meta [IsParameterQuery = true, Type = "Text", IsParameterQueryRequired = true]\n'
            f"{T*2}annotation PBI_ResultType = Text"
        ))

    parties.append(("table", "Param_Colonnes", table("Param_Colonnes", [colonne(c, "string") for c in ("Champ_Modele", "Colonne_Source", "Type", "Obligatoire", "Description")], M_PARAM_COLONNES)))

    cols_p = []
    for p, *_ in PARAMETRES:
        tt = TYPES_TMDL_PARAMS[type_param(p)]
        fmt = "dd/mm/yyyy" if tt == "dateTime" else ("0.0 %" if p.startswith("Seuil_Echu") else None)
        cols_p.append(colonne(p, tt, fmt, categorie="ImageUrl" if p.endswith("_Logo") else None))
    parties.append(("table", "Parametres", table("Parametres", cols_p, M_PARAMETRES)))

    parties.append(("table", "Param_Liste", table("Param_Liste", [colonne("Parametre", "string", tri="Ordre"), colonne("Valeur", "string"),
                                         colonne("Description", "string"), colonne("Ordre", "int64", cache=True)], M_PARAM_LISTE)))

    parties.append(("table", "Segments", table("Segments", [colonne("Ordre", "int64", cache=True), colonne("Libelle", "string", tri="Ordre"),
                                      colonne("Niveau", "string"), colonne("Valeur", "string"), colonne("Couleur", "string", cache=True)], M_SEGMENTS)))

    parties.append(("table", "Statuts", table("Statuts", [colonne("Code", "string"), colonne("Libelle", "string", tri="Ordre"), colonne("Afficher", "string"),
                                     colonne("Ordre", "int64", cache=True), colonne("Couleur", "string")], M_STATUTS)))

    cols = []
    for champ, _src, type_, *_ in COLONNES:
        tt = TYPES_TMDL[type_]
        fmt = "dd/mm/yyyy" if tt == "dateTime" else (F_EUR if champ == "Montant_HT" else ("#,0" if tt == "double" else None))
        cols.append(colonne(champ, tt, fmt, resume="sum" if champ in ("Montant_HT", "Quantite") else "none"))
    cols += [
        colonne("Jours_Ecart", "int64", cache=True),
        colonne("Est_Echu", "boolean"),
        colonne("Est_Livrable_M", "boolean"),
        colonne("Est_Livrable_Court", "boolean"),
        colonne("Jours_Retard", "int64"),
        colonne("Age_Jours", "int64"),
        colonne("Est_Bloque", "boolean"),
        colonne("Libelle_Statut", "string"),
        colonne("Couleur_Statut", "string", cache=True),
        colonne("Statut_Affiche", "string", tri="Ordre_Statut"),
        colonne("Ordre_Statut", "int64", cache=True),
        colonne("Magasin_Groupe", "string", tri="Ordre_Magasin"),
        colonne("Ordre_Magasin", "int64", cache=True),
        colonne("Famille_Groupe", "string", tri="Ordre_Famille"),
        colonne("Ordre_Famille", "int64", cache=True),
        colonne("Categorie_Groupe", "string", tri="Ordre_Categorie"),
        colonne("Ordre_Categorie", "int64", cache=True),
    ]
    parties.append(("table", "Carnet", table("Carnet", cols, M_CARNET)))

    parties.append(("table", "Extraction", table_calculee("Extraction", [colonne("Date_Extraction", "dateTime", "dd/mm/yyyy", calc=True),
                                        colonne("Libelle_Extraction", "string", tri="Date_Extraction", calc=True)], DAX_EXTRACTION)))

    parties.append(("table", "Colonnes_Matrice", table_calculee("Colonnes_Matrice", [colonne("Colonne", "string", tri="Ordre", calc=True),
                                              colonne("Ordre", "int64", cache=True, calc=True), colonne("Type", "string", cache=True, calc=True)], DAX_COLONNES_MATRICE)))

    parties.append(("table", "Mesures", "\n\n".join([f"{T}table Mesures"] + [mesure_tmdl(m) for m in MESURES]
                               + [colonne("Colonne", "string", cache=True), partition("Mesures", M_MESURES)])))

    parties.append(("relationship", "Carnet_Extraction", f"{T}relationship Carnet_Extraction\n{T*2}fromColumn: Carnet.Date_Extraction\n{T*2}toColumn: Extraction.Date_Extraction"))
    return parties


def main() -> None:
    parties = objets_modele()
    SORTIE.write_text("createOrReplace\n\n" + "\n\n".join(t for _, _, t in parties) + "\n", encoding="utf-8")

    # plan B : vue Requête DAX
    dax = ["// Plan B : coller dans la vue Requête DAX, exécuter, puis « Mettre à jour le modèle avec les modifications ».",
           "// Prérequis : une table « Mesures » existe déjà (Accueil › Entrer des données, une colonne vide).", "DEFINE"]
    for m in MESURES:
        dax.append(f"    MEASURE Mesures[{m[0]}] =\n" + bloc(m[1], 2))
    dax.append("EVALUATE\n    { 1 }")
    SORTIE_DAX.write_text("\n".join(dax) + "\n", encoding="utf-8")
    print(f"{SORTIE.relative_to(RACINE)} et {SORTIE_DAX.relative_to(RACINE)} : {len(MESURES)} mesures")


if __name__ == "__main__":
    main()
