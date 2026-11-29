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

from generer_classeur import COLONNES, PARAMETRES, STYLE_COLONNES, STYLES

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
    "Nb_Sous_Familles_Principales": "Int64.Type", "Nb_Marques_Principales": "Int64.Type",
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
    Lignes0 = Table.SelectRows(T, each [Libelle] <> null),
    Lignes = if Table.HasColumns(Lignes0, "Alias") then Lignes0 else Table.AddColumn(Lignes0, "Alias", each [Libelle]),
    Typage = Table.TransformColumnTypes(Lignes, {{"Ordre", Int64.Type}, {"Libelle", type text}, {"Niveau", type text}, {"Valeur", type text}, {"Couleur", type text}, {"Alias", type text}}),
    Majuscules = Table.TransformColumns(Typage, {{"Valeur", each if _ = null then null else Text.Upper(Text.Trim(_)), type text}}),
    // synthèse : chaque réseau sous son DAS (feuille Reseaux)
    Res = Table.Buffer(Table.TransformColumns(Table.SelectRows(Table.SelectColumns(Source{[Item = "T_Reseaux", Kind = "Table"]}[Data], {"Reseau", "DAS"}), each [Reseau] <> null),
        {{"Reseau", each Text.Upper(Text.Trim(Text.From(_))), type text}, {"DAS", each Text.Upper(Text.Trim(Text.From(_))), type text}})),
    OrdreDAS = (das) => let t = Table.SelectRows(Majuscules, each [Niveau] = "DAS" and [Valeur] = das) in if Table.RowCount(t) = 0 then 90 else t{0}[Ordre],
    Synth = Table.AddColumn(Majuscules, "Ordre_Synthese", each
        if [Niveau] = "Pôle" then 0
        else if [Niveau] = "DAS" then [Ordre] * 100
        else let d = Table.SelectRows(Res, (r) => r[Reseau] = [Valeur]) in (if Table.RowCount(d) = 0 then 9000 else OrdreDAS(d{0}[DAS]) * 100) + [Ordre], Int64.Type),
    Lib = Table.AddColumn(Synth, "Libelle_Synthese", each (if [Niveau] = "Réseau" then Text.Repeat(Character.FromNumber(160), 4) & "› " else "") & [Libelle], type text)
in
    Lib
"""

M_RESEAUX = """
let
    Source = Excel.Workbook(File.Contents(CheminParametres), null, true),
    T = Source{[Item = "T_Reseaux", Kind = "Table"]}[Data],
    Lignes = Table.SelectRows(Table.SelectColumns(T, {"Reseau", "DAS"}), each [Reseau] <> null),
    Typage = Table.TransformColumns(Lignes, {{"Reseau", each Text.Upper(Text.Trim(Text.From(_))), type text}, {"DAS", each Text.Upper(Text.Trim(Text.From(_))), type text}})
in
    Typage
"""

M_STYLES = """
let
    Source = Excel.Workbook(File.Contents(CheminParametres), null, true),
    T = Table.SelectRows(Source{[Item = "T_Styles", Kind = "Table"]}[Data], each [Style] <> null),
    Texte = Table.TransformColumns(T, List.Transform(Table.ColumnNames(T), (c) => {c, each if _ = null then null else Text.Trim(Text.From(_)), type text}))
in
    Texte
"""

M_LIGNES_PRODUIT = """
let
    Source = Excel.Workbook(File.Contents(CheminParametres), null, true),
    Txt = (v) => if v = null then null else Text.Trim(Text.From(v, "fr-FR")),
    TParam = Table.SelectRows(Source{[Item = "T_Parametres", Kind = "Table"]}[Data], each [Parametre] <> null),
    P = Record.FromList(TParam[Valeur], List.Transform(TParam[Parametre], Text.Trim)),
    // colonnes de cartes : alias (PMC, REVENTE, CLASSIQUE…) -> niveau et valeur du périmètre
    Seg0 = Table.SelectRows(Source{[Item = "T_Segments", Kind = "Table"]}[Data], each [Libelle] <> null),
    Seg1 = if Table.HasColumns(Seg0, "Alias") then Seg0 else Table.AddColumn(Seg0, "Alias", each [Libelle]),
    Seg = Table.TransformColumns(Table.SelectColumns(Seg1, {"Alias", "Ordre", "Libelle", "Niveau", "Valeur"}),
        {{"Alias", each Text.Upper(Txt(_)), type text}, {"Valeur", each if _ = null then null else Text.Upper(Txt(_)), type text}}),
    // lignes produit
    T = Table.SelectRows(Source{[Item = "T_Lignes_Produit", Kind = "Table"]}[Data], each [Perimetre] <> null and [Libelle] <> null),
    Typage = Table.TransformColumns(T, {{"Perimetre", each Text.Upper(Txt(_)), type text}, {"Libelle", Txt, type text},
        {"Colonne_Source", Txt, type text}, {"Valeur", Txt, type text}, {"Ordre", each try Number.From(_) otherwise 999, type number}}),
    Cible = Table.AddColumn(Typage, "Valeur_Cible", each if [Valeur] = null or [Valeur] = "" then [Libelle] else [Valeur], type text),
    U = (v) => Text.Upper(Txt(v) ?? ""),
    Champ = Table.AddColumn(Cible, "Champ", each
        let c = U([Colonne_Source]) in
        if c = U(P[Ref_Categorie]) or c = "CATEGORIE" then "Categorie"
        else if c = U(P[Ref_Sous_Famille]) or c = "SOUS-FAMILLE" or c = "SOUS_FAMILLE" then "Sous_Famille"
        else if c = U(P[Ref_Famille]) or c = "FAMILLE" then "Famille"
        else if c = U(P[Ref_Marque]) or c = "MARQUE" then "Marque"
        else if c = U(P[Ref_Univers]) or c = "UNIVERS" then "Univers"
        else "Inconnu", type text),
    Niveau = Table.AddColumn(Champ, "Niveau_Produit", each if [Champ] = "Sous_Famille" then 3 else if [Champ] = "Famille" then 2 else 1, Int64.Type),
    Joint = Table.NestedJoin(Niveau, {"Perimetre"}, Seg, {"Alias"}, "S", JoinKind.LeftOuter),
    Etendu = Table.ExpandTableColumn(Joint, "S", {"Ordre", "Libelle", "Niveau", "Valeur"}, {"Ordre_Perimetre", "Libelle_Perimetre", "Niveau_Perimetre", "Valeur_Perimetre"}),
    Defauts = Table.TransformColumns(Etendu, {{"Ordre_Perimetre", each if _ = null then 99 else _, Int64.Type},
        {"Libelle_Perimetre", each _, type text}, {"Niveau_Perimetre", each if _ = null then "Inconnu" else _, type text}, {"Valeur_Perimetre", each _, type text}}),
    Unique = Table.Distinct(Defauts, {"Perimetre", "Champ", "Valeur_Cible"}),
    Tri = Table.Sort(Unique, {{"Ordre_Perimetre", Order.Ascending}, {"Ordre", Order.Ascending}}),
    Index = Table.AddIndexColumn(Tri, "Ordre_Global", 1, 1, Int64.Type),
    // retrait selon le niveau + caractères invisibles pour rendre chaque libellé unique (tri)
    Affiche = Table.AddColumn(Index, "Libelle_Affiche", each
        (if [Niveau_Produit] = 3 then Text.Repeat(Character.FromNumber(160), 10) & "· "
         else if [Niveau_Produit] = 2 then Text.Repeat(Character.FromNumber(160), 5) & "› " else "")
        & [Libelle] & Text.Repeat(Character.FromNumber(8203), [Ordre_Global]), type text)
in
    Affiche
"""

M_CARNET = """
let
    // 0. Paramètres (lus ici : requête autonome, évite l'erreur Formula.Firewall)
    Classeur = Excel.Workbook(File.Contents(CheminParametres), null, true),
    Txt = (v) => if v = null then null else Text.Trim(Text.From(v, "fr-FR")),
    TParam = Table.SelectRows(Classeur{[Item = "T_Parametres", Kind = "Table"]}[Data], each [Parametre] <> null),
    P = Record.FromList(TParam[Valeur], List.Transform(TParam[Parametre], Text.Trim)),
    Param_Colonnes = Table.Buffer(Table.SelectRows(Table.TransformColumnTypes(Classeur{[Item = "T_Colonnes", Kind = "Table"]}[Data],
        {{"Champ_Modele", type text}, {"Colonne_Source", type text}, {"Type", type text}, {"Obligatoire", type text}}), each [Champ_Modele] <> null)),
    Statuts = Table.Buffer(Table.TransformColumns(Table.SelectRows(Classeur{[Item = "T_Statuts", Kind = "Table"]}[Data], each [Code] <> null),
        {{"Code", Txt, type text}})),
    Reseaux = Table.Buffer(Table.Distinct(Table.TransformColumns(
        Table.SelectRows(Table.SelectColumns(Classeur{[Item = "T_Reseaux", Kind = "Table"]}[Data], {"Reseau", "DAS"}), each [Reseau] <> null),
        {{"Reseau", each Text.Upper(Txt(_)), type text}, {"DAS", each Text.Upper(Txt(_)), type text}}), {"Reseau"})),
    CodeBloque = Txt(P[Code_Statut_Bloque]),
    BloqueSiCode = Text.Upper(Txt(P[Bloque_Si_Code_Blocage]) ?? "NON") = "OUI",
    JoursCourt = if P[Jours_Livrable_Court] = null then 3 else P[Jours_Livrable_Court],
    DateRef = if P[Date_Reference] = null then Date.From(DateTime.LocalNow()) else Date.From(P[Date_Reference]),
    FinM = Date.EndOfMonth(DateRef),
    FinM1 = Date.EndOfMonth(Date.AddMonths(DateRef, 1)),

    // 1. Lecture de l'export : onglet et ligne d'en-tête détectés automatiquement
    //    (onglet = Feuille_Donnees, sinon le 1er onglet contenant vos en-têtes ; en-tête = 1re ligne qui contient vos noms de colonnes)
    Norm = (v) => if v = null then null else Text.Trim(Text.Replace(Text.Replace(Text.From(v, "fr-FR"), "#(00A0)", " "), "#(tab)", " ")),
    Attendus = List.Transform(Table.SelectRows(Param_Colonnes, each [Colonne_Source] <> null and Text.Trim([Colonne_Source]) <> "")[Colonne_Source], Norm),
    Seuil = List.Min({3, List.Count(Attendus)}),
    LigneEntete = (t as table) as number =>
        let
            Lignes = Table.ToRows(Table.FirstN(t, 30)),
            Score = List.Transform(Lignes, (r) => List.Count(List.Intersect({List.Transform(r, Norm), Attendus})))
        in
            List.PositionOf(List.Transform(Score, each _ >= Seuil), true),
    Extension = Text.Lower(List.Last(Text.Split(CheminDonnees, "."))),
    Feuille = Txt(P[Feuille_Donnees]),
    Brut0 =
        if Extension = "csv" then
            Csv.Document(File.Contents(CheminDonnees), [Delimiter = Txt(P[Separateur_CSV]) ?? ";", Encoding = 65001, QuoteStyle = QuoteStyle.Csv])
        else
            let
                Wb = Excel.Workbook(File.Contents(CheminDonnees), null, true),
                Onglets = Table.SelectRows(Wb, each [Kind] = "Sheet"),
                AvecEntete = Table.SelectRows(Onglets, each LigneEntete([Data]) >= 0)
            in
                if Feuille <> null and Feuille <> "" then Wb{[Item = Feuille, Kind = "Sheet"]}[Data]
                else if Table.RowCount(AvecEntete) > 0 then AvecEntete{0}[Data]
                else Onglets{0}[Data],
    PosEntete = LigneEntete(Brut0),
    Brut = if PosEntete > 0 then Table.Skip(Brut0, PosEntete) else Brut0,
    Entetes = Table.TransformColumnNames(Table.PromoteHeaders(Brut, [PromoteAllScalars = true]), Norm),

    // 2. Correspondance des colonnes (feuille Parametres_Colonnes)
    Mapping = Table.SelectRows(Param_Colonnes, each [Colonne_Source] <> null and Text.Trim([Colonne_Source]) <> ""),
    Sources = List.Transform(Mapping[Colonne_Source], Norm),
    Obligatoires = Table.SelectRows(Param_Colonnes, each [Obligatoire] = "Oui")[Champ_Modele],
    NonRenseignes = List.Difference(Obligatoires, Mapping[Champ_Modele]),
    Introuvables = List.Difference(Sources, Table.ColumnNames(Entetes)),
    Controle =
        if not List.IsEmpty(NonRenseignes) then
            error Error.Record("Paramétrage incomplet", "Champs obligatoires sans Colonne_Source : " & Text.Combine(NonRenseignes, ", "))
        else if not List.IsEmpty(Introuvables) then
            error Error.Record("Colonnes introuvables",
                "Colonnes absentes de l'export (feuille Parametres_Colonnes à corriger) : " & Text.Combine(Introuvables, ", ")
                & ". Colonnes trouvées dans le fichier " & CheminDonnees & " : " & Text.Combine(List.FirstN(Table.ColumnNames(Entetes), 40), " | "))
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
        {"Date_Extraction", each if _ = null then DateRef else _, type date},
        {"Montant_HT", each if _ = null then 0 else _, type number},
        {"Reseau", each if _ = null then "NON RENSEIGNÉ" else Text.Upper(Text.Trim(_)), type text},
        {"Code_Statut", Txt, type text},
        {"Code_Blocage", Txt, type text},
        {"Code_Article", Txt, type text}}),

    // 3. DAS déduit du réseau (feuille Reseaux)
    AvecDAS = Table.NestedJoin(Nettoye, {"Reseau"}, Reseaux, {"Reseau"}, "R", JoinKind.LeftOuter),
    DAS = Table.TransformColumns(Table.ExpandTableColumn(AvecDAS, "R", {"DAS"}, {"DAS"}), {{"DAS", each if _ = null then "NON AFFECTÉ" else _, type text}}),

    // 4. Catégorisation produit depuis le référentiel « PMC CA 2026 » (clé : code article)
    ClasseurRef = Excel.Workbook(File.Contents(CheminReferentiel), null, true),
    FeuilleRef = Txt(P[Feuille_Referentiel]),
    // onglet / tableau : Feuille_Referentiel s'il existe, sinon le 1er qui contient la colonne Ref_Code ; en-tête détecté
    CodeRef = Norm(P[Ref_Code]),
    AvecEnteteRef = (t as table) as table =>
        let
            Lignes = Table.ToRows(Table.FirstN(t, 30)),
            Pos = List.PositionOf(List.Transform(Lignes, (r) => List.Contains(List.Transform(r, Norm), CodeRef)), true),
            Brute = if Pos >= 0 then Table.PromoteHeaders(Table.Skip(t, Pos), [PromoteAllScalars = true]) else t
        in
            Table.TransformColumnNames(Brute, Norm),
    Candidats = Table.AddColumn(Table.SelectRows(ClasseurRef, each [Kind] = "Table" or [Kind] = "Sheet"), "Prep",
        each if [Kind] = "Table" then Table.TransformColumnNames([Data], Norm) else AvecEnteteRef([Data])),
    Nommes = Table.SelectRows(Candidats, each Norm([Item]) = FeuilleRef),
    AvecCode = Table.SelectRows(Candidats, each Table.HasColumns([Prep], CodeRef)),
    RefEntetes =
        if Table.RowCount(Table.SelectRows(Nommes, each Table.HasColumns([Prep], CodeRef))) > 0 then Table.SelectRows(Nommes, each Table.HasColumns([Prep], CodeRef)){0}[Prep]
        else if Table.RowCount(AvecCode) > 0 then AvecCode{0}[Prep]
        else error Error.Record("Référentiel articles", "Aucun onglet du fichier " & CheminReferentiel & " ne contient la colonne « " & CodeRef
            & " ». Onglets trouvés : " & Text.Combine(Candidats[Item], " | ")),
    RefNoms = {"Ref_Code", "Univers", "Categorie", "Famille_Produit", "Sous_Famille", "Marque"},
    RefCols = List.Transform({"Ref_Code", "Ref_Univers", "Ref_Categorie", "Ref_Famille", "Ref_Sous_Famille", "Ref_Marque"}, each Txt(Record.Field(P, _))),
    RefManquantes = List.Difference(RefCols, Table.ColumnNames(RefEntetes)),
    RefControle =
        if List.IsEmpty(RefManquantes) then RefEntetes
        else error Error.Record("Référentiel articles", "Colonnes absentes de « " & FeuilleRef & " » (paramètres Ref_… à corriger) : " & Text.Combine(List.Transform(RefManquantes, each _ ?? "(vide)"), ", ")),
    RefSel = Table.RenameColumns(Table.SelectColumns(RefControle, RefCols), List.Zip({RefCols, RefNoms})),
    RefTexte = Table.TransformColumns(RefSel, List.Transform(RefNoms, each {_, Txt, type text})),
    RefUnique = Table.Buffer(Table.Distinct(Table.SelectRows(RefTexte, each [Ref_Code] <> null and [Ref_Code] <> ""), {"Ref_Code"})),
    AvecRef = Table.NestedJoin(DAS, {"Code_Article"}, RefUnique, {"Ref_Code"}, "A", JoinKind.LeftOuter),
    Articles = Table.ExpandTableColumn(AvecRef, "A", List.Skip(RefNoms), List.Skip(RefNoms)),
    Referencees = Table.TransformColumns(Articles, List.Transform(List.Skip(RefNoms), each {_, (v) => if v = null or v = "" then "Non référencé" else v, type text})),
    Base = Table.Buffer(Referencees),

    // 5. Indicateurs par ligne (référence = date du jour, calcul sur la date d'origine)
    Ecart = Table.AddColumn(Base, "Jours_Ecart", each if [Date_Livraison_Origine] = null then null else Duration.Days([Date_Livraison_Origine] - DateRef), Int64.Type),
    Echu = Table.AddColumn(Ecart, "Est_Echu", each [Date_Livraison_Origine] <> null and [Date_Livraison_Origine] < DateRef, type logical),
    LivM = Table.AddColumn(Echu, "Est_Livrable_M", each [Date_Livraison_Origine] <> null and [Date_Livraison_Origine] <= FinM, type logical),
    M1 = Table.AddColumn(LivM, "Est_M1", each [Date_Livraison_Origine] <> null and [Date_Livraison_Origine] > FinM and [Date_Livraison_Origine] <= FinM1, type logical),
    DansCarnet = Table.AddColumn(M1, "Est_Carnet", each [Date_Livraison_Origine] <> null and [Date_Livraison_Origine] <= FinM1, type logical),
    LivCourt = Table.AddColumn(DansCarnet, "Est_Livrable_Court", each [Jours_Ecart] <> null and [Jours_Ecart] <= JoursCourt, type logical),
    Retard = Table.AddColumn(LivCourt, "Jours_Retard", each if [Est_Echu] then -[Jours_Ecart] else 0, Int64.Type),
    Age = Table.AddColumn(Retard, "Age_Jours", each if [Date_Commande] = null then null else Duration.Days(DateRef - [Date_Commande]), Int64.Type),
    OrdreEch = Table.AddColumn(Age, "Ordre_Echeance", each
        if [Date_Livraison_Origine] = null then 4 else if [Est_Echu] then 0 else if [Est_Livrable_M] then 1 else if [Est_M1] then 2 else 3, Int64.Type),
    TrancheEch = Table.AddColumn(OrdreEch, "Tranche_Echeance", each {"Échus", "Mois M", "Mois M+1", "Au-delà de M+1 (hors carnet)", "Sans date d'origine (hors carnet)"}{[Ordre_Echeance]}, type text),
    Bloque = Table.AddColumn(TrancheEch, "Est_Bloque", each
        ([Code_Statut] <> null and [Code_Statut] = CodeBloque)
        or (BloqueSiCode and [Code_Blocage] <> null and [Code_Blocage] <> "" and [Code_Blocage] <> "0"), type logical),

    // 6. Statuts d'expédition (feuille Statuts) : libellé, regroupement « Autres », couleur
    AvecStatut = Table.NestedJoin(Bloque, {"Code_Statut"}, Statuts, {"Code"}, "S", JoinKind.LeftOuter),
    Etendu = Table.ExpandTableColumn(AvecStatut, "S", {"Libelle", "Afficher", "Ordre", "Couleur"}, {"Libelle_Statut", "S_Afficher", "S_Ordre", "Couleur_Statut"}),
    StatutAff = Table.AddColumn(Etendu, "Statut_Affiche", each
        if [S_Afficher] = "Oui" then [Libelle_Statut] & " (" & [Code_Statut] & ")" else "Autres statuts (regroupés)", type text),
    StatutOrdre = Table.AddColumn(StatutAff, "Ordre_Statut", each if [S_Afficher] = "Oui" then [S_Ordre] else 99, Int64.Type),
    StatutCouleur = Table.TransformColumns(StatutOrdre, {{"Couleur_Statut", each if _ = null then "#94A3B8" else _, type text}}),
    SansTech = Table.RemoveColumns(StatutCouleur, {"S_Afficher", "S_Ordre"}),

    // 7. Regroupements « principaux + Autres » (classés sur le montant du carnet)
    Recents = Table.Buffer(Table.SelectRows(Base, each [Date_Livraison_Origine] <> null and [Date_Livraison_Origine] <= FinM1)),
    Principaux = (col as text, n as nullable number) as list =>
        let
            G = Table.Group(Table.SelectRows(Recents, each Record.Field(_, col) <> null), {col}, {{"M", each List.Sum([Montant_HT]), type number}}),
            S = Table.Sort(G, {{"M", Order.Descending}})
        in
            List.Buffer(List.FirstN(Table.Column(S, col), if n = null then 3 else n)),
    TopMag = Principaux("Magasin_Usine", P[Nb_Magasins_Principaux]),
    TopFam = Principaux("Famille_Produit", P[Nb_Familles_Principales]),
    TopCat = Principaux("Categorie", P[Nb_Categories_Principales]),
    TopSF = Principaux("Sous_Famille", P[Nb_Sous_Familles_Principales]),
    TopMarq = Principaux("Marque", P[Nb_Marques_Principales]),
    Groupe = (t as table, src as text, top as list, autres as text, nomG as text, nomO as text) as table =>
        let
            A = Table.AddColumn(t, nomG, each let v = Record.Field(_, src) in if List.Contains(top, v) then v else autres, type text),
            B = Table.AddColumn(A, nomO, each let i = List.PositionOf(top, Record.Field(_, src)) in if i < 0 then 99 else i + 1, Int64.Type)
        in
            B,
    G1 = Groupe(SansTech, "Magasin_Usine", TopMag, "Autres", "Magasin_Groupe", "Ordre_Magasin"),
    G2 = Groupe(G1, "Famille_Produit", TopFam, "Autres familles", "Famille_Groupe", "Ordre_Famille"),
    G3 = Groupe(G2, "Categorie", TopCat, "Autres catégories", "Categorie_Groupe", "Ordre_Categorie"),
    G4 = Groupe(G3, "Sous_Famille", TopSF, "Autres sous-familles", "Sous_Famille_Groupe", "Ordre_Sous_Famille"),
    G5 = Groupe(G4, "Marque", TopMarq, "Autres marques", "Marque_Groupe", "Ordre_Marque"),
    Zones = Table.TransformColumns(G5, {{"Zone", each if _ = null or Text.Trim(Text.From(_)) = "" then "Sans zone" else Text.Trim(Text.From(_)), type text}})
in
    Zones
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
    CALCULATE ( {agg}, KEEPFILTERS ( Carnet[Date_Extraction] = _d ), Carnet[Est_Carnet] = TRUE () )
"""

# Toutes les lignes de l'export (contrôles)
BASE_TOUT = """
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
    ("Libellé bloqué", '"statut " & MAX ( Parametres[Code_Statut_Bloque] ) & IF ( UPPER ( MAX ( Parametres[Bloque_Si_Code_Blocage] ) ) = "OUI", " ou code blocage", "" ) & " · " & FORMAT ( [% bloqué], "0.0 %" ) & " du carnet"', None, "0. Contexte"),
    ("Titre carte bloqué", '"Carnet bloqué"', None, "0. Contexte"),
    ("Pied de page", """
        "Mise en forme conditionnelle : pastille % échu verte < " & FORMAT ( [Seuil échu vert], "0.0 %" )
            & " · orange < " & FORMAT ( [Seuil échu orange], "0.0 %" )
            & " · rouge au-delà. Dates calculées sur la date d'origine au " & FORMAT ( [Date extraction retenue], "dd/mm/yyyy" )
            & " : échus = date dépassée · livrable = échus + mois en cours · carnet total = échus + M + M+1."
     """, None, "0. Contexte"),
    # ---------------------------------------------------------------- 1. Carnet
    ("Carnet total", BASE.format(agg="SUM ( Carnet[Montant_HT] )"), F_EUR, "1. Carnet"),
    ("Carnet livrable (échus + mois)", "CALCULATE ( [Carnet total], Carnet[Est_Livrable_M] = TRUE () )", F_EUR, "1. Carnet"),
    ("Livrable 3 jours", "CALCULATE ( [Carnet total], Carnet[Est_Livrable_Court] = TRUE () )", F_EUR, "1. Carnet"),
    ("Carnet échus", "CALCULATE ( [Carnet total], Carnet[Est_Echu] = TRUE () )", F_EUR, "1. Carnet"),
    ("Reste du carnet", "[Carnet total] - [Carnet échus]", F_EUR, "1. Carnet"),
    ("Volume", BASE.format(agg="SUM ( Carnet[Quantite] )"), "#,0", "1. Carnet"),
    ("Qté échue", "CALCULATE ( [Volume], Carnet[Est_Echu] = TRUE () )", "#,0", "1. Carnet"),
    ("Carnet M+1", "CALCULATE ( [Carnet total], Carnet[Est_M1] = TRUE () )", F_EUR, "1. Carnet"),
    ("Carnet mois M (hors échus)", "[Carnet livrable (échus + mois)] - [Carnet échus]", F_EUR, "1. Carnet"),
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
                Carnet[Est_Carnet] = TRUE (),
                NOT ISBLANK ( Carnet[Age_Jours] )
            )
        VAR _base = CALCULATE ( [Carnet total], NOT ISBLANK ( Carnet[Age_Jours] ) )
        RETURN
            DIVIDE ( _pondere, _base )
     """, F_J, "3. Volumes et délais"),
]

# ---------------------------------------------------------------- 5. Mise en forme conditionnelle (définies plus bas)
CARTES = ["Carnet total", "Carnet livrable (échus + mois)", "Livrable 3 jours", "Carnet échus", "% échu"]
INFOS = ["Info carnet total", "Info livrable", "Info livrable 3 jours", "Info échus"]
CARTES_TXT = ["Couleur % échu", "Fond % échu"] + INFOS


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
    # ---------------------------------------------------------------- 6. Contrôle (toutes les lignes de l'export)
    ("Nb lignes export", BASE_TOUT.format(agg="COUNTROWS ( Carnet )"), F_NB, "6. Contrôle"),
    ("Montant export", BASE_TOUT.format(agg="SUM ( Carnet[Montant_HT] )"), F_EUR, "6. Contrôle"),
    ("Montant export M", "DIVIDE ( [Montant export], 1000000 )", '#,0.00 " M"', "6. Contrôle"),
    ("Nb lignes hors horizon", "CALCULATE ( [Nb lignes export], Carnet[Ordre_Echeance] = 3 ) + 0", F_NB, "6. Contrôle"),
    ("Montant hors horizon M", "CALCULATE ( [Montant export M], Carnet[Ordre_Echeance] = 3 ) + 0", '#,0.00 " M"', "6. Contrôle"),
    ("Nb lignes sans date d'origine", "CALCULATE ( [Nb lignes export], Carnet[Ordre_Echeance] = 4 ) + 0", F_NB, "6. Contrôle"),
    ("Nb lignes réseau non affecté", 'CALCULATE ( [Nb lignes export], Carnet[DAS] = "NON AFFECTÉ" ) + 0', F_NB, "6. Contrôle"),
    ("Nb lignes article non référencé", 'CALCULATE ( [Nb lignes export], Carnet[Univers] = "Non référencé" ) + 0', F_NB, "6. Contrôle"),
    ("Nb articles non référencés", 'CALCULATE ( DISTINCTCOUNT ( Carnet[Code_Article] ), Carnet[Univers] = "Non référencé" ) + 0', F_NB, "6. Contrôle"),
    ("Nb lignes statut inconnu", "CALCULATE ( [Nb lignes export], ISBLANK ( Carnet[Libelle_Statut] ) ) + 0", F_NB, "6. Contrôle"),
    ("Nb lignes montant nul ou négatif", "CALCULATE ( [Nb lignes export], Carnet[Montant_HT] <= 0 ) + 0", F_NB, "6. Contrôle"),
]


# Montants en millions (affichage « 48,2 M » sans réglage d'unités dans les visuels)
F_M = '#,0.0 " M"'
M_BASES = ["Carnet total", "Carnet livrable (échus + mois)", "Livrable 3 jours", "Carnet échus", "Carnet bloqué",
           "Carnet mois M (hors échus)", "Carnet M+1", "Reste du carnet"]
MESURES += [(f"{b} M", f"DIVIDE ( [{b}], 1000000 )", F_M, "1. Carnet") for b in M_BASES]

MESURES += [
    ("Info carnet total", '"dont M+1 : " & FORMAT ( DIVIDE ( [Carnet M+1], 1000000 ), "#,0.0" ) & " M"', None, "7. Cartes par colonne"),
    ("Info livrable", 'FORMAT ( [% livrable (échus + mois)], "0 %" ) & " du carnet"', None, "7. Cartes par colonne"),
    ("Info livrable 3 jours", 'FORMAT ( [Part livrable 3 jours], "0 %" ) & " du carnet"', None, "7. Cartes par colonne"),
    ("Info échus", 'FORMAT ( [Nb commandes échues], "#,0" ) & " commandes échues"', None, "7. Cartes par colonne"),
    ("Info M+1", 'FORMAT ( DIVIDE ( [Carnet M+1], [Carnet total] ), "0 %" ) & " du carnet"', None, "7. Cartes par colonne"),
    ("Info bloqué", 'FORMAT ( [% bloqué], "0.0 %" ) & " du carnet"', None, "7. Cartes par colonne"),
    ("Info carnet", '"échus + M + M+1"', None, "7. Cartes par colonne"),
    ("Titre synthèse", '"Synthèse par périmètre"', None, "7. Cartes par colonne"),
    ("Info retard", '"échus, pondéré par le montant"', None, "7. Cartes par colonne"),
    ("Info commandes", 'FORMAT ( [Nb commandes échues], "#,0" ) & " échues"', None, "7. Cartes par colonne"),
]

# Libellés de la colonne / du périmètre filtré (table Segments, filtre de niveau visuel)
MESURES += [
    ("Libellé colonne", 'COALESCE ( SELECTEDVALUE ( Segments[Libelle] ), "Pôle " & MAX ( Parametres[Pole] ) )', None, "7. Cartes par colonne"),
    ("Titre type client", '"Carnet par type de client · " & [Libellé colonne]', None, "7. Cartes par colonne"),
    ("Titre statut", '"Carnet par statut d\'expédition · " & [Libellé colonne]', None, "7. Cartes par colonne"),
    ("Titre matrice", '"Carnet par magasin usine / famille de produit · " & [Libellé colonne]', None, "7. Cartes par colonne"),
    ("Titre catégorie", '"Carnet par catégorie · " & [Libellé colonne]', None, "7. Cartes par colonne"),
]

# ---------------------------------------------------------------- 8. Carnet par produit (table Lignes_Produit, sans relation)
def perimetre_produit(m: str) -> str:
    return f"""
        VAR _niv = SELECTEDVALUE ( Lignes_Produit[Niveau_Perimetre] )
        VAR _vp = SELECTEDVALUE ( Lignes_Produit[Valeur_Perimetre] )
        RETURN
            SWITCH ( _niv,
                "DAS", CALCULATE ( [{m}], KEEPFILTERS ( TREATAS ( {{ _vp }}, Carnet[DAS] ) ) ),
                "Réseau", CALCULATE ( [{m}], KEEPFILTERS ( TREATAS ( {{ _vp }}, Carnet[Reseau] ) ) ),
                "Pôle", [{m}]
            )
    """


def ligne_produit(m: str) -> str:
    cols = {"Categorie": "Categorie", "Famille": "Famille_Produit", "Sous_Famille": "Sous_Famille", "Marque": "Marque", "Univers": "Univers"}
    branches = ",\n                ".join(f'"{k}", CALCULATE ( [{m}], KEEPFILTERS ( TREATAS ( {{{{ _val }}}}, Carnet[{c}] ) ) )' for k, c in cols.items())
    return f"""
        VAR _champ = SELECTEDVALUE ( Lignes_Produit[Champ] )
        VAR _val = SELECTEDVALUE ( Lignes_Produit[Valeur_Cible] )
        RETURN
            SWITCH ( _champ,
                {branches}
            )
    """.replace("{{", "{").replace("}}", "}")


MESURES += [
    ("CA carnet M (périmètre)", perimetre_produit("Carnet total M"), '#,0.00', "8. Carnet par produit"),
    ("Qté carnet (périmètre)", perimetre_produit("Volume"), "#,0", "8. Carnet par produit"),
    ("Qté échue (périmètre)", perimetre_produit("Qté échue"), "#,0", "8. Carnet par produit"),
    ("Nb lignes export (périmètre)", perimetre_produit("Nb lignes export"), "#,0", "8. Carnet par produit"),
    ("CA carnet M (ligne)", ligne_produit("CA carnet M (périmètre)"), '#,0.00', "8. Carnet par produit"),
    ("Qté carnet (ligne)", ligne_produit("Qté carnet (périmètre)"), "#,0", "8. Carnet par produit"),
    ("Qté échue (ligne)", ligne_produit("Qté échue (périmètre)"), "#,0", "8. Carnet par produit"),
    ("Nb lignes export (ligne)", ligne_produit("Nb lignes export (périmètre)"), "#,0", "8. Carnet par produit"),
    ("% qté échue (ligne)", "DIVIDE ( [Qté échue (ligne)], [Qté carnet (ligne)] )", F_PCT, "8. Carnet par produit"),
    ("Part du CA (ligne)", "DIVIDE ( [CA carnet M (ligne)], [CA carnet M (périmètre)] )", F_PCT, "8. Carnet par produit"),
    ("Couleur % qté échue (ligne)", pastille("[% qté échue (ligne)]", "[Seuil échu vert]", "[Seuil échu orange]", VERT, ORANGE, ROUGE, vide=GRIS), None, "8. Carnet par produit"),
    ("Fond % qté échue (ligne)", pastille("[% qté échue (ligne)]", "[Seuil échu vert]", "[Seuil échu orange]", VERT_F, ORANGE_F, ROUGE_F), None, "8. Carnet par produit"),
    ("Couleur libellé produit", 'SWITCH ( SELECTEDVALUE ( Lignes_Produit[Niveau_Produit] ), 1, "#13233B", 2, "#1E5AA8", "#64748B" )', None, "8. Carnet par produit"),
    ("Fond ligne produit", 'IF ( SELECTEDVALUE ( Lignes_Produit[Niveau_Produit] ) = 1, "#EEF3FA", "#FFFFFF" )', None, "8. Carnet par produit"),
    ("Titre périmètre produit", 'COALESCE ( SELECTEDVALUE ( Lignes_Produit[Libelle_Perimetre] ), SELECTEDVALUE ( Lignes_Produit[Perimetre] ) )', None, "8. Carnet par produit"),
    ("Correspondance (ligne)", 'IF ( [Nb lignes export (ligne)] > 0, "OK", "Aucune ligne trouvée" )', None, "6. Contrôle"),
    ("Couleur correspondance (ligne)", f'IF ( [Nb lignes export (ligne)] > 0, "{VERT}", "{ROUGE}" )', None, "6. Contrôle"),
]

# ---------------------------------------------------------------- 9. Analyse des ventilations (part du CA par périmètre)
MESURES += [
    ("Part CA ventilation", """
        DIVIDE (
            [Carnet total],
            CALCULATE ( [Carnet total], REMOVEFILTERS ( Carnet[Categorie], Carnet[Famille_Produit], Carnet[Sous_Famille],
                Carnet[Categorie_Groupe], Carnet[Famille_Groupe], Carnet[Sous_Famille_Groupe] ) )
        )
     """, F_PCT, "9. Analyse des ventilations"),
    ("Fond part ventilation", """
        VAR _p = [Part CA ventilation]
        RETURN
            SWITCH ( TRUE (), ISBLANK ( _p ), "#FFFFFF", _p >= 0.10, "#0F766E", _p >= 0.05, "#5EC4B6", _p >= 0.02, "#BFE8E2", "#F3FAF9" )
     """, None, "9. Analyse des ventilations"),
    ("Couleur part ventilation", 'IF ( [Part CA ventilation] >= 0.10, "#FFFFFF", "#13233B" )', None, "9. Analyse des ventilations"),
]

# ---------------------------------------------------------------- 10. Style (segment « Style » ou paramètre Style_Defaut)
NOMS_STYLE = {"page": "Style page", "carte": "Style carte", "bordure": "Style bordure", "texte": "Style texte",
              "texte_doux": "Style texte doux", "titre": "Style titre", "bandeau": "Style bandeau", "bandeau_texte": "Style bandeau texte",
              "bandeau_texte_doux": "Style bandeau texte doux", "entete": "Style entête", "entete_texte": "Style entête texte",
              "accent": "Style accent", "accent2": "Style accent 2", "echu": "Style échu", "echus_fond": "Style échus fond",
              "ligne_categorie": "Style ligne catégorie", "total_fond": "Style total fond",
              "chaleur1": "Style chaleur 1", "chaleur2": "Style chaleur 2", "chaleur3": "Style chaleur 3", "chaleur4": "Style chaleur 4",
              "chaleur_texte": "Style chaleur texte"}
DEFAUT_C = dict(zip(STYLE_COLONNES, [x for x in STYLES if x[0] == "C"][0][2:]))
MESURES += [("Titre analyse", '"Analyse des ventilations produit par périmètre"', None, "10. Style"),
            ("Titre paramètres", '"Paramètres du rapport"', None, "10. Style"),
            ("Titre contrôle", '"Contrôle des données (à vérifier après chaque actualisation)"', None, "10. Style")]
MESURES += [("Style choisi", 'COALESCE ( SELECTEDVALUE ( Styles[Style] ), MAX ( Parametres[Style_Defaut] ), "C" )', None, "10. Style"),
            ("Style vide", '" "', None, "10. Style")]
MESURES += [(n, f"""
        VAR _s = [Style choisi]
        RETURN
            COALESCE ( MAXX ( FILTER ( ALL ( Styles ), Styles[Style] = _s ), Styles[{c}] ), "{DEFAUT_C[c]}" )
     """, None, "10. Style") for c, n in NOMS_STYLE.items()]
for i, m in enumerate(MESURES):
    if m[0] == "Couleur en-tête colonne":
        MESURES[i] = (m[0], 'IF ( SELECTEDVALUE ( Segments[Ordre] ) = 1, [Style accent 2], [Style accent] )', None, m[3])
    elif m[0] == "Fond ligne produit":
        MESURES[i] = (m[0], 'IF ( SELECTEDVALUE ( Lignes_Produit[Niveau_Produit] ) = 1, [Style ligne catégorie], [Style carte] )', None, m[3])
    elif m[0] == "Couleur libellé produit":
        MESURES[i] = (m[0], 'SWITCH ( SELECTEDVALUE ( Lignes_Produit[Niveau_Produit] ), 1, [Style titre], 2, [Style accent], [Style texte doux] )', None, m[3])

# Carte de chaleur des matrices par zone : niveau selon le CA de la cellule / CA maximal du produit sur les zones affichées
MESURES += [
    ("Niveau chaleur zone (ligne)", """
        VAR _v = [CA carnet M (ligne)]
        VAR _max = MAXX ( ALLSELECTED ( Carnet[Zone] ), [CA carnet M (ligne)] )
        VAR _r = DIVIDE ( _v, _max )
        RETURN
            IF ( ISBLANK ( _r ) || NOT ISINSCOPE ( Carnet[Zone] ), BLANK (), SWITCH ( TRUE (), _r >= 0.85, 4, _r >= 0.6, 3, _r >= 0.35, 2, 1 ) )
     """, "0", "10. Style"),
    ("Fond chaleur zone (ligne)", """
        SWITCH ( [Niveau chaleur zone (ligne)], 4, [Style chaleur 4], 3, [Style chaleur 3], 2, [Style chaleur 2], 1, [Style chaleur 1], [Fond ligne produit] )
     """, None, "10. Style"),
    ("Couleur chaleur zone (ligne)", """
        IF ( [Niveau chaleur zone (ligne)] >= 3, [Style chaleur texte], [Style texte] )
     """, None, "10. Style"),
]

FORMATS = {m[0]: m[2] for m in MESURES}
FORMATS_DYN = {m[0]: m[5] for m in MESURES if len(m) > 5}
A_ENVELOPPER = (CARTES + CARTES_TXT + [f"{b} M" for b in M_BASES[:4] + M_BASES[5:]]
                + ["% du carnet (statut)", "Valeur matrice", "Fond matrice", "Couleur police matrice",
                   "Part CA ventilation", "Fond part ventilation", "Couleur part ventilation",
                   "Volume", "Qté échue", "Nb commandes"])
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
    D = "C:\\Users\\YOUAHDANI\\Desktop\\DATA\\PMC SUIVI 2025\\2027\\"
    for p, defaut in (("CheminParametres", D + "Carnet_Modele.xlsx"), ("CheminDonnees", D + "RUN.xlsx"),
                      ("CheminReferentiel", D + "PMC CA 2026.xlsx")):
        parties.append(("expression", p,
            f'{T}expression {p} = "{defaut}" meta [IsParameterQuery = true, Type = "Text", IsParameterQueryRequired = true]\n'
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
                                      colonne("Niveau", "string"), colonne("Valeur", "string"), colonne("Couleur", "string", cache=True),
                                      colonne("Alias", "string", cache=True), colonne("Ordre_Synthese", "int64", cache=True),
                                      colonne("Libelle_Synthese", "string", tri="Ordre_Synthese")], M_SEGMENTS)))

    parties.append(("table", "Reseaux", table("Reseaux", [colonne("Reseau", "string"), colonne("DAS", "string")], M_RESEAUX)))

    parties.append(("table", "Styles", table("Styles", [colonne("Style", "string"), colonne("Libelle", "string", tri="Style")]
                                            + [colonne(c, "string", cache=True) for c in STYLE_COLONNES], M_STYLES)))

    parties.append(("table", "Lignes_Produit", table("Lignes_Produit", [
        colonne("Perimetre", "string"), colonne("Ordre", "double", cache=True), colonne("Libelle", "string"),
        colonne("Colonne_Source", "string"), colonne("Valeur", "string"), colonne("Valeur_Cible", "string"),
        colonne("Champ", "string"), colonne("Niveau_Produit", "int64"), colonne("Ordre_Perimetre", "int64", cache=True),
        colonne("Libelle_Perimetre", "string"), colonne("Niveau_Perimetre", "string"), colonne("Valeur_Perimetre", "string"),
        colonne("Ordre_Global", "int64", cache=True), colonne("Libelle_Affiche", "string", tri="Ordre_Global")], M_LIGNES_PRODUIT)))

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
        colonne("Est_M1", "boolean"),
        colonne("Est_Carnet", "boolean"),
        colonne("Ordre_Echeance", "int64", cache=True),
        colonne("Tranche_Echeance", "string", tri="Ordre_Echeance"),
        colonne("DAS", "string"),
        colonne("Univers", "string"),
        colonne("Categorie", "string"),
        colonne("Famille_Produit", "string"),
        colonne("Sous_Famille", "string"),
        colonne("Marque", "string"),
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
        colonne("Sous_Famille_Groupe", "string", tri="Ordre_Sous_Famille"),
        colonne("Ordre_Sous_Famille", "int64", cache=True),
        colonne("Marque_Groupe", "string", tri="Ordre_Marque"),
        colonne("Ordre_Marque", "int64", cache=True),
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
