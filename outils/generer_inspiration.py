"""5 planches d'inspiration (visuels) + 5 thèmes Power BI + message pour Claude Code -> docs/inspiration_visuels/"""
import json
from pathlib import Path
R = Path(__file__).resolve().parents[1] / "docs" / "inspiration_visuels"

# jetons identiques à la feuille Styles + couleurs de graphiques (série 1 = carnet, 2 = échu, 3/4 = livrables, 5+ = autres)
STYLES = [
    dict(code="V1", nom="Minimal clair", police="Segoe UI", rayon=14, barre=10,
         page="#F7F8FA", carte="#FFFFFF", bordure="#E8EAEE", texte="#111827", texte_doux="#6B7280", titre="#111827",
         bandeau="#FFFFFF", bandeau_texte="#111827", bandeau_texte_doux="#6B7280", entete="#F3F4F6", entete_texte="#374151",
         accent="#14B8A6", accent2="#6366F1", echu="#F97316", echus_fond="#FFF7ED", ligne_categorie="#F0FDFA", total_fond="#F3F4F6",
         series=["#14B8A6", "#F97316", "#94A3B8", "#6366F1", "#CBD5E1", "#0F766E"]),
    dict(code="V2", nom="Corporate marine", police="Segoe UI", rayon=6, barre=16,
         page="#EEF2F7", carte="#FFFFFF", bordure="#D5DEE9", texte="#1B2A41", texte_doux="#5C6B80", titre="#0F2744",
         bandeau="#0F2744", bandeau_texte="#FFFFFF", bandeau_texte_doux="#A9B8CC", entete="#0F2744", entete_texte="#FFFFFF",
         accent="#1F5FAD", accent2="#2E8B8B", echu="#C8501E", echus_fond="#FCEFE7", ligne_categorie="#EAF1FA", total_fond="#E4EAF2",
         series=["#1F5FAD", "#C8501E", "#7FA7D9", "#2E8B8B", "#B8C7DB", "#0F2744"]),
    dict(code="V3", nom="Sombre néon", police="Segoe UI", rayon=12, barre=12,
         page="#0A0F1E", carte="#121A2E", bordure="#22304D", texte="#E5ECFF", texte_doux="#8A97B8", titre="#FFFFFF",
         bandeau="#0D1426", bandeau_texte="#FFFFFF", bandeau_texte_doux="#8A97B8", entete="#1A2440", entete_texte="#E5ECFF",
         accent="#22D3EE", accent2="#A78BFA", echu="#FB7185", echus_fond="#2A1420", ligne_categorie="#16213B", total_fond="#1A2440",
         series=["#22D3EE", "#FB7185", "#A78BFA", "#34D399", "#475569", "#FBBF24"]),
    dict(code="V4", nom="Pastel doux", police="Segoe UI", rayon=18, barre=14,
         page="#FAF7F2", carte="#FFFFFF", bordure="#EDE6DA", texte="#3D3A35", texte_doux="#8A8478", titre="#3D3A35",
         bandeau="#F3ECE1", bandeau_texte="#3D3A35", bandeau_texte_doux="#8A8478", entete="#F3ECE1", entete_texte="#5A554C",
         accent="#7FB3A8", accent2="#B3A4D6", echu="#E8A87C", echus_fond="#FDF1E8", ligne_categorie="#EEF6F4", total_fond="#F3ECE1",
         series=["#7FB3A8", "#E8A87C", "#B3A4D6", "#9BC1E0", "#E6D3A3", "#C9A6A6"]),
    dict(code="V5", nom="Contraste éditorial", police="Segoe UI", rayon=0, barre=12,
         page="#FFFFFF", carte="#FFFFFF", bordure="#111111", texte="#111111", texte_doux="#555555", titre="#111111",
         bandeau="#111111", bandeau_texte="#FFFFFF", bandeau_texte_doux="#BBBBBB", entete="#111111", entete_texte="#FFFFFF",
         accent="#111111", accent2="#7A7A7A", echu="#E4572E", echus_fond="#FDECE7", ligne_categorie="#F2F2F2", total_fond="#EDEDED",
         series=["#111111", "#E4572E", "#9A9A9A", "#555555", "#D0D0D0", "#2B2B2B"]),
]
JETONS = ["page", "carte", "bordure", "texte", "texte_doux", "titre", "bandeau", "bandeau_texte", "bandeau_texte_doux",
          "entete", "entete_texte", "accent", "accent2", "echu", "echus_fond", "ligne_categorie", "total_fond"]

# données d'exemple (fictives)
KPI = [("Carnet total", "69,6 M", "échus + M + M+1"), ("Livrable mois", "45,8 M", "66 % du carnet"), ("Livrable 3 jours", "47,1 M", "68 %"), ("Carnet échus", "41,2 M", "59 %")]
ECH = [("Échus", 41.2), ("Livrable mois", 45.8), ("Livrable 3 j", 47.1), ("Carnet total", 69.6)]
CAT = [("MATELAS", 20.0, 11.7), ("BANQUETTE", 15.3, 8.6), ("REMBOURRAGE", 8.2, 5.1), ("EMBALLAGE & AUTO", 7.3, 4.5), ("OREILLER", 5.3, 3.1), ("COUETTE", 4.5, 2.8)]
ZONES = ["Zone 1", "Zone 2", "Zone 3", "Zone 4"]
MAT = [("BANQUETTE", [1.85, 1.17, 1.31, 1.25], 1), ("› BQ NUE", [0.61, 0.44, 0.51, 0.68], 2), ("› BQ PRETE A L EMPLOI", [1.25, 0.73, 0.80, 0.57], 2),
       ("MATELAS", [1.70, 1.84, 2.39, 1.90], 1), ("› MA RESSORT", [0.36, 0.57, 0.71, 0.46], 2), ("› MA MOUSSE", [0.42, 0.29, 0.63, 0.21], 2),
       ("REMBOURRAGE", [1.10, 0.71, 1.10, 0.96], 1)]
COMPO = [("Échus", 41.2), ("Mois M", 4.6), ("Mois M+1", 23.9)]


def planche(s):
    S = s["series"]
    f = lambda v: f"{v:.1f}".replace(".", ",")
    kpis = "".join(f"<div class=k><div class=kl>{a}</div><div class=kv style='color:{s['echu'] if 'échus' in a else s['texte']}'>{v}</div><div class=ks>{x}</div></div>" for a, v, x in KPI)
    mx = max(v for _, v in ECH)
    cols_ = "".join(f"<div class=cc><div class=cvl>{f(v)} M</div><div class=cb style='height:{v / mx * 170:.0f}px;background:{c}'></div><div class=cl>{n}</div></div>"
                    for (n, v), c in zip(ECH, [S[1], S[0], S[3], S[5]]))
    mxc = max(t for _, t, _ in CAT)
    barres = "".join(f"<div class=br><span class=bl>{n}</span><span class=bt><i style='width:{t / mxc * 100:.0f}%;background:{S[0]}'></i><i style='width:{e / mxc * 100:.0f}%;background:{S[1]}'></i></span><span class=bv>{f(t)}<em> / {f(e)}</em></span></div>" for n, t, e in CAT)
    tot = sum(v for _, v in COMPO); acc = 0; segs = ""
    for (n, v), c in zip(COMPO, [S[1], S[0], S[2]]):
        segs += f"{c} {acc / tot * 360:.0f}deg {(acc + v) / tot * 360:.0f}deg,"; acc += v
    donut = f"<div class=dn style='background:conic-gradient({segs[:-1]})'><div class=dh style='background:{s['carte']}'><b>69,6 M</b><span>carnet</span></div></div>"
    leg = "".join(f"<span><i style='background:{c}'></i>{n} · {f(v)} M</span>" for (n, v), c in zip(COMPO, [S[1], S[0], S[2]]))
    mmax = max(max(v) for _, v, _ in MAT)
    def heat(v):
        a = 0.12 + 0.75 * v / mmax
        return f"background:color-mix(in srgb,{s['accent']} {a * 100:.0f}%,{s['carte']})"
    mrows = "".join(f"<tr class='n{n}'><td>{l}</td>" + "".join(f"<td class=r style='{heat(v)}'>{f(v)}</td>" for v in vals) + f"<td class='r t'>{f(sum(vals))}</td></tr>" for l, vals, n in MAT)
    pills = "".join(f"<tr><td>{n}</td><td class=r>{f(t)}</td><td class=r style='color:{s['echu']}'>{f(e)}</td><td class=r><span class=pl style='background:{s['echus_fond']};color:{s['echu']}'>{e / t * 100:.0f} %</span></td><td><span class=mini><i style='width:{e / t * 100:.0f}%;background:{s['echu']}'></i></span></td></tr>" for n, t, e in CAT[:5])
    r = s["rayon"]
    return f"""<!doctype html><meta charset=utf-8><style>
*{{box-sizing:border-box;margin:0;padding:0}}body{{width:1600px;background:{s['page']};color:{s['texte']};font-family:'{s['police']}',Inter,Arial,sans-serif}}
.hd{{background:{s['bandeau']};color:{s['bandeau_texte']};padding:18px 28px;display:flex;justify-content:space-between;align-items:center;border-bottom:3px solid {s['accent']}}}
.hd h1{{font-size:24px}}.hd span{{color:{s['bandeau_texte_doux']};font-size:12px}}.w{{padding:20px 28px;display:grid;grid-template-columns:repeat(12,1fr);gap:16px}}
.c{{background:{s['carte']};border:1px solid {s['bordure']};border-radius:{r}px;padding:16px 18px;box-shadow:0 2px 10px rgba(0,0,0,.05)}}.c h3{{font-size:13px;color:{s['titre']};margin-bottom:12px;letter-spacing:.2px}}
.c h3 small{{font-weight:400;color:{s['texte_doux']};margin-left:6px}}.kk{{grid-column:span 12;display:grid;grid-template-columns:repeat(4,1fr);gap:16px}}
.k{{background:{s['carte']};border:1px solid {s['bordure']};border-radius:{r}px;padding:14px 18px;border-top:4px solid {s['accent']}}}.kl{{font-size:11px;text-transform:uppercase;letter-spacing:.7px;color:{s['texte_doux']};font-weight:600}}
.kv{{font-size:30px;font-weight:800;margin:6px 0 2px}}.ks{{font-size:11px;color:{s['texte_doux']}}}
.s4{{grid-column:span 4}}.s5{{grid-column:span 5}}.s7{{grid-column:span 7}}.s8{{grid-column:span 8}}
.cs{{display:flex;align-items:flex-end;justify-content:space-around;height:230px}}.cc{{display:flex;flex-direction:column;align-items:center;width:90px}}
.cb{{width:{s['barre'] * 3.4:.0f}px;border-radius:{min(r, 8)}px {min(r, 8)}px 0 0}}.cvl{{font-size:13px;font-weight:700;margin-bottom:6px}}.cl{{font-size:11px;color:{s['texte_doux']};margin-top:8px;text-align:center}}
.br{{display:grid;grid-template-columns:140px 1fr 110px;gap:10px;align-items:center;margin:9px 0;font-size:12px}}.bt{{display:flex;flex-direction:column;gap:3px}}
.bt i{{display:block;height:{s['barre'] / 2 + 2:.0f}px;border-radius:{min(r, 6)}px}}.bv{{text-align:right;font-weight:700}}.bv em{{font-style:normal;color:{s['echu']};font-weight:600}}
.dw{{display:flex;gap:24px;align-items:center}}.dn{{width:190px;height:190px;border-radius:50%;display:flex;align-items:center;justify-content:center}}
.dh{{width:120px;height:120px;border-radius:50%;display:flex;flex-direction:column;align-items:center;justify-content:center}}.dh b{{font-size:22px}}.dh span{{font-size:11px;color:{s['texte_doux']}}}
.lg{{display:flex;flex-direction:column;gap:10px;font-size:12px}}.lg i,.lgh i{{display:inline-block;width:10px;height:10px;border-radius:3px;margin-right:6px}}
.lgh{{display:flex;gap:16px;font-size:11px;color:{s['texte_doux']};margin-bottom:6px}}
table{{width:100%;border-collapse:collapse;font-size:12px}}th{{background:{s['entete']};color:{s['entete_texte']};padding:7px 8px;font-size:11px;text-align:right}}th:first-child{{text-align:left}}
td{{padding:6px 8px;border-bottom:1px solid {s['bordure']}}}.r{{text-align:right}}.t{{font-weight:800;background:{s['total_fond']}}}.n1 td:first-child{{font-weight:700}}.n1{{background:{s['ligne_categorie']}}}
.n2 td:first-child{{color:{s['accent']};padding-left:20px}}.pl{{border-radius:20px;padding:2px 9px;font-weight:700;font-size:11px}}
.mini{{display:block;width:90px;height:6px;background:{s['bordure']};border-radius:3px;overflow:hidden}}.mini i{{display:block;height:100%}}
.ft{{grid-column:span 12;font-size:11px;color:{s['texte_doux']}}}</style><body>
<div class=hd><div><h1>{s['code']} · {s['nom']}</h1><span>Planche d'inspiration – visuels du carnet de commandes (données fictives)</span></div><span>Thème : theme_{s['code']}.json</span></div>
<div class=w><div class=kk>{kpis}</div>
<div class='c s5'><h3>Histogramme · échéancier du carnet<small>M€</small></h3><div class=cs>{cols_}</div></div>
<div class='c s7'><h3>Barres groupées · carnet et échu par catégorie<small>M€</small></h3><div class=lgh><span><i style='background:{S[0]}'></i>Carnet</span><span><i style='background:{S[1]}'></i>Échu</span></div>{barres}</div>
<div class='c s4'><h3>Anneau · composition du carnet</h3><div class=dw>{donut}<div class=lg>{leg}</div></div></div>
<div class='c s8'><h3>Matrice carte de chaleur · produit × zone<small>CA M€</small></h3><table><tr><th>Produit</th>{''.join(f'<th>{z}</th>' for z in ZONES)}<th>Total</th></tr>{mrows}</table></div>
<div class='c s8'><h3>Tableau avec pastilles et mini-barres · % échu</h3><table><tr><th>Catégorie</th><th>Carnet M€</th><th>Échu M€</th><th>% échu</th><th></th></tr>{pills}</table></div>
<div class='c s4'><h3>Jetons du style (feuille Styles)</h3><table>{''.join(f"<tr><td>{j}</td><td class=r><span class=pl style='background:{s[j]};color:{s['texte'] if j not in ('bandeau','entete') else s['bandeau_texte']};border:1px solid {s['bordure']}'>{s[j]}</span></td></tr>" for j in ['page','carte','accent','accent2','echu','entete'])}</table></div>
<div class=ft>Exemple non contractuel · chiffres fictifs · à adapter au rapport Carnet PMC</div></div></body>"""


def theme(s):
    S = s["series"]
    lit = lambda c: {"solid": {"color": c}}
    return {
        "name": f"Carnet {s['code']} – {s['nom']}",
        "dataColors": S + ["#8B5CF6", "#0EA5E9"],
        "good": "#16A34A", "neutral": s["echu"], "bad": "#DC2626",
        "maximum": s["accent"], "center": s["ligne_categorie"], "minimum": s["carte"],
        "background": s["carte"], "foreground": s["texte"], "tableAccent": s["accent"],
        "textClasses": {
            "title": {"fontFace": f"{s['police']} Semibold", "fontSize": 12, "color": s["titre"]},
            "header": {"fontFace": f"{s['police']} Semibold", "fontSize": 10, "color": s["entete_texte"]},
            "label": {"fontFace": s["police"], "fontSize": 9, "color": s["texte_doux"]},
            "callout": {"fontFace": f"{s['police']} Bold", "fontSize": 24, "color": s["texte"]},
        },
        "visualStyles": {
            "*": {"*": {
                "background": [{"show": True, "color": lit(s["carte"]), "transparency": 0}],
                "border": [{"show": True, "color": lit(s["bordure"]), "radius": s["rayon"]}],
                "dropShadow": [{"show": s["rayon"] > 0, "position": "Outer", "preset": "BottomRight", "transparency": 88}],
                "title": [{"show": True, "fontColor": lit(s["titre"]), "fontSize": 12, "bold": True}],
                "padding": [{"top": 12, "bottom": 12, "left": 14, "right": 14}],
            }},
            "page": {"*": {"background": [{"color": lit(s["page"]), "transparency": 0}], "outspace": [{"color": lit(s["page"])}]}},
            "clusteredColumnChart": {"*": {
                "labels": [{"show": True, "color": lit(s["texte"]), "fontSize": 10, "labelDisplayUnits": 1000000, "labelPrecision": 1}],
                "valueAxis": [{"show": False, "gridlineShow": False}],
                "categoryAxis": [{"labelColor": lit(s["texte_doux"]), "fontSize": 10, "showAxisTitle": False, "innerPadding": 30}],
                "legend": [{"show": True, "position": "Bottom", "labelColor": lit(s["texte_doux"])}]}},
            "clusteredBarChart": {"*": {
                "labels": [{"show": True, "color": lit(s["texte"]), "fontSize": 9, "labelDisplayUnits": 1000000, "labelPrecision": 1}],
                "valueAxis": [{"show": False, "gridlineShow": False}],
                "categoryAxis": [{"labelColor": lit(s["texte"]), "fontSize": 10, "showAxisTitle": False, "innerPadding": 35}],
                "legend": [{"show": True, "position": "TopRight", "labelColor": lit(s["texte_doux"])}]}},
            "donutChart": {"*": {"legend": [{"show": True, "position": "Right", "labelColor": lit(s["texte_doux"])}],
                                 "labels": [{"show": True, "labelStyle": "Category, percent of total", "color": lit(s["texte"])}]}},
            "tableEx": {"*": {
                "grid": [{"gridHorizontal": True, "gridHorizontalColor": lit(s["bordure"]), "gridVertical": False, "rowPadding": 4}],
                "columnHeaders": [{"fontColor": lit(s["entete_texte"]), "backColor": lit(s["entete"]), "fontSize": 9, "bold": True}],
                "values": [{"fontColorPrimary": lit(s["texte"]), "backColorPrimary": lit(s["carte"]), "fontColorSecondary": lit(s["texte"]),
                            "backColorSecondary": lit(s["ligne_categorie"]), "fontSize": 9}],
                "total": [{"fontColor": lit(s["titre"]), "backColor": lit(s["total_fond"]), "bold": True}]}},
            "pivotTable": {"*": {
                "grid": [{"gridHorizontal": True, "gridHorizontalColor": lit(s["bordure"]), "rowPadding": 4}],
                "columnHeaders": [{"fontColor": lit(s["entete_texte"]), "backColor": lit(s["entete"]), "fontSize": 9, "bold": True}],
                "rowHeaders": [{"fontColor": lit(s["texte"]), "backColor": lit(s["carte"]), "fontSize": 9}],
                "values": [{"fontColorPrimary": lit(s["texte"]), "backColorPrimary": lit(s["carte"]), "backColorSecondary": lit(s["carte"]), "fontSize": 9}],
                "total": [{"fontColor": lit(s["titre"]), "backColor": lit(s["total_fond"]), "bold": True}]}},
            "card": {"*": {"labels": [{"color": lit(s["texte"]), "fontSize": 24}], "categoryLabels": [{"show": True, "color": lit(s["texte_doux"])}]}},
        },
    }


for s in STYLES:
    (R / f"planche_{s['code']}.html").write_text(planche(s), encoding="utf-8")
    (R / f"theme_{s['code']}.json").write_text(json.dumps(theme(s), ensure_ascii=False, indent=2), encoding="utf-8")

# message pour Claude Code
lignes = "\n".join(f"| {s['code']} | {s['nom']} | " + " | ".join(s[j] for j in JETONS) + " | " + ", ".join(s["series"]) + f" | {s['rayon']} |" for s in STYLES)
msg = f"""# Message à envoyer à Claude Code (session locale du projet Carnet PMC)

Copiez le texte ci-dessous dans Claude Code. Joignez les 5 images `planche_V1.png` à `planche_V5.png` et mettez les 5 fichiers `theme_V*.json` dans le dossier du projet, par exemple `docs/inspiration_visuels/`.

---

Lis CLAUDE.md. Je veux 5 nouveaux styles de visuels pour mon rapport, inspirés des planches jointes (V1 Minimal clair, V2 Corporate marine, V3 Sombre néon, V4 Pastel doux, V5 Contraste éditorial). Garde mes indicateurs, mes pages et mes règles de calcul tels quels.

1. **Styles (couleurs des visuels)** : ajoute les 5 styles V1 à V5 dans `STYLES` de `outils/generer_classeur.py` (feuille Styles), avec les jetons du tableau ci-dessous. Ils doivent apparaître dans le segment « Style » existant, en plus de A à J.
2. **Couleurs des graphiques** : les séries des histogrammes et des barres doivent suivre le style choisi.
   - Série 1 = carnet, série 2 = échu, séries 3 et 4 = livrables (colonne « séries » du tableau).
   - Si Power BI n'accepte pas une couleur de série par mesure, crée une mesure de couleur par série (« Style série 1 » … « Style série 4 ») et applique-la en mise en forme conditionnelle de la couleur des barres.
   - Sinon, garde des couleurs fixes et applique le thème JSON.
3. **Thèmes JSON** : copie `theme_V1.json` … `theme_V5.json` dans `powerbi/`. Ajoute dans `generer_pbip.py` une option pour choisir le thème importé (paramètre ou constante `THEME_RAPPORT`), à l'endroit où `theme_carnet.json` est copié dans `StaticResources/RegisteredResources`. Indique-moi aussi comment l'importer à la main : Affichage › Thèmes › Parcourir les thèmes.
4. **Formes des visuels, d'après les planches** :
   - histogramme de l'échéancier : colonnes épaisses avec étiquettes au-dessus, sans axe des valeurs ni quadrillage ;
   - barres groupées carnet / échu : barres fines (`innerPadding` 30–35 %), étiquettes en bout de barre, légende en haut à droite ;
   - **anneau** (donutChart) « Composition du carnet » (échus / mois M / mois M+1) sur la page Carnet PMC, à la place de la barre de composition si c'est plus lisible ;
   - matrices produit × zone en **carte de chaleur** : fond dégradé selon le CA (couleur d'accent du style), ligne catégorie sur fond `ligne_categorie`, total en gras ;
   - tableaux avec **pastilles** % échu et **mini-barres** (barres de données) sur le % échu ;
   - cartes de chiffres clés avec une barre d'accent en haut, libellé en majuscules, grand chiffre ; arrondi = colonne « rayon ».
5. **Filtres** : ajoute en haut de chaque page (sous le bandeau, synchronisés comme le segment Style) des segments déroulants **DAS**, **Réseau**, **Zone**, **Catégorie** et **Société**. Les visuels de périmètre qui ont un filtre fixe `Segments[Ordre]` doivent rester cohérents.
6. Régénère (generer_classeur, generer_tmdl, generer_pbip avec `--schemas`), vérifie qu'il n'y a ni erreur de schéma ni référence inconnue, puis mets à jour CLAUDE.md. Rappelle-moi de recopier Carnet_Modele.xlsx (nouveaux styles).

Jetons des 5 styles (ordre des colonnes de la feuille Styles : {", ".join(JETONS)}) :

| Code | Nom | {" | ".join(JETONS)} | séries (graphiques) | rayon |
|---|---|{"---|" * len(JETONS)}---|---|
{lignes}
"""
(R / "MESSAGE_POUR_CLAUDE_CODE.md").write_text(msg, encoding="utf-8")
print("ok")
