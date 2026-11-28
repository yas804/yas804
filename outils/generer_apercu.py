"""Simulation de la page « Carnet PMC » (données de démo, mêmes règles que le modèle) -> docs/apercu_rapport.png
Usage : python3 outils/generer_apercu.py && node outils/capture_apercu.js
"""
from __future__ import annotations
import calendar, html
from collections import defaultdict
from datetime import date, datetime
from pathlib import Path
import openpyxl

R = Path(__file__).resolve().parents[1]
ref = date.today()
fin_m = date(ref.year, ref.month, calendar.monthrange(ref.year, ref.month)[1])
y1, m1 = (ref.year + (ref.month == 12), ref.month % 12 + 1)
fin_m1 = date(y1, m1, calendar.monthrange(y1, m1)[1])

def lire(p):
    ws = openpyxl.load_workbook(p, read_only=True).active
    rows = list(ws.values); h = [str(x).strip() for x in rows[0]]
    return [dict(zip(h, r)) for r in rows[1:]]

def d(v):
    return v.date() if isinstance(v, datetime) else v

exp = lire(R / "modele/demo/Export_Carnet.xlsx")
refa = {str(a["CodeArticle"]): a for a in lire(R / "modele/demo/PMC_CA_2026.xlsx")}
das = {"ARTISANS ET INDUSTRIELS": "REVENTE", "CLASSIQUE": "REVENTE", "MODERNE": "REVENTE"}
lib_statut = {"30": "Confirmé", "25": "Approuvé", "24": "Prod dispo", "20": "Bloqué"}
L = []
for l in exp:
    o = d(l["Date D'Origi"])
    if not o or o > fin_m1:
        continue
    a = refa.get(str(l["Article"]), {})
    st = str(l["Statut Expéd"])
    L.append(dict(res=l["Réseau"], das=das.get(l["Réseau"], "RETAIL"), cde=l["N° cmd"], mt=float(l["Prix Total"]),
                  echu=o < ref, livm=o <= fin_m, court=(o - ref).days <= 3, ret=max(0, (ref - o).days),
                  age=(ref - d(l["date Cmd"])).days, bloq=st == "20" or bool(l["cde Bloca"]),
                  m1=o > fin_m, tc=l["Cat.Client"], mag=l["magasin"], fam=a.get("FAMILLE_EXT", "Non référencé"),
                  cat=a.get("Categorie", "Non référencé"), statut=f"{lib_statut[st]} ({st})" if st in lib_statut else "Autres statuts (regroupés)"))

def M(v): return f"{v/1e6:,.1f} M".replace(",", " ").replace(".", ",")
def P(v): return f"{v*100:.1f} %".replace(".", ",")
def pill(p):
    c, f = ("#15803D", "#DCFCE7") if p < .125 else ("#B45309", "#FEF3C7") if p < .135 else ("#B91C1C", "#FEE2E2")
    return f"<span class='pl' style='color:{c};background:{f}'>{P(p)}</span>"
def agg(ls):
    t = sum(x["mt"] for x in ls); e = sum(x["mt"] for x in ls if x["echu"])
    return t, e, (e / t if t else 0)

cols = [("Pôle PMC", lambda x: True, "#0F766E"), ("Distribution revente", lambda x: x["das"] == "REVENTE", "#1E5AA8"),
        ("BU Retail", lambda x: x["das"] == "RETAIL", "#1E5AA8"), ("Classique", lambda x: x["res"] == "CLASSIQUE", "#1E5AA8"),
        ("Moderne", lambda x: x["res"] == "MODERNE", "#1E5AA8"), ("BtoB (Artisans & ind.)", lambda x: x["res"] == "ARTISANS ET INDUSTRIELS", "#1E5AA8")]
cartes = []
for nom, f, c in cols:
    ls = [x for x in L if f(x)]
    t, e, p = agg(ls)
    lv = sum(x["mt"] for x in ls if x["livm"]); ct = sum(x["mt"] for x in ls if x["court"]); m1v = sum(x["mt"] for x in ls if x["m1"])
    nbe = len({x["cde"] for x in ls if x["echu"]})
    rows = [("Carnet total (échus + M + M+1)", M(t), f"dont M+1 : {M(m1v)}", ""),
            ("Carnet livrable (échus + mois)", M(lv), f"{lv/t*100:.0f} % du carnet", ""),
            ("Livrable 3 jours", M(ct), f"{ct/t*100:.0f} % du carnet", ""),
            ("Carnet échus", M(e) + " " + pill(p), f"{nbe} commandes échues", "background:#FEF3C7")]
    cartes.append(f"<div class='sc'><div class='sh' style='background:{c}'>{nom}</div>" + "".join(
        f"<div class='kr' style='{s}'><div class='l'>{a}</div><div class='v'>{v}</div><div class='i'>{i}</div></div>" for a, v, i, s in rows) + "</div>")

t, e, p = agg(L)
ret = sum(x["mt"] * x["ret"] for x in L if x["echu"]) / e
age = sum(x["mt"] * x["age"] for x in L) / t
nb = len({x["cde"] for x in L}); nbe = len({x["cde"] for x in L if x["echu"]})
bl = sum(x["mt"] for x in L if x["bloq"]); ct = sum(x["mt"] for x in L if x["court"])
def coul(v, a, b): return ("#15803D", "#DCFCE7") if v <= a else ("#B45309", "#FEF3C7") if v <= b else ("#B91C1C", "#FEE2E2")
ce = ("#15803D", "#DCFCE7") if p < .125 else ("#B45309", "#FEF3C7") if p < .135 else ("#B91C1C", "#FEE2E2")
kp = [("Taux d'échu", P(p), "seuil vert &lt; 12,5 %", ce), ("Retard moyen des échus", f"{ret:.0f} j", "vert ≤ 3 j · orange ≤ 7 j", coul(ret, 3, 7)),
      ("Âge moyen du carnet", f"{age:.0f} j", "vert ≤ 7 j · orange ≤ 14 j", coul(age, 7, 14)),
      ("Commandes en carnet", f"{nb:,}".replace(",", " "), f"dont échues : {nbe} ({nbe/nb*100:.1f} %)".replace(".", ","), ("#1E5AA8", "#FFFFFF")),
      ("Carnet bloqué", M(bl), f"statut 20 ou code blocage · {P(bl/t)} du carnet", ("#B91C1C", "#FEE2E2")),
      ("Part livrable", P(ct / t), "Part livrable 3 jours / carnet total", ("#15803D", "#DCFCE7"))]
kpis = "".join(f"<div class='ic' style='background:{f}'><div class='l'>{a}</div><div class='kv' style='color:{c}'>{v}</div><div class='i'>{s}</div></div>" for a, v, s, (c, f) in kp)

def tableau(titre, ls, cle, ordre=None, n=None):
    g = defaultdict(list)
    for x in ls: g[x[cle]].append(x)
    items = sorted(g.items(), key=lambda kv: -sum(x["mt"] for x in kv[1]))
    if n:
        top = items[:n]; rest = [x for _, v in items[n:] for x in v]
        items = top + ([("Autres catégories", rest)] if rest else [])
    lignes = "".join(f"<tr><td>{html.escape(str(k))}</td><td class='r'>{agg(v)[0]/1e6:.1f}".replace(".", ",") + f"</td><td class='r o'>{agg(v)[1]/1e6:.1f}".replace(".", ",") + f"</td><td class='r'>{pill(agg(v)[2])}</td></tr>" for k, v in items)
    return f"<div class='c'><h2>{titre}</h2><p class='s'>M€ · carnet et % échu</p><table class='t'><tr><th></th><th>Carnet M€</th><th>Échu M€</th><th>% échu</th></tr>{lignes}</table></div>"

def matrice(titre, ls):
    def top(cle, n):
        g = defaultdict(float)
        for x in L: g[x[cle]] += x["mt"]
        return [k for k, _ in sorted(g.items(), key=lambda kv: -kv[1])[:n]]
    mags, fams = top("mag", 3), top("fam", 4)
    gm = lambda x: x["mag"] if x["mag"] in mags else "Autres"
    gf = lambda x: x["fam"] if x["fam"] in fams else "Autres familles"
    colsf = fams + ["Autres familles"]
    cel = defaultdict(float)
    for x in ls: cel[(gm(x), gf(x))] += x["mt"]
    mx = max(cel.values())
    def bleu(v):
        r = v / mx
        return "#8FB0DC" if r >= .8 else "#A9C2E5" if r >= .6 else "#C3D5EE" if r >= .4 else "#DCE6F5" if r >= .2 else "#EEF3FA"
    h = "<tr><th>Magasin usine</th>" + "".join(f"<th>{c}</th>" for c in colsf) + "<th>Total</th><th>Échu</th><th>% échu</th></tr>"
    body = ""
    for m in mags + ["Autres"]:
        sub = [x for x in ls if gm(x) == m]; tt, ee, pp = agg(sub)
        body += f"<tr><td><b>{m}</b></td>" + "".join(f"<td class='r' style='background:{bleu(cel[(m, c)])}'>{cel[(m, c)]/1e6:.1f}</td>".replace(".", ",") for c in colsf) + f"<td class='r'><b>{tt/1e6:.1f}</b></td><td class='r o'>{ee/1e6:.1f}</td><td class='r'>{pill(pp)}</td></tr>".replace(".", ",", 2)
    tt, ee, pp = agg(ls)
    body += "<tr class='tot'><td>Total</td>" + "".join(f"<td class='r'>{sum(cel[(m, c)] for m in mags + ['Autres'])/1e6:.1f}</td>".replace(".", ",") for c in colsf) + f"<td class='r'>{tt/1e6:.1f}</td><td class='r'>{ee/1e6:.1f}</td><td class='r'>{pill(pp)}</td></tr>".replace(".", ",", 2)
    return f"<div class='c'><h2>{titre}</h2><p class='s'>M€ · magasins principaux puis « Autres » · dégradé de bleu : poids du carnet · pastille : % échu</p><table class='mx'>{h}{body}</table></div>"

f = lambda cond: [x for x in L if cond(x)]
rev = f(lambda x: x["das"] == "REVENTE"); cla = f(lambda x: x["res"] == "CLASSIQUE")
html_page = f"""<!doctype html><html lang=fr><meta charset=utf-8><style>
*{{box-sizing:border-box;margin:0;padding:0}} body{{width:1600px;background:#F4F7FB;font-family:'Segoe UI',Inter,Arial,sans-serif;color:#1E293B}}
.bn{{background:#13233B;color:#fff;height:88px;display:flex;align-items:center;justify-content:space-between;padding:0 24px}}
.logo{{width:120px;height:52px;border-radius:10px;display:flex;align-items:center;justify-content:center;font-weight:700;font-size:22px}}
.bn h1{{font-size:24px;text-align:center}} .bn .bm{{font-size:12px;color:#CBD5E1;text-align:center;margin-top:4px}}
.sx{{font-size:12px;line-height:1.5}} .sx b{{font-size:13px}} .sx span{{color:#CBD5E1}}
.w{{padding:16px 24px}} .ks{{display:grid;grid-template-columns:repeat(6,1fr);gap:13px}}
.sc{{background:#fff;border:1px solid #E2E8F0;border-radius:12px;overflow:hidden}} .sh{{color:#fff;font-weight:700;font-size:13px;padding:6px 12px}}
.kr{{padding:6px 12px;border-top:1px solid #EEF2F7;height:66px}} .l{{font-size:11px;color:#64748B}} .v{{font-size:21px;font-weight:700;margin-top:1px}}
.i{{font-size:10.5px;color:#64748B;font-weight:600}} .pl{{font-size:11px;font-weight:700;border-radius:6px;padding:1px 6px;vertical-align:middle}}
.is{{display:grid;grid-template-columns:repeat(6,210px);gap:13px;margin-top:14px}} .ic{{border:1px solid #E2E8F0;border-radius:12px;padding:9px 12px;height:92px}}
.kv{{font-size:26px;font-weight:700;margin:4px 0}}
.g2{{display:grid;grid-template-columns:508px 1031px;gap:13px;margin-top:14px}} .g3{{display:grid;grid-template-columns:1031px 508px;gap:13px;margin-top:14px}}
.c{{background:#fff;border:1px solid #E2E8F0;border-radius:12px;padding:12px 14px}} .c h2{{font-size:14px;color:#13233B}} .s{{font-size:10.5px;color:#64748B;margin:2px 0 8px}}
.t,.mx{{width:100%;border-collapse:collapse;font-size:12px}} .t th{{font-size:10.5px;color:#64748B;text-align:right;font-weight:600;padding:3px 6px}}
.t td{{padding:4px 6px}} .r{{text-align:right}} .o{{color:#B45309}}
.mx th{{background:#13233B;color:#fff;padding:6px;text-align:right;font-size:11.5px}} .mx th:first-child{{text-align:left}} .mx td{{padding:6px;border-bottom:1px solid #E2E8F0}}
.tot td{{background:#EEF2F7;font-weight:700;color:#13233B}} .ft{{font-size:10.5px;color:#64748B;margin:14px 0 4px}}
.tag{{position:absolute;top:60px;right:640px;background:#B91C1C;color:#fff;font-size:11px;padding:3px 10px;border-radius:10px}}
</style><body>
<div class=bn><div style='display:flex;gap:12px;align-items:center'><div class=logo style='background:#1E5AA8'>SM</div><div class=sx><b>Société SM</b><br><span>[Nom société 1]</span></div></div>
<div><h1>Carnet de commandes – Pilotage</h1><div class=bm>Pôle PMC · [Direction] · [Plateforme]</div></div>
<div style='display:flex;gap:14px;align-items:center'><div class=sx>Mise à jour<br><b>{ref:%d/%m/%Y}</b></div><div class=sx><b>Société RB</b><br><span>[Nom société 2]</span></div><div class=logo style='background:#0F766E'>RB</div></div></div>
<div class=w><div class=ks>{''.join(cartes)}</div><div class=is>{kpis}</div>
<div style='display:grid;grid-template-columns:770px 770px;gap:13px;margin-top:14px'>{tableau("Carnet par type de client · Classique", cla, "tc")}{tableau("Carnet par statut d'expédition · Distribution revente", rev, "statut")}</div>
<div style='background:#EEF3FA;color:#13233B;font-weight:600;border-radius:8px;padding:8px 12px;margin-top:14px'>Détail par produit (catégorie, famille, sous-famille, marque, univers) : page « Carnet par produit »</div>
<div class=ft>Mise en forme conditionnelle : pastille % échu verte &lt; 12,5 % · orange &lt; 13,5 % · rouge au-delà. Dates calculées sur la date d'origine au {ref:%d/%m/%Y} : échus = date dépassée · livrable = échus + mois en cours · carnet total = échus + M + M+1.</div>
</div><div class=tag>SIMULATION – données fictives</div></body></html>"""
(R / "docs" / "apercu_rapport.html").write_text(html_page, encoding="utf-8")

for l, x in zip([l for l in exp if d(l["Date D'Origi"]) and d(l["Date D'Origi"]) <= fin_m1], L):
    a = refa.get(str(l["Article"]), {})
    x.update(q=int(l["Qte"]), sf=a.get("SS_FAMILLE_EXT", "Non référencé"), marque=a.get("MARQUE_REGROUPEMENT", "Non référencé"))

import sys
sys.path.insert(0, str(R / "outils"))
from generer_classeur import LIGNES_PRODUIT, SEGMENTS
alias = {sg[5]: sg for sg in SEGMENTS}
champ = {"Categorie": "cat", "FAMILLE_EXT": "fam", "SS_FAMILLE_EXT": "sf"}
niveau = {"Categorie": 1, "FAMILLE_EXT": 2, "SS_FAMILLE_EXT": 3}

def tableau_produit(per, lignes):
    sg = alias[per]
    if sg[2] == "DAS": base = [x for x in L if x["das"] == sg[3]]
    elif sg[2] == "Réseau": base = [x for x in L if x["res"] == sg[3]]
    else: base = L
    tot = sum(x["mt"] for x in base)
    rows = ""
    for lib, cs in lignes:
        ls = [x for x in base if str(x[champ[cs]]).upper() == lib.upper()]
        if not ls: continue
        ca = sum(x["mt"] for x in ls); q = sum(x["q"] for x in ls); qe = sum(x["q"] for x in ls if x["echu"])
        n = niveau[cs]
        pre = {1: "", 2: "&nbsp;&nbsp;&nbsp;&nbsp;› ", 3: "&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;· "}[n]
        coul = {1: "#13233B;font-weight:700", 2: "#1E5AA8", 3: "#64748B"}[n]
        bg = "background:#EEF3FA" if n == 1 else ""
        fr = lambda v, n: f"{v:,.{n}f}".replace(",", " ").replace(".", ",")
        rows += (f"<tr style='{bg}'><td style='color:{coul}'>{pre}{html.escape(lib)}</td><td class='r'>{fr(ca/1e6, 2)}</td><td class='r'>{fr(ca/tot*100, 1)} %</td>"
                 f"<td class='r'>{fr(q, 0)}</td><td class='r o'>{fr(qe, 0)}</td><td class='r'>{pill(qe/q if q else 0)}</td></tr>")
    couleur = "#0F766E" if per == "PMC" else "#1E5AA8"
    return (f"<div><div class='st' style='background:{couleur}'>{sg[1]}</div><div class='c'><table class='tp'><tr><th style='text-align:left'>Produit</th>"
            f"<th>CA carnet (M€)</th><th>Part du CA</th><th>Qté carnet</th><th>Qté échue</th><th>% qté échue</th></tr>{rows}</table></div></div>")

blocs = [tableau_produit(per, lignes) for per, lignes in LIGNES_PRODUIT]

def matrice_zones():
    lignes = dict(LIGNES_PRODUIT)["CLASSIQUE"]
    base = [x for x in L if x["res"] == "CLASSIQUE"]
    for x, l in zip(L, [l for l in exp if d(l["Date D'Origi"]) and d(l["Date D'Origi"]) <= fin_m1]):
        x["zone"] = l.get("Zone") or "Sans zone"
    zones = sorted({x["zone"] for x in base})
    fr = lambda v, n: f"{v:,.{n}f}".replace(",", " ").replace(".", ",")
    h1 = "<tr><th rowspan=2 style='text-align:left'>Produit</th>" + "".join(f"<th colspan=3>{z}</th>" for z in zones) + "<th colspan=3>Total</th></tr>"
    h2 = "<tr>" + "<th>CA M€</th><th>Qté</th><th>Qté échue</th>" * (len(zones) + 1) + "</tr>"
    rows = ""
    for lib, cs in lignes:
        ls = [x for x in base if str(x[champ[cs]]).upper() == lib.upper()]
        if not ls: continue
        n = niveau[cs]
        pre = {1: "", 2: "&nbsp;&nbsp;&nbsp;&nbsp;› ", 3: "&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;· "}[n]
        coul = {1: "#13233B;font-weight:700", 2: "#1E5AA8", 3: "#64748B"}[n]
        cells = ""
        for z in zones + [None]:
            sub = [x for x in ls if z is None or x["zone"] == z]
            cells += f"<td class='r'>{fr(sum(x['mt'] for x in sub)/1e6, 2)}</td><td class='r'>{fr(sum(x['q'] for x in sub), 0)}</td><td class='r o'>{fr(sum(x['q'] for x in sub if x['echu']), 0)}</td>"
        rows += f"<tr style='{'background:#EEF3FA' if n == 1 else ''}'><td style='color:{coul}'>{pre}{html.escape(lib)}</td>{cells}</tr>"
    return f"<div class='st' style='background:#1E5AA8'>Classique · carnet par produit et par zone</div><div class='c'><table class='mz'>{h1}{h2}{rows}</table></div>"

zone_html = matrice_zones()
page2 = html_page.split("<div class=w>")[0].replace("</style>", """.st{color:#fff;font-weight:700;font-size:15px;border-radius:8px;padding:8px 14px;margin:16px 0 6px}
.tp{width:100%;border-collapse:collapse;font-size:12px}.tp th{font-size:11px;color:#64748B;text-align:right;padding:5px 6px;border-bottom:1px solid #CBD5E1}
.tp td{padding:5px 6px;border-bottom:1px solid #EEF2F7}.g6{display:grid;grid-template-columns:770px 770px;gap:0 12px}
.mz{width:100%;border-collapse:collapse;font-size:11.5px}.mz th{background:#13233B;color:#fff;padding:5px;font-size:10.5px;border:1px solid #2A3B55}.mz td{padding:5px;border-bottom:1px solid #EEF2F7}</style>""") + \
    "<div class=w><div class=g6>" + "".join(blocs) + "</div>" + zone_html + "<div class=ft>Fond bleu clair = catégorie · › famille · · sous-famille · CA carnet = échus + M + M+1 · pastille % qté échue : vert &lt; 12,5 % · orange &lt; 13,5 % · rouge au-delà.</div></div><div class=tag>SIMULATION – données fictives</div></body></html>"
(R / "docs" / "apercu_produit.html").write_text(page2, encoding="utf-8")
print("docs/apercu_rapport.html", len(L), "lignes en carnet")
