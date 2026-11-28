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

def matrice_produit(titre, cle, n=6, autres="Autres"):
    g = defaultdict(float)
    for x in L: g[x[cle]] += x["mt"]
    top = [k for k, _ in sorted(g.items(), key=lambda kv: -kv[1])[:n]]
    cats = top + [autres]
    gc = lambda x: x[cle] if x[cle] in top else autres
    h1 = "<tr><th rowspan=2 style='text-align:left'>DAS › Réseau › Zone</th>" + "".join(f"<th colspan=2>{c}</th>" for c in cats) + "<th colspan=2>Total</th></tr>"
    h2 = "<tr>" + "<th>CA M€</th><th>Volume</th>" * (len(cats) + 1) + "</tr>"
    def ligne(lib, ls, style=""):
        cell = ""
        for c in cats:
            sub = [x for x in ls if gc(x) == c]
            cell += f"<td class='r'>{sum(x['mt'] for x in sub)/1e6:.1f}</td><td class='r q'>{sum(x['q'] for x in sub):,}</td>".replace(",", " ").replace(".", ",")
        cell += f"<td class='r'><b>{sum(x['mt'] for x in ls)/1e6:.1f}</b></td><td class='r q'><b>{sum(x['q'] for x in ls):,}</b></td>".replace(",", " ").replace(".", ",")
        return f"<tr style='{style}'><td>{lib}</td>{cell}</tr>"
    rows = ""
    for dv in ["RETAIL", "REVENTE"]:
        ls = [x for x in L if x["das"] == dv]
        rows += ligne(f"⊟ <b>{dv}</b>", ls, "background:#F8FAFC")
        for r in sorted({x["res"] for x in ls}):
            rows += ligne(f"&nbsp;&nbsp;&nbsp;&nbsp;⊞ {r}", [x for x in ls if x["res"] == r])
    rows += ligne("<b>Total (Pôle PMC)</b>", L, "background:#EEF2F7;font-weight:700")
    return f"<div class='st'>{titre}</div><div class='c'><table class='mp'>{h1}{h2}{rows}</table></div>"

for l, x in zip([l for l in exp if d(l["Date D'Origi"]) and d(l["Date D'Origi"]) <= fin_m1], L):
    a = refa.get(str(l["Article"]), {})
    x.update(q=int(l["Qte"]), sf=a.get("SS_FAMILLE_EXT", "Non référencé"), marque=a.get("MARQUE_REGROUPEMENT", "Non référencé"), univers=a.get("UNIVERS", "Non référencé"))
page2 = html_page.split("<div class=w>")[0].replace("</style>", """.st{background:#1E5AA8;color:#fff;font-weight:700;font-size:16px;border-radius:8px;padding:9px 14px;margin:16px 0 8px}
.mp{width:100%;border-collapse:collapse;font-size:11.5px}.mp th{background:#13233B;color:#fff;padding:5px;font-size:11px;border:1px solid #2A3B55}
.mp td{padding:5px;border-bottom:1px solid #E2E8F0}.q{color:#475569}</style>""") + "<div class=w>" + "".join([
    matrice_produit("1. Carnet de commandes par catégorie de produits", "cat", autres="Autres catégories"),
    matrice_produit("2. Carnet de commandes par famille de produits", "fam", autres="Autres familles"),
    matrice_produit("3. Carnet de commandes par sous-famille de produits", "sf", autres="Autres sous-familles"),
    matrice_produit("4. Carnet de commandes par marque", "marque", autres="Autres marques"),
    matrice_produit("5. Carnet de commandes par univers", "univers", n=6, autres="Autres"),
]) + "<div class=ft>Lignes : Pôle PMC › DAS › Réseau › Zone (cliquer sur ⊞ pour détailler) · CA = montant du carnet (échus + M + M+1) en M€ · Volume = quantité.</div></div><div class=tag>SIMULATION – données fictives</div></body></html>"
(R / "docs" / "apercu_produit.html").write_text(page2, encoding="utf-8")
print("docs/apercu_rapport.html", len(L), "lignes en carnet")
