"""3 propositions de style pour la page principale (simulation, données de démo) -> docs/style_A/B/C.png
Usage : python3 outils/generer_styles.py && node outils/capture_styles.js
"""
from __future__ import annotations
import calendar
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


d = lambda v: v.date() if isinstance(v, datetime) else v
refa = {str(a["CodeArticle"]): a for a in lire(R / "modele/demo/PMC_CA_2026.xlsx")}
DAS = {"ARTISANS ET INDUSTRIELS": "REVENTE", "CLASSIQUE": "REVENTE", "MODERNE": "REVENTE"}
LIB = {"30": "Confirmé (30)", "25": "Approuvé (25)", "24": "Prod dispo (24)", "20": "Bloqué (20)"}
L = []
for l in lire(R / "modele/demo/Export_Carnet.xlsx"):
    o = d(l["Date D'Origi"])
    if not o or o > fin_m1:
        continue
    st = str(l["Statut Expéd"]); a = refa.get(str(l["Article"]), {})
    L.append(dict(res=l["Réseau"], das=DAS.get(l["Réseau"], "RETAIL"), cde=l["N° cmd"], mt=float(l["Prix Total"]), q=int(l["Qte"]),
                  echu=o < ref, livm=o <= fin_m, court=(o - ref).days <= 3, m1=o > fin_m, ret=max(0, (ref - o).days),
                  age=(ref - d(l["date Cmd"])).days, bloq=st == "20" or bool(l["cde Bloca"]), tc=l["Cat.Client"],
                  statut=LIB.get(st, "Autres statuts"), cat=a.get("Categorie", "Non référencé")))

M = lambda v: f"{v / 1e6:,.1f}".replace(",", " ").replace(".", ",") + " M"
P = lambda v: f"{v * 100:.1f} %".replace(".", ",")


def k(ls):
    t = sum(x["mt"] for x in ls); e = sum(x["mt"] for x in ls if x["echu"])
    return dict(t=t, e=e, p=e / t if t else 0, lm=sum(x["mt"] for x in ls if x["livm"]), c=sum(x["mt"] for x in ls if x["court"]),
                m1=sum(x["mt"] for x in ls if x["m1"]), b=sum(x["mt"] for x in ls if x["bloq"]),
                r=sum(x["mt"] * x["ret"] for x in ls if x["echu"]) / e if e else 0, a=sum(x["mt"] * x["age"] for x in ls) / t if t else 0,
                n=len({x["cde"] for x in ls}), ne=len({x["cde"] for x in ls if x["echu"]}))


per = [("Pôle PMC", lambda x: True, 0), ("Distribution revente", lambda x: x["das"] == "REVENTE", 0),
       ("Classique", lambda x: x["res"] == "CLASSIQUE", 1), ("Moderne", lambda x: x["res"] == "MODERNE", 1),
       ("BtoB (Artisans & ind.)", lambda x: x["res"] == "ARTISANS ET INDUSTRIELS", 1), ("BU Retail", lambda x: x["das"] == "RETAIL", 0)]
G = k(L)


def pill(p):
    c = "ok" if p < .125 else "wa" if p < .135 else "ko"
    return f"<span class='pill {c}'>{P(p)}</span>"


def page(style: str) -> str:
    kpis = [("Carnet total", M(G["t"]), "échus + M + M+1"), ("dont M+1", M(G["m1"]), f"{G['m1'] / G['t'] * 100:.0f} % du carnet"),
            ("Livrable mois", M(G["lm"]), f"{G['lm'] / G['t'] * 100:.0f} % du carnet"), ("Livrable 3 jours", M(G["c"]), f"{G['c'] / G['t'] * 100:.0f} % du carnet"),
            ("Carnet échus", M(G["e"]), pill(G["p"])), ("Retard moyen", f"{G['r']:.0f} j", "échus, pondéré"),
            ("Commandes", f"{G['n']:,}".replace(",", " "), f"{G['ne']} échues"), ("Carnet bloqué", M(G["b"]), f"{G['b'] / G['t'] * 100:.1f} %".replace(".", ","))]
    hero = "".join(f"<div class='kpi{' alert' if i == 4 else ''}'><div class='kl'>{a}</div><div class='kv'>{v}</div><div class='ks'>{s}</div></div>" for i, (a, v, s) in enumerate(kpis))
    mx = max(k([x for x in L if f(x)])["t"] for _, f, _ in per)
    lignes = ""
    for nom, f, ind in per:
        v = k([x for x in L if f(x)])
        e, mm, m1v = v["e"], v["lm"] - v["e"], v["m1"]
        w = v["t"] / mx * 100
        bar = (f"<div class='bar' style='width:{w:.0f}%'><i class='be' style='flex:{e}'></i><i class='bm' style='flex:{mm}'></i><i class='b1' style='flex:{m1v}'></i></div>")
        lignes += (f"<tr class='{'sub' if ind else 'main'}'><td>{'› ' if ind else ''}{nom}</td><td class='r b'>{M(v['t'])}</td><td class='r'>{M(v['lm'])}</td>"
                   f"<td class='r'>{M(v['c'])}</td><td class='r e'>{M(v['e'])}</td><td class='r'>{pill(v['p'])}</td><td class='cb'>{bar}</td></tr>")
    ech = [("Échus", G["e"], "be"), ("Mois M", G["lm"] - G["e"], "bm"), ("Mois M+1", G["m1"], "b1")]
    me = max(v for _, v, _ in ech)
    colonnes = "".join(f"<div class='col'><div class='cv'>{M(v)}</div><div class='cbar {c}' style='height:{v / me * 150:.0f}px'></div><div class='cl'>{n}</div></div>" for n, v, c in ech)

    def barres(titre, ls, cle, n=6):
        g = defaultdict(lambda: [0, 0])
        for x in ls:
            g[x[cle]][0] += x["mt"]; g[x[cle]][1] += x["mt"] if x["echu"] else 0
        it = sorted(g.items(), key=lambda kv: -kv[1][0])[:n]; m = it[0][1][0]
        rows = "".join(f"<div class='hb'><span class='hl'>{a}</span><span class='ht'><i class='hbt' style='width:{t / m * 100:.0f}%'><i class='hbe' style='width:{e / t * 100:.0f}%'></i></i></span><span class='hv'>{M(t)}</span>{pill(e / t)}</div>" for a, (t, e) in it)
        return f"<div class='card'><h3>{titre}</h3>{rows}</div>"

    cla = [x for x in L if x["res"] == "CLASSIQUE"]; rev = [x for x in L if x["das"] == "REVENTE"]
    css = STYLES[style]
    return f"""<!doctype html><html lang=fr><meta charset=utf-8><style>{BASE_CSS}{css}</style><body>
<div class=hd><div class=lg><div class='logo l1'>SM</div><div><b>Société SM</b><br><span>[Nom société 1]</span></div></div>
<div class=tt><h1>Carnet de commandes – Pilotage</h1><div class=st>Pôle PMC · [Direction] · [Plateforme]</div></div>
<div class=lg><div class=maj>Mise à jour<br><b>{ref:%d/%m/%Y}</b></div><div><b>Société RB</b><br><span>[Nom société 2]</span></div><div class='logo l2'>RB</div></div></div>
<div class=wrap><div class=hero>{hero}</div>
<div class=g1><div class=card><h3>Synthèse par périmètre</h3><table class=tb><tr><th></th><th>Carnet total</th><th>Livrable mois</th><th>Livrable 3 j</th><th>Échus</th><th>% échu</th><th>Composition du carnet</th></tr>{lignes}</table>
<div class=leg><span><i class=be></i>Échus</span><span><i class=bm></i>Mois M (hors échus)</span><span><i class=b1></i>Mois M+1</span></div></div>
<div class=card><h3>Échéancier du carnet · pôle</h3><div class=cols>{colonnes}</div><div class=note>Carnet total = échus + M + M+1</div></div></div>
<div class=g2>{barres("Type de client · Classique", cla, "tc")}{barres("Statut d'expédition · Distribution revente", rev, "statut")}{barres("Top catégories · pôle", L, "cat")}</div>
<div class=ft>Échus = date d'origine dépassée · Livrable = échus + mois en cours · pastille % échu : vert &lt; 12,5 % · orange &lt; 13,5 % · rouge au-delà · SIMULATION – données fictives</div></div></body></html>"""


BASE_CSS = """*{box-sizing:border-box;margin:0;padding:0}body{width:1600px;font-family:'Segoe UI',Inter,Arial,sans-serif;background:var(--bg);color:var(--tx)}
.hd{display:flex;justify-content:space-between;align-items:center;padding:16px 28px;background:var(--hd);color:var(--hdtx);border-bottom:var(--hdb)}
.lg{display:flex;gap:14px;align-items:center;font-size:12px}.lg span{opacity:.7}.logo{width:96px;height:46px;border-radius:10px;display:flex;align-items:center;justify-content:center;font-weight:800;font-size:19px;color:#fff}
.l1{background:var(--a1)}.l2{background:var(--a2)}.tt{text-align:center}.tt h1{font-size:25px;font-weight:700;letter-spacing:-.3px}.st{font-size:12px;opacity:.7;margin-top:3px}.maj{font-size:11px;text-align:right}
.wrap{padding:20px 28px}.hero{display:grid;grid-template-columns:repeat(8,1fr);gap:12px}
.kpi{background:var(--card);border:var(--cb);border-radius:var(--rad);padding:14px 16px;box-shadow:var(--sh)}.kl{font-size:11px;text-transform:uppercase;letter-spacing:.6px;color:var(--mu);font-weight:600}
.kv{font-size:26px;font-weight:800;margin:6px 0 4px;color:var(--kv)}.ks{font-size:11px;color:var(--mu)}.kpi.alert{background:var(--alertbg)}.kpi.alert .kv{color:var(--e)}
.g1{display:grid;grid-template-columns:1080px 1fr;gap:14px;margin-top:14px}.g2{display:grid;grid-template-columns:repeat(3,1fr);gap:14px;margin-top:14px}
.card{background:var(--card);border:var(--cb);border-radius:var(--rad);padding:16px 18px;box-shadow:var(--sh)}.card h3{font-size:14px;font-weight:700;margin-bottom:12px;color:var(--h3)}
.tb{width:100%;border-collapse:collapse;font-size:13px}.tb th{font-size:10.5px;text-transform:uppercase;letter-spacing:.5px;color:var(--mu);text-align:right;padding:6px 8px;border-bottom:1px solid var(--ln)}
.tb td{padding:9px 8px;border-bottom:1px solid var(--ln)}.tb .r{text-align:right}.tb .b{font-weight:800}.tb .e{color:var(--e);font-weight:600}.main td:first-child{font-weight:700}.sub td{color:var(--mu)}.sub td:first-child{padding-left:22px}
.cb{width:260px}.bar{display:flex;height:12px;border-radius:6px;overflow:hidden}.bar i,.leg i{display:block}.be{background:var(--e)}.bm{background:var(--a1)}.b1{background:var(--a3)}
.leg{display:flex;gap:18px;font-size:11px;color:var(--mu);margin-top:10px}.leg span{display:flex;gap:6px;align-items:center}.leg i{width:10px;height:10px;border-radius:3px}
.pill{font-size:11px;font-weight:700;border-radius:20px;padding:2px 8px}.ok{background:var(--okb);color:var(--ok)}.wa{background:var(--wab);color:var(--wa)}.ko{background:var(--kob);color:var(--ko)}
.cols{display:flex;gap:22px;align-items:flex-end;height:210px;justify-content:center}.col{display:flex;flex-direction:column;align-items:center;width:90px}.cbar{width:64px;border-radius:8px 8px 0 0}
.cv{font-size:13px;font-weight:700;margin-bottom:6px}.cl{font-size:12px;color:var(--mu);margin-top:6px}.note{font-size:11px;color:var(--mu);text-align:center;margin-top:10px}
.hb{display:grid;grid-template-columns:130px 1fr 70px 62px;gap:8px;align-items:center;font-size:12px;margin:8px 0}.hl{white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.ht{background:var(--ln);height:10px;border-radius:5px;overflow:hidden}.hbt{display:block;height:100%;background:var(--a1);border-radius:5px;position:relative}.hbe{display:block;height:100%;background:var(--e);position:absolute;left:0;top:0}
.hv{text-align:right;font-weight:600}.ft{font-size:11px;color:var(--mu);margin-top:16px}"""

STYLES = {
    "A": """:root{--bg:#F7F8FA;--hd:#FFFFFF;--hdtx:#0F172A;--hdb:1px solid #E5E7EB;--card:#FFFFFF;--cb:1px solid #EEF0F3;--rad:14px;--sh:0 1px 2px rgba(16,24,40,.04);
--tx:#0F172A;--mu:#6B7280;--kv:#0F172A;--h3:#0F172A;--ln:#EEF0F3;--a1:#0EA5A4;--a2:#6366F1;--a3:#A5B4FC;--e:#F97316;--alertbg:#FFF7ED;
--okb:#DCFCE7;--ok:#15803D;--wab:#FEF3C7;--wa:#B45309;--kob:#FEE2E2;--ko:#B91C1C}""",
    "B": """:root{--bg:#0B1220;--hd:#0F172A;--hdtx:#F8FAFC;--hdb:1px solid #1E293B;--card:#111A2E;--cb:1px solid #1E293B;--rad:14px;--sh:none;
--tx:#E2E8F0;--mu:#94A3B8;--kv:#F8FAFC;--h3:#F8FAFC;--ln:#1E293B;--a1:#38BDF8;--a2:#22C55E;--a3:#818CF8;--e:#FB923C;--alertbg:#2A1A10;
--okb:#14532D;--ok:#86EFAC;--wab:#422006;--wa:#FCD34D;--kob:#450A0A;--ko:#FCA5A5}""",
    "C": """:root{--bg:#F1F5F9;--hd:#13233B;--hdtx:#FFFFFF;--hdb:none;--card:#FFFFFF;--cb:1px solid #E2E8F0;--rad:10px;--sh:0 2px 6px rgba(19,35,59,.06);
--tx:#1E293B;--mu:#64748B;--kv:#13233B;--h3:#13233B;--ln:#E2E8F0;--a1:#1E5AA8;--a2:#0F766E;--a3:#93C5FD;--e:#B45309;--alertbg:#FEF3C7;
--okb:#DCFCE7;--ok:#15803D;--wab:#FEF3C7;--wa:#B45309;--kob:#FEE2E2;--ko:#B91C1C}""",
}

for s in STYLES:
    (R / "docs" / f"style_{s}.html").write_text(page(s), encoding="utf-8")
print("docs/style_A.html, style_B.html, style_C.html")
