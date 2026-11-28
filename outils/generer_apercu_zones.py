"""Variante « cartes par zone » pour Classique (simulation, données de démo) -> docs/apercu_classique_zones.png"""
from __future__ import annotations
import html, sys
from pathlib import Path
R = Path(__file__).resolve().parents[1]
sys.argv = ["x"]
import importlib.util
spec = importlib.util.spec_from_file_location("ap", R / "outils/generer_apercu.py"); ap = importlib.util.module_from_spec(spec); spec.loader.exec_module(ap)
L, LIGNES, champ, niveau = ap.L, dict(ap.LIGNES_PRODUIT)["CLASSIQUE"], ap.champ, ap.niveau
base = [x for x in L if x["res"] == "CLASSIQUE"]
zones = sorted({x["zone"] for x in base})
fr = lambda v, n=0: f"{v:,.{n}f}".replace(",", " ").replace(".", ",")

def carte(titre, ls, principal=False):
    ca = sum(x["mt"] for x in ls); q = sum(x["q"] for x in ls); qe = sum(x["q"] for x in ls if x["echu"])
    lignes = ""
    for lib, cs in LIGNES:
        sub = [x for x in ls if str(x[champ[cs]]).upper() == lib.upper()]
        if not sub: continue
        n = niveau[cs]
        pre = {1: "", 2: "› ", 3: "· "}[n]
        cl = {1: "n1", 2: "n2", 3: "n3"}[n]
        lignes += (f"<tr class={cl}><td>{pre}{html.escape(lib)}</td><td class=r>{fr(sum(x['mt'] for x in sub)/1e6, 2)}</td>"
                   f"<td class=r>{fr(sum(x['q'] for x in sub))}</td><td class='r o'>{fr(sum(x['q'] for x in sub if x['echu']))}</td></tr>")
    return f"""<div class='zc{' tot' if principal else ''}'><div class=zh>{titre}</div>
<div class=k3><div><span>CA carnet</span><b>{fr(ca/1e6, 1)} M</b></div><div><span>Qté carnet</span><b>{fr(q)}</b></div><div><span>Qté échue</span><b class=o>{fr(qe)}</b></div></div>
<table class=zt><tr><th></th><th>CA M€</th><th>Qté</th><th>Qté échue</th></tr>{lignes}</table></div>"""

cartes = carte("Classique · toutes zones", base, True) + "".join(carte(z, [x for x in base if x["zone"] == z]) for z in zones)
page = f"""<!doctype html><html lang=fr><meta charset=utf-8><style>
*{{box-sizing:border-box;margin:0;padding:0}}body{{width:1600px;background:#F4F7FB;font-family:'Segoe UI',Inter,Arial,sans-serif;color:#1E293B;padding:22px 24px}}
.st{{background:#1E5AA8;color:#fff;font-weight:700;font-size:16px;border-radius:8px;padding:10px 14px;margin-bottom:12px}}
.g{{display:grid;grid-template-columns:repeat(3,1fr);gap:14px}}.zc{{background:#fff;border:1px solid #E2E8F0;border-radius:12px;overflow:hidden}}
.zh{{background:#13233B;color:#fff;font-weight:700;font-size:14px;padding:8px 14px}}.tot .zh{{background:#0F766E}}
.k3{{display:grid;grid-template-columns:repeat(3,1fr);border-bottom:1px solid #E2E8F0}}.k3 div{{padding:10px 14px}}.k3 span{{display:block;font-size:10.5px;color:#64748B;text-transform:uppercase;letter-spacing:.4px}}
.k3 b{{font-size:22px;color:#13233B}}.o{{color:#B45309!important}}
.zt{{width:100%;border-collapse:collapse;font-size:11.5px}}.zt th{{font-size:10px;color:#64748B;text-align:right;padding:5px 10px;border-bottom:1px solid #E2E8F0}}
.zt td{{padding:4px 10px;border-bottom:1px solid #F1F5F9}}.r{{text-align:right}}.n1{{background:#EEF3FA;font-weight:700;color:#13233B}}.n2 td:first-child{{color:#1E5AA8;padding-left:20px}}.n3 td:first-child{{color:#64748B;padding-left:32px}}
.ft{{font-size:11px;color:#64748B;margin-top:12px}}</style><body>
<div class=st>Classique · carnet par zone (CA M€ · qté carnet · qté échue)</div><div class=g>{cartes}</div>
<div class=ft>Une carte par zone du réseau Classique · lignes produit = feuille Lignes_Produit (CLASSIQUE) · SIMULATION – données fictives</div></body></html>"""
(R / "docs/apercu_classique_zones.html").write_text(page, encoding="utf-8")
