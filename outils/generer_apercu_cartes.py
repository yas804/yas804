"""Page produit entièrement en cartes, style clair moderne (simulation) -> docs/apercu_produit_cartes.png"""
from __future__ import annotations
import html, importlib.util
from pathlib import Path
R = Path(__file__).resolve().parents[1]
spec = importlib.util.spec_from_file_location("ap", R / "outils/generer_apercu.py"); ap = importlib.util.module_from_spec(spec); spec.loader.exec_module(ap)
L, LP, champ, niveau, alias = ap.L, ap.LIGNES_PRODUIT, ap.champ, ap.niveau, ap.alias
fr = lambda v, n=0: f"{v:,.{n}f}".replace(",", " ").replace(".", ",")

def trio(ls):
    return sum(x["mt"] for x in ls), sum(x["q"] for x in ls), sum(x["q"] for x in ls if x["echu"])

def groupes(lignes):
    g = []
    for lib, cs in lignes:
        if niveau[cs] == 1 or not g: g.append([(lib, cs)])
        else: g[-1].append((lib, cs))
    return g

def tuile(grp, base):
    (lib, cs), enfants = grp[0], grp[1:]
    sel = lambda l, c: [x for x in base if str(x[champ[c]]).upper() == l.upper()]
    ca, q, qe = trio(sel(lib, cs))
    if not q: return ""
    w = qe / q * 100
    rows = "".join(f"<div class='ch n{niveau[c]}'><span>{'› ' if niveau[c] == 2 else '· '}{html.escape(l)}</span><b>{fr(trio(sel(l, c))[0]/1e6, 2)}</b><b>{fr(trio(sel(l, c))[1])}</b><b class=o>{fr(trio(sel(l, c))[2])}</b></div>"
                   for l, c in enfants if trio(sel(l, c))[1])
    tete = "<div class='ch hd'><span></span><b>CA M€</b><b>Qté</b><b>Échue</b></div>" if rows else ""
    return f"""<div class=t><div class=tn>{html.escape(lib)}</div><div class=k><div><span>CA carnet</span><b>{fr(ca/1e6, 2)} M</b></div><div><span>Qté</span><b>{fr(q)}</b></div><div><span>Qté échue</span><b class=o>{fr(qe)}</b></div></div>
<div class=bar><i style='width:{100-w:.0f}%'></i><i class=e style='width:{w:.0f}%'></i></div>{tete}{rows}</div>"""

def section(titre, base, lignes, couleur):
    ca, q, qe = trio(base)
    tuiles = "".join(tuile(g, base) for g in groupes(lignes))
    return f"""<div class=sec><div class=sh style='border-color:{couleur}'><h2>{titre}</h2><div class=sk><span>CA carnet <b>{fr(ca/1e6, 1)} M</b></span><span>Qté <b>{fr(q)}</b></span><span>Qté échue <b class=o>{fr(qe)}</b></span></div></div><div class=g>{tuiles}</div></div>"""

out = ""
for per, lignes in LP:
    sg = alias[per]
    base = [x for x in L if (sg[2] == "DAS" and x["das"] == sg[3]) or (sg[2] == "Réseau" and x["res"] == sg[3]) or sg[2] == "Pôle"]
    out += section(sg[1], base, lignes, "#0EA5A4" if per == "PMC" else "#6366F1")
cla = [x for x in L if x["res"] == "CLASSIQUE"]
for z in sorted({x["zone"] for x in cla}):
    out += section(f"Classique · {z}", [x for x in cla if x["zone"] == z], dict(LP)["CLASSIQUE"], "#F97316")

page = f"""<!doctype html><html lang=fr><meta charset=utf-8><style>
*{{box-sizing:border-box;margin:0;padding:0}}body{{width:1600px;background:#F7F8FA;font-family:'Segoe UI',Inter,Arial,sans-serif;color:#0F172A}}
.hd0{{background:#fff;border-bottom:1px solid #E5E7EB;padding:18px 28px;display:flex;justify-content:space-between;align-items:center}}.hd0 h1{{font-size:24px}}.hd0 span{{color:#6B7280;font-size:12px}}
.w{{padding:18px 28px}}.sec{{margin-bottom:22px}}.sh{{display:flex;justify-content:space-between;align-items:center;border-left:5px solid;padding:4px 12px;margin-bottom:10px}}
.sh h2{{font-size:18px}}.sk{{display:flex;gap:22px;font-size:12px;color:#6B7280}}.sk b{{font-size:17px;color:#0F172A;margin-left:4px}}
.g{{display:grid;grid-template-columns:repeat(auto-fill,minmax(250px,1fr));gap:10px;align-items:start}}.t{{background:#fff;border:1px solid #EEF0F3;border-radius:14px;padding:12px 14px;box-shadow:0 1px 2px rgba(16,24,40,.04)}}
.tn{{font-size:12px;font-weight:800;letter-spacing:.5px;color:#0F172A;text-transform:uppercase}}.k{{display:grid;grid-template-columns:1.2fr 1fr 1fr;margin:8px 0 6px}}
.k span{{display:block;font-size:10px;color:#6B7280;text-transform:uppercase}}.k b{{font-size:16px}}.o{{color:#F97316!important}}
.bar{{display:flex;height:6px;border-radius:3px;overflow:hidden;background:#EEF0F3;margin-bottom:8px}}.bar i{{display:block;background:#0EA5A4}}.bar i.e{{background:#F97316}}
.ch{{display:grid;grid-template-columns:1fr 40px 42px 40px;font-size:10.5px;padding:3px 0;border-top:1px solid #F3F4F6}}.ch b{{text-align:right;font-weight:600}}
.ch.hd b{{font-size:9.5px;color:#9CA3AF;text-transform:uppercase}}.n2 span{{color:#0EA5A4}}.n3 span{{color:#6B7280;padding-left:12px}}
.ft{{font-size:11px;color:#6B7280}}</style><body>
<div class=hd0><div><h1>Carnet par produit</h1><span>CA carnet (échus + M + M+1) · quantité · quantité échue · barre : part échue de la quantité</span></div><span>SIMULATION – données fictives</span></div>
<div class=w>{out}<div class=ft>Tuiles = catégories (familles et sous-familles dedans) · lignes = feuille Lignes_Produit</div></div></body></html>"""
(R / "docs/apercu_produit_cartes.html").write_text(page, encoding="utf-8")
