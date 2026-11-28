"""Aperçu de la page « Analyse des ventilations » (simulation) -> docs/apercu_analyse.png"""
import html, importlib.util
from collections import defaultdict
from pathlib import Path
R = Path(__file__).resolve().parents[1]
spec = importlib.util.spec_from_file_location("ap", R / "outils/generer_apercu.py"); ap = importlib.util.module_from_spec(spec); spec.loader.exec_module(ap)
L, SEG = ap.L, ap.SEGMENTS
def base(sg):
    return [x for x in L if (sg[2] == "DAS" and x["das"] == sg[3]) or (sg[2] == "Réseau" and x["res"] == sg[3]) or sg[2] == "Pôle"]
def fond(p):
    return ("#0F766E", "#fff") if p >= .10 else ("#5EC4B6", "#13233B") if p >= .05 else ("#BFE8E2", "#13233B") if p >= .02 else ("#F3FAF9", "#13233B")
def matrice(titre, cle):
    vals = sorted({x[cle] for x in L})
    tot = {sg[1]: sum(x["mt"] for x in base(sg)) for sg in SEG}
    part = {sg[1]: defaultdict(float) for sg in SEG}
    for sg in SEG:
        for x in base(sg): part[sg[1]][x[cle]] += x["mt"]
    h = "<tr><th style='text-align:left'>" + titre.split(" (")[0].split("par ")[-1].capitalize() + "</th>" + "".join(f"<th>{sg[1]}</th>" for sg in SEG) + "</tr>"
    rows = ""
    for v in vals:
        cells = ""
        for sg in SEG:
            p = part[sg[1]][v] / tot[sg[1]] if tot[sg[1]] else 0
            if p == 0: cells += "<td></td>"; continue
            b, c = fond(p); cells += f"<td style='background:{b};color:{c}'>{p*100:.1f} %</td>".replace(".", ",")
        rows += f"<tr><td class=l>{html.escape(str(v))}</td>{cells}</tr>"
    return f"<div class=c><h2>{titre}</h2><p>Part du CA carnet de chaque valeur dans le périmètre (colonne = 100 %)</p><table>{h}{rows}</table></div>"
page = f"""<!doctype html><html lang=fr><meta charset=utf-8><style>*{{box-sizing:border-box;margin:0;padding:0}}body{{width:1600px;background:#F4F7FB;font-family:'Segoe UI',Inter,Arial,sans-serif;color:#1E293B}}
.hd{{background:#13233B;color:#fff;padding:14px 24px}}.hd h1{{font-size:22px}}.hd p{{font-size:12px;color:#CBD5E1;margin-top:4px}}.w{{padding:14px 24px}}
.lg{{background:#fff;border:1px solid #E2E8F0;border-radius:8px;padding:7px 12px;font-size:12px;font-weight:600;color:#13233B;margin-bottom:12px}}
.c{{background:#fff;border:1px solid #E2E8F0;border-radius:12px;padding:12px 14px;margin-bottom:14px}}.c h2{{font-size:14px;color:#13233B}}.c p{{font-size:11px;color:#64748B;margin:2px 0 8px}}
table{{width:100%;border-collapse:collapse;font-size:12px}}th{{background:#13233B;color:#fff;padding:6px;font-size:11.5px}}td{{padding:4px 8px;text-align:right;border-bottom:1px solid #E2E8F0;border-right:2px solid #fff}}td.l{{text-align:left;width:260px}}
.tag{{color:#B91C1C;font-size:11px}}</style><body><div class=hd><h1>Analyse des ventilations produit par périmètre</h1><p>Repérez les valeurs qui pèsent dans chaque périmètre, puis reportez-les dans la feuille Lignes_Produit · <span class=tag>SIMULATION – données fictives</span></p></div>
<div class=w><div class=lg>Couleur : vert foncé ≥ 10 % du CA du périmètre · vert moyen ≥ 5 % · vert clair ≥ 2 % · pâle &lt; 2 %</div>
{matrice("Part du CA par catégorie (colonne Categorie)", "cat")}{matrice("Part du CA par famille (colonne FAMILLE_EXT)", "fam")}{matrice("Part du CA par sous-famille (colonne SS_FAMILLE_EXT)", "sf")}</div></body></html>"""
(R / "docs/apercu_analyse.html").write_text(page, encoding="utf-8")
