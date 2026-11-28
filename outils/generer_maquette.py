"""Construit docs/maquette_page.html (puis PNG via outils/capture.js) à partir de docs/stats_maquette.json."""
from __future__ import annotations

import json
from datetime import date
from pathlib import Path

RACINE = Path(__file__).resolve().parents[1]
S = json.loads((RACINE / "docs" / "stats_maquette.json").read_text(encoding="utf-8"))
VERT, ORANGE = 0.05, 0.15


def k(v: float) -> str:
    return f"{v / 1000:,.0f} k€".replace(",", " ")


def m(v: float) -> str:
    return f"{v / 1e6:,.2f} M€".replace(",", " ").replace(".", ",")


def pct(v: float) -> str:
    return f"{v * 100:.1f} %".replace(".", ",")


def couleur(p: float) -> str:
    return "#15803D" if p <= VERT else "#D97706" if p <= ORANGE else "#B91C1C"


def fond(p: float) -> str:
    return "#DCFCE7" if p <= VERT else "#FEF3C7" if p <= ORANGE else "#FEE2E2"


def tendance(cur: float, prev: float, hausse_bonne: bool) -> str:
    v = (cur - prev) / prev if prev else 0
    fl = "▲" if v > 0 else "▼" if v < 0 else "►"
    bon = (v > 0) == hausse_bonne
    c = "#15803D" if bon else "#B91C1C"
    d = date.fromisoformat(S["snapshots"][-2]["date"]).strftime("%d/%m")
    return f'<span class="tend" style="color:{c}">{fl} {v * 100:+.1f} %'.replace(".", ",") + f" vs {d}</span>"


D, P = S["dernier"], S["precedent"]


def carte(titre, valeur, sous, accent="#1F3A5F"):
    return f'<div class="kpi" style="border-top:4px solid {accent}"><div class="kt">{titre}</div><div class="kv">{valeur}</div><div class="ks">{sous}</div></div>'


def barres(titre, lignes, filtre, n=6):
    lignes = lignes[:n]
    mx = max(l[1] for l in lignes) if lignes else 1
    h = []
    for lib, tot, ech in lignes:
        w = tot / mx * 100
        we = ech / tot * 100 if tot else 0
        p = ech / tot if tot else 0
        h.append(
            f'<div class="br"><div class="bl">{lib}</div><div class="bt"><div class="bb" style="width:{w:.1f}%">'
            f'<div class="be" style="width:{we:.1f}%"></div></div><span class="bv">{k(tot)}</span></div>'
            f'<span class="chip" style="color:{couleur(p)};background:{fond(p)}">{pct(p)}</span></div>'
        )
    return f'<div class="vis"><div class="vt">{titre}<span class="flt">{filtre}</span></div>{"".join(h)}</div>'


def matrice(titre, lignes, filtre):
    rows = []
    T = sum(l[1] for l in lignes)
    E = sum(l[2] for l in lignes)
    mx = max(l[1] for l in lignes)
    for lib, tot, ech in lignes:
        p = ech / tot
        rows.append(
            f'<tr><td>▸ {lib}</td><td class="r"><div class="db" style="width:{tot / mx * 70:.0f}px"></div>{k(tot)}</td>'
            f'<td class="r">{k(ech)}</td><td class="r"><span class="chip" style="color:{couleur(p)};background:{fond(p)}">{pct(p)}</span></td></tr>'
        )
    rows.append(f'<tr class="tot"><td>Total</td><td class="r">{k(T)}</td><td class="r">{k(E)}</td><td class="r">{pct(E / T)}</td></tr>')
    return (
        f'<div class="vis"><div class="vt">{titre}<span class="flt">{filtre}</span></div>'
        '<table class="mx"><tr><th>Magasin usine ▸ famille</th><th>Carnet</th><th>Échu</th><th>% échu</th></tr>'
        + "".join(rows) + "</table></div>"
    )


def perimetre_tuile(lib, d):
    c = S["perimetres_couleurs"][lib]
    return (
        f'<div class="per" style="border-top:5px solid {c}"><div class="pn" style="color:{c}">{lib}</div>'
        f'<div class="pt">{m(d["total"])}</div><div class="pl">Carnet total</div>'
        f'<div class="pg"><div><b>{k(d["livrable_m"])}</b><span>Livrable M</span></div>'
        f'<div><b>{k(d["livrable_court"])}</b><span>Livrable 3 j</span></div>'
        f'<div><b style="color:{couleur(d["pct_echu"])}">{k(d["echu"])}</b><span>Échu</span></div></div>'
        f'<div class="pp" style="background:{fond(d["pct_echu"])};color:{couleur(d["pct_echu"])}">% échu {pct(d["pct_echu"])}</div></div>'
    )


def echeancier():
    ech = S["echeancier"]
    cols = S["perimetres_couleurs"]
    mx = max(sum(v.values()) for v in ech.values())
    h = []
    for t, v in ech.items():
        tot = sum(v.values())
        segs = "".join(f'<div style="height:{x / mx * 190:.1f}px;background:{cols[p]}"></div>' for p, x in v.items())
        lab = f'<div class="cl" style="color:#B91C1C">{t}</div>' if t == "Échu" else f'<div class="cl">{t}</div>'
        h.append(f'<div class="col"><div class="cv">{k(tot)}</div><div class="cs">{segs}</div>{lab}</div>')
    leg = "".join(f'<span><i style="background:{c}"></i>{p}</span>' for p, c in cols.items())
    return f'<div class="vis"><div class="vt">Échéancier du carnet par périmètre<span class="flt">tranche de date de livraison prévue</span></div><div class="leg">{leg}</div><div class="cols">{"".join(h)}</div></div>'


def evolution():
    sn = S["snapshots"]
    W, H, pad = 430, 200, 30
    mx = max(s["total"] for s in sn) * 1.05
    xs = [pad + i * (W - 2 * pad) / (len(sn) - 1) for i in range(len(sn))]
    def ys(key, scale):
        return [H - 20 - s[key] / scale * (H - 50) for s in sn]
    yt = ys("total", mx)
    mxe = max(s["echu"] for s in sn) * 1.25
    ye = ys("echu", mxe)
    pts = lambda xs, ys: " ".join(f"{x:.0f},{y:.0f}" for x, y in zip(xs, ys))
    lab = "".join(
        f'<text x="{x:.0f}" y="{H - 2}" text-anchor="middle">{date.fromisoformat(s["date"]).strftime("%d/%m")}</text>'
        f'<text x="{x:.0f}" y="{y - 8:.0f}" text-anchor="middle" class="vl">{m(s["total"])}</text>'
        f'<text x="{x:.0f}" y="{y2 + 16:.0f}" text-anchor="middle" class="vl" fill="#B91C1C">{k(s["echu"])}</text>'
        for x, y, y2, s in zip(xs, yt, ye, sn)
    )
    svg = (
        f'<svg viewBox="0 0 {W} {H}" width="100%" height="{H}">'
        f'<polyline points="{pts(xs, yt)}" fill="none" stroke="#1F3A5F" stroke-width="3"/>'
        f'<polyline points="{pts(xs, ye)}" fill="none" stroke="#B91C1C" stroke-width="2.5" stroke-dasharray="6 4"/>'
        + "".join(f'<circle cx="{x:.0f}" cy="{y:.0f}" r="4" fill="#1F3A5F"/>' for x, y in zip(xs, yt))
        + "".join(f'<circle cx="{x:.0f}" cy="{y:.0f}" r="3.5" fill="#B91C1C"/>' for x, y in zip(xs, ye))
        + lab + "</svg>"
    )
    leg = '<div class="leg"><span><i style="background:#1F3A5F"></i>Carnet total</span><span><i style="background:#B91C1C"></i>Carnet échu (axe secondaire)</span></div>'
    return f'<div class="vis"><div class="vt">Évolution du carnet<span class="flt">par date d\'extraction</span></div>{leg}{svg}</div>'


def vieillissement():
    v = S["vieillissement"]
    mx = max(v.values())
    tons = ["#FCA5A5", "#F87171", "#DC2626", "#991B1B"]
    h = "".join(
        f'<div class="br"><div class="bl">{t}</div><div class="bt"><div class="bb" style="width:{x / mx * 100:.1f}%;background:{c}"></div>'
        f'<span class="bv">{k(x)}</span></div><span class="chip" style="background:#F1F5F9;color:#334155">{pct(x / D["echu"])}</span></div>'
        for (t, x), c in zip(v.items(), tons)
    )
    return f'<div class="vis"><div class="vt">Vieillissement de l\'échu<span class="flt">jours de retard</span></div>{h}<div class="note">Retard moyen pondéré : <b>{RET} j</b></div></div>'


RET = f'{D["retard_moyen"]:.1f}'.replace(".", ",")
V = S["ventilations"]
html = f"""<!doctype html><html lang="fr"><head><meta charset="utf-8"><title>Maquette carnet</title><style>
*{{box-sizing:border-box;margin:0;padding:0}}
body{{width:1600px;height:1720px;background:#F1F5F9;font-family:'Segoe UI',Arial,sans-serif;color:#1E293B;padding:18px 22px}}
.hd{{display:grid;grid-template-columns:260px 1fr 260px;align-items:center;background:#1F3A5F;color:#fff;border-radius:12px;padding:14px 22px;height:118px}}
.hd .lg{{display:flex;flex-direction:column;align-items:center;gap:4px;font-size:12px;opacity:.95}}
.hd .lg div{{width:200px;height:56px;border-radius:10px;display:flex;align-items:center;justify-content:center;font-weight:700;font-size:20px;letter-spacing:1px}}
.hd .c{{text-align:center}} .hd h1{{font-size:32px;font-weight:600}} .hd .sb{{font-size:15px;opacity:.85;margin-top:4px}}
.badge{{display:inline-block;margin-top:8px;background:#fff;color:#1F3A5F;border-radius:20px;padding:3px 14px;font-size:13px;font-weight:600}}
.sec{{font-size:15px;font-weight:700;color:#1F3A5F;margin:16px 0 8px;display:flex;align-items:center;gap:10px;text-transform:uppercase;letter-spacing:.6px}}
.sec:after{{content:'';flex:1;height:2px;background:#CBD5E1}}
.kpis{{display:grid;grid-template-columns:repeat(6,1fr);gap:12px}}
.kpi{{background:#fff;border-radius:10px;padding:12px 14px;height:132px;border:1px solid #E2E8F0}}
.kt{{font-size:13px;color:#475569;font-weight:600}} .kv{{font-size:30px;font-weight:700;color:#1F3A5F;margin:8px 0 6px}} .ks{{font-size:12px;color:#64748B}}
.tend{{font-weight:700;font-size:12.5px}}
.pers{{display:grid;grid-template-columns:repeat(5,1fr);gap:12px}}
.per{{background:#fff;border-radius:10px;padding:12px 14px;border:1px solid #E2E8F0;height:212px}}
.pn{{font-weight:700;font-size:15px}} .pt{{font-size:28px;font-weight:700;color:#1E293B;margin-top:6px}} .pl{{font-size:11px;color:#64748B}}
.pg{{display:grid;grid-template-columns:repeat(3,1fr);gap:6px;margin-top:12px;border-top:1px solid #E2E8F0;padding-top:10px}}
.pg b{{display:block;font-size:15px}} .pg span{{font-size:11px;color:#64748B}}
.pp{{margin-top:12px;border-radius:6px;text-align:center;font-weight:700;font-size:13px;padding:4px}}
.g3{{display:grid;grid-template-columns:1.25fr 1fr 1fr;gap:12px}} .g2{{display:grid;grid-template-columns:1fr 1fr;gap:12px}}
.g4{{display:grid;grid-template-columns:1.3fr 1fr 1fr 1fr;gap:12px}}
.vis{{background:#fff;border-radius:10px;border:1px solid #E2E8F0;padding:12px 14px}}
.vt{{font-weight:700;font-size:14px;color:#1F3A5F;margin-bottom:10px;display:flex;justify-content:space-between;align-items:baseline;gap:8px}}
.flt{{font-weight:600;font-size:11px;color:#fff;background:#64748B;border-radius:10px;padding:2px 9px;white-space:nowrap}}
.br{{display:grid;grid-template-columns:110px 1fr 58px;align-items:center;gap:8px;margin:7px 0;font-size:12px}}
.bl{{white-space:nowrap;overflow:hidden;text-overflow:ellipsis;color:#334155}}
.bt{{display:flex;align-items:center;gap:6px}} .bb{{height:16px;background:#93B4D8;border-radius:3px;position:relative;overflow:hidden;min-width:4px}}
.be{{position:absolute;left:0;top:0;bottom:0;background:#DC2626}} .bv{{font-size:11.5px;font-weight:600;white-space:nowrap}}
.chip{{font-size:11px;font-weight:700;border-radius:5px;padding:2px 5px;text-align:center}}
.mx{{width:100%;border-collapse:collapse;font-size:12px}} .mx th{{background:#1F3A5F;color:#fff;padding:6px;text-align:right;font-weight:600}} .mx th:first-child{{text-align:left}}
.mx td{{padding:6px;border-bottom:1px solid #E2E8F0}} .mx .r{{text-align:right}} .mx .tot td{{background:#E0E7FF;font-weight:700;color:#1F3A5F}}
.db{{display:inline-block;height:10px;background:#BFD3EA;margin-right:6px;border-radius:2px;vertical-align:middle}}
.leg{{display:flex;gap:12px;font-size:11px;color:#475569;margin-bottom:6px;flex-wrap:wrap}} .leg i{{display:inline-block;width:10px;height:10px;border-radius:2px;margin-right:4px;vertical-align:middle}}
.cols{{display:flex;gap:10px;align-items:flex-end;height:232px}} .col{{flex:1;display:flex;flex-direction:column;align-items:center;justify-content:flex-end;height:100%}}
.cs{{width:100%;display:flex;flex-direction:column-reverse;border-radius:3px;overflow:hidden}} .cv{{font-size:11px;font-weight:600;margin-bottom:3px}} .cl{{font-size:12px;font-weight:600;margin-top:4px}}
svg text{{font-size:11px;fill:#475569}} svg .vl{{font-size:10.5px;font-weight:700;fill:#1F3A5F}}
.note{{margin-top:10px;font-size:12px;color:#475569;border-top:1px solid #E2E8F0;padding-top:8px}}
.ft{{margin-top:14px;font-size:11.5px;color:#64748B;text-align:center;border-top:1px solid #CBD5E1;padding-top:8px}}
.lgd{{font-size:11.5px;color:#475569;display:flex;gap:16px;justify-content:flex-end;margin-top:-4px;margin-bottom:6px}}
.lgd i{{display:inline-block;width:11px;height:11px;border-radius:2px;margin-right:4px;vertical-align:middle}}
</style></head><body>
<div class="hd">
 <div class="lg"><div style="background:#fff;color:#1F3A5F">SOCIÉTÉ A</div>Société A</div>
 <div class="c"><h1>Suivi du carnet de commandes</h1><div class="sb">Pôle Industrie &nbsp;·&nbsp; Direction Commerciale &amp; Supply &nbsp;·&nbsp; Plateforme Nord</div>
 <div class="badge">Carnet au {S["date"]} &nbsp;·&nbsp; {S["nb_lignes"]:,} lignes ouvertes</div></div>
 <div class="lg"><div style="background:#0F766E;color:#fff">SOCIÉTÉ B</div>Société B</div>
</div>
<div class="sec">Vue pôle</div>
<div class="kpis">
 {carte("Carnet total pôle", m(D["total"]), tendance(D["total"], P["total"], True))}
 {carte("Carnet livrable M", m(D["livrable_m"]), f'{pct(D["livrable_m"] / D["total"])} du carnet · échu + mois en cours', "#2563EB")}
 {carte("Livrable à 3 jours", m(D["livrable_court"]), f'{pct(D["livrable_court"] / D["total"])} du carnet · échu + J+3', "#0F766E")}
 {carte("Carnet échu", m(D["echu"]), tendance(D["echu"], P["echu"], False), "#B91C1C")}
 {carte("% échu", f'<span style="color:{couleur(D["pct_echu"])}">{pct(D["pct_echu"])}</span>', "Seuils : vert ≤ 5 % · orange ≤ 15 %", couleur(D["pct_echu"]))}
 {carte("Retard moyen pondéré", f'{D["retard_moyen"]:.1f} j'.replace(".", ","), f'{D["nb_cde"]:,} commandes en carnet'.replace(",", " "), "#64748B")}
</div>
<div class="sec">Carnet par périmètre</div>
<div class="pers">{"".join(perimetre_tuile(l, d) for l, d in S["perimetres"].items())}</div>
<div class="sec">Tendances et échéancier</div>
<div class="g3">{echeancier()}{evolution()}{vieillissement()}</div>
<div class="sec">DAS 1</div>
<div class="lgd"><span><i style="background:#93B4D8"></i>Non échu</span><span><i style="background:#DC2626"></i>Échu</span><span>Pastille = % échu (vert ≤ 5 % · orange ≤ 15 % · rouge &gt; 15 %)</span></div>
<div class="g4">{matrice("Carnet par magasin usine / famille", V["magasin_das1"], "DAS1")}{barres("Par catégorie", V["categorie_das1"], "DAS1")}{barres("Par zone", V["zone_das1"], "DAS1")}{barres("Par statut d'expédition", V["statut_das1"], "DAS1")}</div>
<div class="sec">DAS 2 &amp; revente</div>
<div class="g2">{barres("Carnet par réseau", V["reseau_das2"], "DAS2")}{barres("Carnet par société", V["societe_revente"], "Revente")}</div>
<div class="sec">Réseaux</div>
<div class="g4">{matrice("Carnet par magasin usine / famille", V["magasin_r1"], "RESEAU1")}{barres("Par type de client", V["type_client_r1"], "RESEAU1")}{barres("Par catégorie", V["categorie_r2"], "RESEAU2")}{barres("Par catégorie", V["categorie_r3"], "RESEAU3")}</div>
<div class="ft">Source : export ERP du {S["date"]} &nbsp;·&nbsp; Carnet en cours uniquement (aucune ligne facturée) &nbsp;·&nbsp; Montants HT en euros &nbsp;·&nbsp; Échu = date de livraison prévue dépassée &nbsp;·&nbsp; Données de démonstration fictives</div>
</body></html>"""
html = html.replace(f'{S["nb_lignes"]:,}', f'{S["nb_lignes"]:,}'.replace(",", " "))
(RACINE / "docs" / "maquette_page.html").write_text(html, encoding="utf-8")
print("docs/maquette_page.html")
