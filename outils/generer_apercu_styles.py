"""Aperçus des 3 styles (A clair, B sombre, C marine) sur les pages simulées -> docs/style_<X>_<page>.png"""
import re, sys
from pathlib import Path
R = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(R / "outils"))
from generer_classeur import STYLES, STYLE_COLONNES
pal = {s[0]: dict(zip(STYLE_COLONNES, s[2:])) for s in STYLES}
for nom in ["apercu_rapport", "apercu_produit"]:
    src = (R / "docs" / f"{nom}.html").read_text(encoding="utf-8")
    for st in "ABC":
        c = pal[st]
        h = src
        # zones spécifiques (bandeau, en-têtes de tableaux)
        h = re.sub(r"\.bn\{\{?background:#13233B;color:#fff", f".bn{{background:{c['bandeau']};color:{c['bandeau_texte']}", h)
        h = h.replace("background:#13233B;color:#fff", f"background:{c['entete']};color:{c['entete_texte']}")
        rep = {"#F4F7FB": c["page"], "#E2E8F0": c["bordure"], "#EEF2F7": c["total_fond"], "#EEF3FA": c["ligne_categorie"],
               "#FEF3C7": c["echus_fond"], "#1E5AA8": c["accent"], "#0F766E": c["accent2"], "#B45309": c["echu"],
               "#64748B": c["texte_doux"], "#1E293B": c["texte"], "#13233B": c["titre"], "#CBD5E1": c["bandeau_texte_doux"]}
        for a, b in rep.items():
            h = re.sub(re.escape(a), b, h, flags=re.I)
        h = re.sub(r"background:#fff\b", f"background:{c['carte']}", h, flags=re.I)
        h = h.replace("<body>", f"<body style='background:{c['page']};color:{c['texte']}'>", 1)
        (R / "docs" / f"style_{st}_{nom.split('_')[1]}.html").write_text(h, encoding="utf-8")
print("ok")
