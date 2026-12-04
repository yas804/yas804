"""Génère l'agent Claude Code et le zip à importer à partir de agents/coworker-m/SKILL.md."""
import pathlib, shutil

RACINE = pathlib.Path(__file__).resolve().parent.parent
SRC = RACINE / "agents" / "coworker-m"
texte = (SRC / "SKILL.md").read_text(encoding="utf-8")
corps = texte.split("---", 2)[2].lstrip()
entete = (
    "---\nname: coworker-m\n"
    "description: Coworker M, assistant data analyst du superviseur de la plateforme téléphonique Richbond "
    "(scorecards, objectifs, KPI téléphonie, tableaux de bord, reporting, carnet de commandes par réseau et zone, "
    "absences, congés, pauses, permanence, fiches d'évaluation, audit qualité). Utiliser proactivement.\n"
    "tools: Read, Write, Edit, Bash, Glob, Grep\n---\n\n"
)
cible = RACINE / ".claude" / "agents" / "coworker-m.md"
cible.parent.mkdir(parents=True, exist_ok=True)
cible.write_text(entete + corps + "\nModèles : agents/coworker-m/modeles/\n", encoding="utf-8")
zip_ = RACINE / "agents" / "coworker-m.zip"
zip_.unlink(missing_ok=True)
shutil.make_archive(str(zip_.with_suffix("")), "zip", RACINE / "agents", "coworker-m")
print("OK :", cible.relative_to(RACINE), "et", zip_.relative_to(RACINE))
