"""
calcul_cr.py
------------
Etape 1 du processus CR : calcul des Categories de Risque -- LECTURE SEULE.

Ce fichier est volontairement tres court : il ne contient AUCUNE logique
metier (pas de SQL, pas de regle de calcul). Il se contente d'appeler des
fonctions de cr_logic.py et d'AFFICHER le resultat. C'est la separation
dont on parlait dans cr_logic.py : le calcul vit a un seul endroit, ce
fichier ne fait que le declencher et le montrer.

DESTINE A TOURNER EN TACHE PLANIFIEE (26/08/2026) -- deux consequences
directes sur cette version, absentes de la toute premiere :
  1. Chaque execution ecrit un JOURNAL SUR DISQUE (data/logs/calcul_cr.log),
     en plus de l'affichage console -- une tache planifiee n'a personne
     devant l'ecran, un simple print() se perd purement et simplement.
     C'est particulierement important pour l'alerte "retards negatifs" :
     un signal metier a ne jamais perdre silencieusement.
  2. Une panne de connexion (SQL Server injoignable ce jour-la) est desormais
     rattrapee proprement : un message clair dans le journal, plutot
     qu'une trace d'erreur brute et une tache qui echoue sans laisser de
     trace exploitable.

Pour le lancer, depuis la racine du projet :
    python -m backend.run.calcul_cr
"""

import datetime
from pathlib import Path

from backend.config import RACINE
from backend.logic.cr_logic import (
    calculer_cr,
    compter_retards_negatifs,
    get_impacts_a_appliquer,
)

DOSSIER_LOGS = RACINE / "data" / "logs"
FICHIER_LOG = DOSSIER_LOGS / "calcul_cr.log"

_lignes_journal: list[str] = []


def journal(message: str = "") -> None:
    """Affiche ET memorise une ligne, pour l'ecrire dans le fichier a la fin."""
    print(message)
    _lignes_journal.append(message)


def _ecrire_log() -> None:
    try:
        DOSSIER_LOGS.mkdir(parents=True, exist_ok=True)
        horodatage = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        with open(FICHIER_LOG, "a", encoding="utf-8") as f:
            f.write(f"\n[{horodatage}]\n")
            for ligne in _lignes_journal:
                f.write(f"  {ligne}\n")
    except Exception as erreur:
        # Un journal qui ne s'ecrit pas ne doit jamais faire echouer le
        # calcul lui-meme -- juste le signaler sur la sortie standard.
        print(f"(avertissement : écriture du journal impossible : {erreur})")


if __name__ == "__main__":
    try:
        df = calculer_cr()

        journal(f"Nombre de lignes : {len(df)}")
        journal()
        journal("Répartition par catégorie calculée :")
        journal(str(df["Cat_Risq"].value_counts(dropna=False).sort_index()))
        journal()

        impacts = get_impacts_a_appliquer()
        journal(f"Clients qui changeraient de catégorie : {len(impacts)}")
        journal()

        negatifs = compter_retards_negatifs()
        if negatifs:
            journal(f"ATTENTION : {negatifs} client(s) ont un retard NÉGATIF.")
            journal("Ces clients ne sont couverts par aucun WHEN du CASE : ils ne "
                    "seront jamais mis à jour, et rien ne le signale au moment de "
                    "la mise à jour.")
            journal("À arbitrer avec le métier avant d'aller plus loin.")
        else:
            journal("Aucun retard négatif en base : la règle couvre bien tous les cas.")

    except Exception as erreur:
        journal(f"ÉCHEC : {erreur}")
        journal("(base injoignable, ou autre problème -- voir le détail ci-dessus)")

    _ecrire_log()
