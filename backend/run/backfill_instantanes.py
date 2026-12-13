"""
backfill_instantanes.py
------------------------
Rejoue les instantanes quotidiens MANQUANTS sur une periode donnee, en
s'appuyant sur generer_instantane_quotidien.generer() -- pas de nouvelle
logique, juste une boucle par-dessus le mecanisme de rejeu deja existant.

POURQUOI CE SCRIPT EXISTE
--------------------------
generer_instantane_quotidien.py sait deja rejouer UNE date passee
('python generer_instantane_quotidien.py 2026-07-15'). Ce script sert a
rejouer TOUTES les dates manquantes d'une periode d'un coup, par exemple
pour combler les jours d'avant la mise en place de la tache planifiee, ou
un trou du a une panne de plusieurs jours.

CE QUE CA NE FAIT PAS
-----------------------
Ca ne reconstitue PAS l'etat reel de ces journees passees -- ca interroge
la base EN DIRECT, a l'etat d'AUJOURD'HUI, pour chaque date demandee.

- Commercial / Recouvrement / Contentieux : fiable pour un mois deja clos
  (donnees repliquees, stables dans le temps).
- Portefeuille (tranches de retard, table clientx) : PAS fiable pour une
  date passee -- clientx repond toujours "aujourd'hui", quelle que soit
  la date demandee. Un instantane du 15/07 rejoue le 26/08 aura un
  Portefeuille date du 26/08, pas du 15/07. Limite du modele de donnees
  source, pas de ce script -- deja rencontree et documentee ailleurs
  dans le projet (voir data_source.py, section 8).

LANCEMENT
---------
    # Rattrape tous les jours manquants entre deux dates :
    python backend\\run\\backfill_instantanes.py --depuis 2026-06-01 --jusqua 2026-07-31

    # Rattrape tous les jours manquants depuis une date jusqu'a hier :
    python backend\\run\\backfill_instantanes.py --depuis 2026-06-01

    # Mode strict (arrete au premier probleme, pour debugger) :
    python backend\\run\\backfill_instantanes.py --depuis 2026-07-01 --jusqua 2026-07-05 --strict
"""

from __future__ import annotations

import argparse
import datetime
import sys
from pathlib import Path

# --- sys.path : meme logique que tous les scripts run/ ---
ICI = Path(__file__).resolve().parent          # backend/run/
RACINE_PROJET = ICI.parent.parent               # racine du projet
DOSSIER_FRONTEND = RACINE_PROJET / "frontend"

for _chemin in (str(DOSSIER_FRONTEND), str(RACINE_PROJET)):
    if _chemin not in sys.path:
        sys.path.insert(0, _chemin)

import generer_instantane_quotidien as giq       # noqa: E402

DOSSIER_LOGS = RACINE_PROJET / "data" / "logs"
FICHIER_LOG = DOSSIER_LOGS / "backfill_instantanes.log"


def _plage_dates(depuis: datetime.date, jusqua: datetime.date):
    """Genere chaque date de 'depuis' a 'jusqua' inclus, dans l'ordre."""
    jour = depuis
    while jour <= jusqua:
        yield jour
        jour += datetime.timedelta(days=1)


def _ecrire_log(lignes: list[str]) -> None:
    try:
        DOSSIER_LOGS.mkdir(parents=True, exist_ok=True)
        horodatage = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        with open(FICHIER_LOG, "a", encoding="utf-8") as f:
            f.write(f"\n[{horodatage}] Rattrapage instantanés\n")
            for ligne in lignes:
                f.write(f"  {ligne}\n")
    except Exception as erreur:
        print(f"  (avertissement : écriture du journal impossible : {erreur})")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(
        description="Rejoue les instantanés quotidiens manquants sur une période.")
    parser.add_argument("--depuis", required=True,
                        help="Date de début, format AAAA-MM-JJ.")
    parser.add_argument("--jusqua", default=None,
                        help="Date de fin, format AAAA-MM-JJ. Par défaut : hier.")
    parser.add_argument("--strict", action="store_true",
                        help="Arrête au premier problème (pour déboguer).")
    parser.add_argument("--forcer", action="store_true",
                        help="Régénère même les jours déjà présents "
                             "(par défaut, les jours existants sont sautés).")
    args = parser.parse_args()

    depuis = datetime.date.fromisoformat(args.depuis)
    jusqua = (datetime.date.fromisoformat(args.jusqua) if args.jusqua
              else datetime.date.today() - datetime.timedelta(days=1))

    if depuis > jusqua:
        print(f"Erreur : --depuis ({depuis}) est après --jusqua ({jusqua}).")
        sys.exit(1)

    print("=" * 60)
    print("RATTRAPAGE -- Instantanés quotidiens manquants")
    print("=" * 60)
    print(f"Période : {depuis.isoformat()} → {jusqua.isoformat()}")
    print(
        "\nRappel : chaque jour rejoué interroge la base EN DIRECT, à "
        "l'état d'aujourd'hui -- pas l'état réel du jour rejoué. Fiable "
        "pour Commercial/Recouvrement/Contentieux sur un mois clos, PAS "
        "fiable pour Portefeuille (limite clientx déjà connue).\n"
    )

    log_lignes = []
    total = 0
    generes = 0
    sautes = 0
    echecs = 0

    for jour in _plage_dates(depuis, jusqua):
        total += 1
        chemin = giq.chemin_instantane(jour)

        if chemin.exists() and not args.forcer:
            sautes += 1
            continue

        print(f"  {jour.isoformat()} … ", end="", flush=True)
        try:
            compte_rendu = giq.generer(jour, strict=args.strict)
            reussies = sum(1 for t in compte_rendu["tables"].values() if t["succes"])
            nb_total = len(compte_rendu["tables"])
            if reussies == 0:
                echecs += 1
                msg = f"{jour.isoformat()} : ÉCHEC (0/{nb_total} tables)"
                print("ÉCHEC")
            else:
                generes += 1
                msg = f"{jour.isoformat()} : {reussies}/{nb_total} tables générées"
                print(f"OK ({reussies}/{nb_total})")
            log_lignes.append(msg)
        except Exception as erreur:
            echecs += 1
            msg = f"{jour.isoformat()} : EXCEPTION - {erreur}"
            print(f"EXCEPTION : {erreur}")
            log_lignes.append(msg)
            if args.strict:
                raise

    print("-" * 60)
    print(f"Total examiné : {total} jours")
    print(f"Générés       : {generes}")
    print(f"Déjà présents (sautés) : {sautes}")
    print(f"Échecs        : {echecs}")
    print("-" * 60)

    log_lignes.insert(0,
        f"Période {depuis.isoformat()} → {jusqua.isoformat()} : "
        f"{generes} générés, {sautes} sautés, {echecs} échecs sur {total} jours.")
    _ecrire_log(log_lignes)
    print(f"\nJournal : {FICHIER_LOG}")

    sys.exit(0 if echecs == 0 else 1)
