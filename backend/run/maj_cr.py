"""
maj_cr.py
---------
Etape 2 du processus CR : sauvegarde de Client puis mise a jour des
categories de risque.

ATTENTION : ce script peut ECRIRE dans la base Gestion restauree (pas la
prod) -- mais seulement si MODE_TEST=false dans le fichier .env. Par
defaut, MODE_TEST vaut true : le script se contente d'afficher ce qu'il
FERAIT, sans toucher a la base. C'est volontaire : on ne veut pas qu'un
lancement accidentel modifie des donnees. Pour un usage en tache
planifiee reelle, MODE_TEST doit etre mis a false consciemment dans le
.env utilise par la tache -- ce script ne le fait jamais lui-meme.

Comme calcul_cr.py, ce fichier ne contient aucune regle SQL : tout est dans
cr_logic.appliquer_cr(). Il ne fait qu'orchestrer l'appel et afficher.

DESTINE A TOURNER EN TACHE PLANIFIEE (26/08/2026) -- memes deux ajouts que
calcul_cr.py :
  1. Journal sur disque (data/logs/maj_cr.log), en plus de la console --
     essentiel ici en particulier : c'est ce fichier qui, en mode reel,
     ECRIT en base. Savoir combien de clients ont ete modifies (ou
     pourquoi ca a echoue) ne doit jamais dependre de quelqu'un qui aurait
     regarde la console au bon moment.
  2. Panne de connexion rattrapee proprement plutot qu'une trace d'erreur
     brute.

Lancement, depuis la racine du projet :
    python -m backend.run.maj_cr
"""

import datetime
from pathlib import Path

from backend.config import RACINE, get_bases, get_mode_test
from backend.logic.cr_logic import appliquer_cr, get_impacts_a_appliquer

DOSSIER_LOGS = RACINE / "data" / "logs"
FICHIER_LOG = DOSSIER_LOGS / "maj_cr.log"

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
        print(f"(avertissement : écriture du journal impossible : {erreur})")


if __name__ == "__main__":
    try:
        bases = get_bases()
        mode_test = get_mode_test()

        journal(f"Bases utilisées : {bases['gestion']} et {bases['entrepot_cr']}")
        journal(f"Journal des CR  : {bases['journal']}")
        journal()

        # On affiche TOUJOURS l'apercu, que ce soit en mode test ou en
        # mode reel -- securite supplementaire : meme en mode reel, on
        # voit ce qui va se passer AVANT que ca se passe.
        impacts = get_impacts_a_appliquer()
        journal(f"Clients dont la catégorie va changer : {len(impacts)}")
        journal()

        if mode_test:
            journal("MODE TEST ACTIVÉ - aucune écriture effectuée.")
            journal("Pour exécuter réellement, mettre MODE_TEST=false dans le .env.")
        else:
            journal("Mise à jour en cours...")
            nb, erreur = appliquer_cr()

            if erreur:
                journal("ERREUR - aucune modification appliquée (rollback).")
                journal(f"Détail : {erreur}")
            else:
                journal(f"Clients mis à jour : {nb}")
                journal("Sauvegarde et journal des changements à jour.")

    except Exception as erreur:
        journal(f"ÉCHEC : {erreur}")
        journal("(base injoignable, ou autre problème -- voir le détail ci-dessus)")

    _ecrire_log()
