"""
import_mef.py
--------------
Execute la chaine complete 1-1 a 1-5 : import des nouvelles MEF depuis
Oracle, puis completion des colonnes. ECRITURE, uniquement si
MODE_TEST=false dans le .env -- meme securite que maj_cr.py,
derogations.py et ajout_approbation.py.

Contrairement a ajout_approbation.py, ce script ne demande PAS de mois :
la chaine MEF est incrementale, elle reprend automatiquement la ou elle
s'est arretee (voir get_max_date_mef dans mef_logic.py).

Lancement, depuis la racine du projet :
    python -m backend.run.import_mef
"""

from backend.config import get_mode_test
from backend.logic.mef_logic import (
    appliquer_import_mef,
    get_apercu_mef_a_ajouter,
    get_max_date_mef,
)


if __name__ == "__main__":
    mode_test = get_mode_test()

    # On affiche d'abord le point de reprise : c'est LE parametre qui
    # determine tout le reste. Si cette date semble anormale (trop
    # ancienne, ou dans le futur), il vaut mieux s'arreter et verifier
    # avant de lancer l'import.
    max_date = get_max_date_mef()
    print("Point de reprise (derniere Maj_Date) :", max_date)
    print()

    apercu = get_apercu_mef_a_ajouter()
    print("Lignes qui seraient ajoutees :", len(apercu))
    print(apercu.head(20))
    print()

    if mode_test:
        print("MODE TEST ACTIVE - aucune ecriture effectuee.")
        print("Pour executer reellement, mettre MODE_TEST=false dans le .env.")
    else:
        print("Import en cours (1-1 a 1-5, une seule transaction)...")
        compteurs, erreur = appliquer_import_mef()

        if erreur:
            print("ERREUR - TOUTE la chaine a ete annulee (rollback).")
            print("La base est exactement dans l'etat d'avant le lancement.")
            print("Detail :", erreur)
        else:
            print("Import termine. Detail par etape :")
            # .items() parcourt un dictionnaire en donnant la cle ET la
            # valeur a chaque tour de boucle.
            for etape, nb in compteurs.items():
                print("   ", etape, ":", nb, "lignes")
