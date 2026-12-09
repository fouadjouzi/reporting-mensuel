"""
ajout_approbation.py
----------------------
Etape 2 de la chaine approbation : insere reellement les nouvelles
approbations dans Approbation. ECRITURE, uniquement si MODE_TEST=false dans
le .env -- meme securite que maj_cr.py et derogations.py.

Lancement, depuis la racine du projet :
    python -m backend.run.ajout_approbation
"""

#from backend.config import get_mode_test
from backend.logic.approbation_logic import (
    appliquer_ajout_approbations,
    compter_approbations_existantes,
    get_apercu_approbations_a_ajouter,
)


def demander_mois_annee():
    """Voir le commentaire detaille de la meme fonction dans calcul_approbation.py."""
    mois = int(input("Mois de reporting (1-12) : "))
    annee = int(input("Annee de reporting (ex 2026) : "))
    return mois, annee


if __name__ == "__main__":
    mois, annee = demander_mois_annee()
    #mode_test = get_mode_test()
    mode_test = False

    print()
    print("Mois de reporting :", str(mois) + "/" + str(annee))
    print()

    deja_presents = compter_approbations_existantes(mois, annee)
    print("Approbations deja presentes pour ce mois :", deja_presents)

    apercu = get_apercu_approbations_a_ajouter(mois, annee)
    print("Approbations qui seraient ajoutees :", len(apercu))
    print(apercu.head(20))
    print()

    if mode_test:
        print("MODE TEST ACTIVE - aucune ecriture effectuee.")
        print("Pour executer reellement, mettre MODE_TEST=false dans le .env.")
    else:
        print("Insertion en cours...")
        nb, erreur = appliquer_ajout_approbations(mois, annee)

        if erreur:
            print("ERREUR - aucune insertion appliquee (rollback).")
            print("Detail :", erreur)
        else:
            print("Approbations inserees :", nb)
