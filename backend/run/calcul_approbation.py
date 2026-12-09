"""
calcul_approbation.py
----------------------
Etape 1 de la chaine approbation : montre les contrats signes du mois et
l'apercu de ce qui serait ajoute a Approbation. LECTURE SEULE, aucune
ecriture.

Ce script demande le mois et l'annee a l'utilisateur au lancement, via la
fonction Python input(). C'est different des scripts de la chaine CR, ou
le mois n'intervenait pas -- ici, chaque execution correspond a un mois de
reporting different, donc plutot que de modifier le code a chaque fois
(au lieu de la date en dur dans Access), on le demande a
chaque lancement.

Lancement, depuis la racine du projet :
    python -m backend.run.calcul_approbation
"""

from backend.logic.approbation_logic import (
    calculer_contrats_signes,
    get_apercu_approbations_a_ajouter,
)


def demander_mois_annee():
    """
    Demande le mois et l'annee de reporting a l'utilisateur, au clavier, et
    les renvoie sous forme de deux entiers.

    input("...") affiche le texte entre parentheses a l'ecran et attend que
    l'utilisateur tape quelque chose puis appuie sur Entree. Ce que
    l'utilisateur tape est renvoye sous forme de TEXTE (type str), meme
    s'il tape des chiffres -- d'ou le int(...) autour, pour convertir ce
    texte en un vrai nombre entier utilisable dans nos calculs de date.

    Cette fonction est volontairement ecrite ici (dans le script, pas dans
    approbation_logic.py) car demander une saisie au clavier est une
    interaction avec l'utilisateur -- exactement le genre de chose que
    approbation_logic.py, par convention, ne fait jamais.
    """
    mois = int(input("Mois de reporting (1-12) : "))
    annee = int(input("Annee de reporting (ex 2026) : "))
    return mois, annee


# Ce bloc ne s'execute que si on lance ce fichier directement (voir
# l'explication de "if __name__ == '__main__':" dans connexion_sqlserver.py) --
# ici on n'a meme pas besoin de la condition, ce script n'est pas fait pour
# etre importe ailleurs, mais on la garde par habitude et par coherence
# avec le reste du projet.
if __name__ == "__main__":
    mois, annee = demander_mois_annee()
    print()
    print("Mois de reporting : " + str(mois) + "/" + str(annee))
    print()

    contrats = calculer_contrats_signes(mois, annee)
    print("Contrats signes ce mois-ci :", len(contrats))
    print(contrats.head(10))
    print()

    apercu = get_apercu_approbations_a_ajouter(mois, annee)
    print("Approbations qui seraient ajoutees :", len(apercu))
    print(apercu.head(10))
    print()

    deja_presents = len(contrats) - len(apercu)
    print(deja_presents, "contrat(s) deja presents dans Approbation (ignores).")
