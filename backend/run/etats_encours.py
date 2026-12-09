"""
etats_encours.py
-----------------
Affiche les etats d'encours et de taux productif. LECTURE SEULE.

Contrairement a etats_mef.py, ces etats ne prennent PAS de parametre
mois/annee : ils donnent une PHOTO A L'INSTANT T du portefeuille, pas
une activite sur une periode. L'encours, c'est ce qui reste du a un
moment donne -- la notion de mois n'a pas de sens ici.

Lancement, depuis la racine du projet :
    python -m backend.run.etats_encours
"""

import pandas as pd

from backend.logic.mef_logic import (
    calculer_encours,
    calculer_encours_par_agence,
    calculer_taux_productif,
    calculer_taux_productif_par_agence,
)

pd.options.display.float_format = "{:,.2f}".format


def afficher(titre, tableau):
    print()
    print("=" * 70)
    print(titre)
    print("=" * 70)
    print(tableau)


if __name__ == "__main__":
    afficher("Encours global (KDA)", calculer_encours())
    afficher("Encours par agence (KDA)", calculer_encours_par_agence())
    afficher("Taux productif global", calculer_taux_productif())
    afficher("Taux productif par agence", calculer_taux_productif_par_agence())
