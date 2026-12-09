"""
etats_mef.py
-------------
Affiche les etats de restitution du domaine MEF pour un mois donne :
MEF par type de leasing, MEF par agence, et les deux etats de taux.
LECTURE SEULE -- ce script n'ecrit jamais rien.

Lancement, depuis la racine du projet :
    python -m backend.run.etats_mef
"""

import pandas as pd

from backend.logic.mef_logic import (
    calculer_mef_par_agence,
    calculer_mef_par_type_leasing,
    calculer_taux_mef_par_type_leasing,
    calculer_taux_mef_par_type_leasing_agence,
)

# Par defaut, pandas bascule en notation scientifique (1.39e+05) des qu'un
# tableau melange des nombres de tailles tres differentes. Cette ligne
# force un affichage normal : separateur de milliers (la virgule dans
# {:,.2f}) et 2 chiffres apres la virgule (le .2f -- c'etait .1f avant,
# donc un seul chiffre).
pd.options.display.float_format = "{:,.2f}".format


def demander_mois_annee():
    """Voir le commentaire detaille de la meme fonction dans calcul_approbation.py."""
    mois = int(input("Mois de reporting (1-12) : "))
    annee = int(input("Annee de reporting (ex 2026) : "))
    return mois, annee


def ajouter_ligne_total(tableau, colonne_libelle, colonnes_a_sommer):
    """
    Renvoie une COPIE du tableau avec une ligne "TOTAL" ajoutee a la fin.

    Pourquoi une copie et pas une modification directe : modifier un
    DataFrame recu en parametre changerait aussi celui de l'appelant
    (en Python, un DataFrame est passe par reference, pas recopie).
    On evite cet effet de bord en travaillant sur .copy().

    - colonne_libelle : la colonne texte ou ecrire le mot "TOTAL"
      (ex. "Type de Leasing"), pour que la ligne soit identifiable.
    - colonnes_a_sommer : la LISTE des colonnes numeriques a additionner.
      On ne somme QUE celles-la : additionner Mois_ ou Annee_ n'aurait
      aucun sens (la somme de douze fois "2026" ne veut rien dire).

    ATTENTION -- on ne met PAS de total sur les colonnes de taux : la
    somme de taux ne signifie rien. Un "taux total" devrait etre une
    moyenne ponderee par les montants, ce qui est un autre calcul --
    on laisse donc la case vide plutot que d'afficher un chiffre faux.
    """
    # .copy() cree un nouveau tableau independant de l'original.
    resultat = tableau.copy()

    # Un dictionnaire qui decrit la ligne a ajouter : cle = nom de
    # colonne, valeur = ce qu'on y met.
    ligne = {}
    for colonne in resultat.columns:
        if colonne == colonne_libelle:
            ligne[colonne] = "TOTAL"
        elif colonne in colonnes_a_sommer:
            # .sum() additionne toutes les valeurs de la colonne.
            ligne[colonne] = resultat[colonne].sum()
        else:
            # Toutes les autres colonnes (Mois_, Annee_, taux, agence...)
            # restent vides sur la ligne de total.
            ligne[colonne] = ""

    # pd.concat colle deux tableaux l'un sous l'autre. On transforme
    # d'abord notre dictionnaire en un tableau d'UNE seule ligne, via
    # pd.DataFrame([ligne]) -- les crochets sont importants : ils disent
    # a pandas "voici une liste contenant une ligne", pas "voici des
    # colonnes". ignore_index=True renumerote proprement les lignes.
    return pd.concat([resultat, pd.DataFrame([ligne])], ignore_index=True)


def afficher(titre, tableau):
    """Petit utilitaire d'affichage, pour eviter de repeter 4 fois les
    memes print() de mise en forme."""
    print()
    print("=" * 70)
    print(titre)
    print("=" * 70)
    print(tableau)


if __name__ == "__main__":
    mois, annee = demander_mois_annee()
    periode = str(mois) + "/" + str(annee)

    # --- MEF par type de leasing -------------------------------------------
    mef_type = calculer_mef_par_type_leasing(mois, annee)
    afficher(
        "MEF par type de leasing -- " + periode + " (KDA)",
        ajouter_ligne_total(mef_type, "Type de Leasing", ["MEF"]),
    )

    # --- MEF par agence ----------------------------------------------------
    # Ici le libelle du total va dans "Branch" : c'est la premiere colonne
    # du tableau, donc la plus lisible pour reperer la ligne de total.
    mef_agence = calculer_mef_par_agence(mois, annee)
    afficher(
        "MEF par agence -- " + periode + " (KDA)",
        ajouter_ligne_total(mef_agence, "Branch", ["MEF"]),
    )

    # --- Taux MEF par type de leasing --------------------------------------
    # On somme MEF mais PAS Taux_ (voir l'explication dans
    # ajouter_ligne_total), ni Mois_/Annee_ qui ne sont pas des mesures.
    taux_type = calculer_taux_mef_par_type_leasing(mois, annee)
    afficher(
        "Taux MEF par type de leasing -- " + periode,
        ajouter_ligne_total(taux_type, "libelle_Final", ["MEF"]),
    )

    # --- Taux MEF par type de leasing et par agence ------------------------
    taux_agence = calculer_taux_mef_par_type_leasing_agence(mois, annee)
    afficher(
        "Taux MEF par type de leasing et par agence -- " + periode,
        ajouter_ligne_total(taux_agence, "Branch", ["MEF"]),
    )