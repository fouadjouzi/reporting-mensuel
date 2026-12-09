"""
stock_logic.py
---------------
Domaine "Stock des contrats" -- section Commercial du reporting.
Traduction des 4 requetes Access :
    Stock contrats engages / engages par agence
    Stock contrats non engages / non engages par agence

TOUTES LES FONCTIONS SONT EN LECTURE SEULE. Aucun INSERT, UPDATE ni
DELETE dans ce fichier -- on peut le lancer sans aucun risque pour les
donnees, contrairement a mef_logic.py ou approbation_logic.py.

Meme organisation que les autres _logic.py : aucun print(), aucune
interaction utilisateur, seulement du calcul et de la lecture.
"""

import pandas as pd
import contrat

from backend.config import get_bases
from backend.connexion_sqlserver import get_connection


# ---------------------------------------------------------------------------
# CONSTANTES DU MODULE
# ---------------------------------------------------------------------------

# Les 7 clients "techniques" exclus de tous les calculs -- meme liste que
# dans mef_logic.py. Elle est redefinie ici plutot qu'importee, pour que
# chaque domaine reste independant : si la regle change un jour pour un
# domaine et pas l'autre, rien ne casse par effet de bord.
CLIENTS_TECHNIQUES = (1, 108066, 100271, 105086, 108010, 108011, 108110)

# ",".join(...) colle les elements d'une liste en un seul texte separe par
# des virgules. map(str, ...) convertit d'abord chaque nombre en texte.
# Resultat : "1,108066,100271,..." -- directement utilisable dans un IN().
_LISTE_CLIENTS_TECHNIQUES = ",".join(map(str, CLIENTS_TECHNIQUES))

# Statuts d'un dossier ENGAGE (contrat signe, fonds engages).
CODES_STATUT_ENGAGE = (160, 170)
_LISTE_ENGAGE = ",".join(map(str, CODES_STATUT_ENGAGE))

# Statuts d'un dossier NON ENGAGE (accepte mais pas encore engage).
CODES_STATUT_NON_ENGAGE = (130, 140, 150)
_LISTE_NON_ENGAGE = ",".join(map(str, CODES_STATUT_NON_ENGAGE))

# Agence a NE PAS afficher dans les etats par agence (demande metier).
# Branch_ID 4 = Hassi-Messaoud.
BRANCHE_EXCLUE = 4


# ---------------------------------------------------------------------------
# FONCTION INTERNE
# ---------------------------------------------------------------------------

def _vers_dataframe(cursor):
    """
    Transforme le resultat d'un curseur en DataFrame pandas.

    On utilise cursor.description plutot que pd.read_sql() : avec pymssql,
    pd.read_sql() declenche un UserWarning a chaque appel (pandas ne
    reconnait officiellement que SQLAlchemy). cursor.description contient
    la description des colonnes renvoyees ; col[0] en est le nom.
    """
    colonnes = [col[0] for col in cursor.description]
    return pd.DataFrame(cursor.fetchall(), columns=colonnes)


def _executer(requete):
    """
    Ouvre une connexion, execute une requete de LECTURE, renvoie un
    DataFrame, puis ferme proprement.

    Ce raccourci evite de repeter huit fois le meme bloc
    connexion/curseur/try/finally dans ce fichier. Le try/finally garantit
    que la connexion est fermee MEME si la requete plante -- sans ca, une
    erreur laisserait une connexion ouverte cote SQL Server, et au bout de
    plusieurs essais le serveur finirait par refuser les nouvelles.
    """
    conn = get_connection()
    cursor = conn.cursor()
    try:
        cursor.execute(requete)
        return _vers_dataframe(cursor)
    finally:
        cursor.close()
        conn.close()


# ---------------------------------------------------------------------------
# STOCK CONTRATS ENGAGES
# ---------------------------------------------------------------------------

def calculer_stock_engage():
    """
    Stock des contrats ENGAGES (statuts 160 et 170), montant en KDA.
    LECTURE SEULE.

    DIFFERENCE VOLONTAIRE AVEC ACCESS -- A CONNAITRE POUR LA COMPARAISON :
    la requete Access contient "GROUP BY File_Status_Code, Active" alors
    que son SELECT ne ramene qu'une somme. Consequence : Access renvoie
    DEUX lignes (une pour le statut 160, une pour le 170), qu'il faut
    additionner a la main pour obtenir le stock total. Ce GROUP BY n'a
    aucune utilite ici -- il est probablement un reste d'une version
    anterieure de la requete. On l'a retire : cette fonction renvoie
    directement UNE ligne, le total.
    Donc au moment de comparer : notre chiffre unique doit egaler la
    SOMME des deux lignes d'Access.

    Le "Active = 1" traduit le "Active = True" d'Access : SQL Server
    stocke les booleens dans un type BIT, ou 1 = vrai et 0 = faux. Le
    mot-cle True n'existe pas en T-SQL.
    """
    bases = get_bases()
    requete = f"""
        SELECT SUM(fc.Financed_Amount / 1000.0) AS [Contrats engages]
        FROM {bases['gestion']}.dbo.Files f
        INNER JOIN {bases['gestion']}.dbo.Financial_Condition fc
            ON f.File_ID = fc.File_ID
        WHERE f.Client_ID NOT IN ({_LISTE_CLIENTS_TECHNIQUES})
          AND f.File_Status_Code IN ({_LISTE_ENGAGE})
          AND fc.Active = 1
    """
    return _executer(requete)


def calculer_stock_engage_par_agence():
    """
    Stock des contrats engages, ventile par agence. LECTURE SEULE.

    AMELIORATION PAR RAPPORT A ACCESS :
    Access part de dbo_Files et joint les agences -- donc une agence sans
    aucun contrat engage ce mois-la DISPARAIT purement et simplement du
    resultat, ce qui decale les lignes dans le fichier Excel final.
    Ici on inverse : on part de la table des agences (_Branch_Parameters)
    et on y rattache les contrats par un LEFT JOIN. Toutes les agences
    apparaissent donc TOUJOURS, avec 0 si elles n'ont rien.

    Le COALESCE(x, 0) renvoie 0 quand x vaut NULL. Sans lui, une agence
    sans contrat afficherait NULL (case vide) au lieu de 0 -- et NULL se
    propage dans les calculs Excel en aval.

    Hassi-Messaoud (Branch_ID 4) est exclue, conformement a la demande
    metier : elle figure dans la table mais pas dans le reporting.
    """
    bases = get_bases()
    requete = f"""
        SELECT
            bp.Branch_ID,
            bp.Branch,
            COALESCE(SUM(fc.Financed_Amount / 1000.0), 0) AS [Contrats engages]
        FROM {bases['gestion']}.dbo._Branch_Parameters bp
        LEFT JOIN {bases['gestion']}.dbo.Files f
            ON f.Branch_ID = bp.Branch_ID
           AND f.Client_ID NOT IN ({_LISTE_CLIENTS_TECHNIQUES})
           AND f.File_Status_Code IN ({_LISTE_ENGAGE})
        LEFT JOIN {bases['gestion']}.dbo.Financial_Condition fc
            ON fc.File_ID = f.File_ID
           AND fc.Active = 1
        WHERE bp.Branch_ID <> {BRANCHE_EXCLUE}
        GROUP BY bp.Branch_ID, bp.Branch
        ORDER BY bp.Branch_ID
    """
    return _executer(requete)


# ---------------------------------------------------------------------------
# STOCK CONTRATS NON ENGAGES
# ---------------------------------------------------------------------------

def calculer_stock_non_engage():
    """
    Stock des contrats NON ENGAGES (statuts 130, 140, 150). LECTURE SEULE.

    Contrairement a la version "engages", la requete Access d'origine n'a
    pas de GROUP BY parasite ici -- elle renvoie bien une seule ligne.
    La traduction est donc directe.
    """
    bases = get_bases()
    requete = f"""
        SELECT SUM(fc.Financed_Amount / 1000.0) AS [Contrats non engages]
        FROM {bases['gestion']}.dbo.Files f
        INNER JOIN {bases['gestion']}.dbo.Financial_Condition fc
            ON f.File_ID = fc.File_ID
        WHERE f.Client_ID NOT IN ({_LISTE_CLIENTS_TECHNIQUES})
          AND f.File_Status_Code IN ({_LISTE_NON_ENGAGE})
          AND fc.Active = 1
    """
    return _executer(requete)


def calculer_stock_non_engage_par_agence():
    """Stock des contrats non engages, par agence. LECTURE SEULE.
    Voir calculer_stock_engage_par_agence() pour l'explication du
    LEFT JOIN depuis la table des agences et du COALESCE."""
    bases = get_bases()
    requete = f"""
        SELECT
            bp.Branch_ID,
            bp.Branch,
            COALESCE(SUM(fc.Financed_Amount / 1000.0), 0) AS [Contrats non engages]
        FROM {bases['gestion']}.dbo._Branch_Parameters bp
        LEFT JOIN {bases['gestion']}.dbo.Files f
            ON f.Branch_ID = bp.Branch_ID
           AND f.Client_ID NOT IN ({_LISTE_CLIENTS_TECHNIQUES})
           AND f.File_Status_Code IN ({_LISTE_NON_ENGAGE})
        LEFT JOIN {bases['gestion']}.dbo.Financial_Condition fc
            ON fc.File_ID = f.File_ID
           AND fc.Active = 1
        WHERE bp.Branch_ID <> {BRANCHE_EXCLUE}
        GROUP BY bp.Branch_ID, bp.Branch
        ORDER BY bp.Branch_ID
    """
    return _executer(requete)


# ---------------------------------------------------------------------------
# ADAPTATEUR POUR LE DASHBOARD  --  table_stock()
# ---------------------------------------------------------------------------

def table_stock(cnx, annee: int, mois: int):
    """
    Assemble la table 'stock' attendue par le dashboard, a partir des
    fonctions de lecture ci-dessus.

    Ce que fait cette fonction, et pourquoi :

    1. Les quatre fonctions existantes (engages / non engages, global /
       par agence) ne prennent PAS de parametre mois : elles renvoient
       l'etat du stock A LA DATE D'AUJOURD'HUI, unique. Le dashboard, lui,
       affiche une SERIE mensuelle (janvier a mois d'arrete) pour tracer
       une courbe. Comme aucune fonction ne permet de rejouer le stock a
       une date passee -- 'clientx' et les statuts de dossier sont des
       instantanes du jour, non historises -- on ne peut renseigner QUE
       le dernier mois de la fenetre demandee (celui qui correspond a
       aujourd'hui). Les mois anterieurs restent a NaN : c'est une
       limite du modele de donnees, pas un oubli de cette fonction.

    2. 'agence' est normalisee via contrat.normaliser_agence(). A la
       premiere execution contre la vraie base, appeler
       contrat.controler_agences() sur le resultat (voir l'auto-test plus
       bas) pour verifier qu'aucune agence n'echappe a la conversion.

    3. Le perimetre 'LeaseCo' est ajoute par sommation des agences.

    'annee' n'est pas utilise ici : le stock n'a pas de dimension
    annuelle, contrairement aux approbations ou aux MEF. Il est conserve
    dans la signature uniquement pour respecter la forme commune imposee
    par le contrat (cnx, annee, mois).
    """
    import datetime
    import numpy as np
    import pandas as pd

    aujourdhui = datetime.date.today()
    mois_courant = aujourdhui.month if annee >= aujourdhui.year else 12

    eng = calculer_stock_engage_par_agence()
    neng = calculer_stock_non_engage_par_agence()

    df = eng.merge(neng, on=["Branch_ID", "Branch"], how="outer")
    df["agence"] = df["Branch"].map(contrat.normaliser_agence)
    df = df.rename(columns={"Contrats engages": "engages_n",
                            "Contrats non engages": "non_engages_n"})
    # pymssql renvoie les SUM() SQL en decimal.Decimal, pas en float --
    # fillna(0.0) seul mele alors Decimal et float, ce qui casse
    # l'addition juste en dessous (TypeError). Meme correctif que
    # contentieux_logic.py (26/08/2026), apres un plantage constate en
    # conditions reelles sur exactement ce motif.
    df["engages_n"] = df["engages_n"].astype(float).fillna(0.0)
    df["non_engages_n"] = df["non_engages_n"].astype(float).fillna(0.0)
    df["global_n"] = df["engages_n"] + df["non_engages_n"]

    # Consolide national.
    consolide = pd.DataFrame({
        "agence": ["LeaseCo"],
        "engages_n": [df["engages_n"].sum()],
        "non_engages_n": [df["non_engages_n"].sum()],
        "global_n": [df["global_n"].sum()],
    })
    df = pd.concat([consolide, df[["agence", "engages_n",
                                   "non_engages_n", "global_n"]]],
                   ignore_index=True)

    # Une seule ligne temporelle disponible : le mois courant, plafonne au
    # mois demande. Les mois precedents de la fenetre restent absents
    # (donc NaN une fois passes dans le contrat) : on ne fabrique pas une
    # historique qui n'existe pas.
    df["mois_num"] = min(mois_courant, mois)
    df["global_n1"] = np.nan   # aucune donnee N-1 disponible par cette voie

    return contrat.valider("stock", df)


# ---------------------------------------------------------------------------
# AUTO-TEST DE L'ADAPTATEUR  --  python stock_logic.py --table
# ---------------------------------------------------------------------------
# A ajouter dans le bloc `if __name__ == "__main__":` existant, ou en
# remplacement s'il n'y en a pas encore :
#
#     if __name__ == "__main__":
#         import sys
#         if "--table" in sys.argv:
#             import contrat
#             df = table_stock(None, 2026, 7)
#             print(df.to_string(index=False))
#             inconnues = contrat.controler_agences(df)
#             if inconnues:
#                 print("\nAgences non reconnues :", inconnues)
#                 print("A ajouter dans contrat.CORRESPONDANCE_AGENCES.")
