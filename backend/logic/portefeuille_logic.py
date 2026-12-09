"""
portefeuille_logic.py
----------------------
Domaine "Structure du portefeuille" -- repartition des clients, de leurs
impayes et de leur capital restant du (CRD) par categorie de risque
agregee.

TOUTES LES FONCTIONS SONT EN LECTURE SEULE.

CE QUE FAIT CET ETAT, EN CLAIR :
pour chaque grande categorie de risque (En regle, Retard 1 a 30j,
Contentieux, Write off...), il donne le nombre de clients concernes, le
montant total de leurs impayes, leur CRD, et la somme des deux. C'est la
photo du risque du portefeuille a un instant donne.

STRUCTURE ACCESS D'ORIGINE -- QUATRE NIVEAUX EMPILES :
    Rqt Calcul CRD ------------\\
    Rqt calcul impayes --------- > Rqt Structure du portefeuille etape 1
    Risque Agrege (table) -----/         > Structure du portefeuille
Cet empilement est une contrainte d'Access, qui ne sait pas ecrire une
requete dans une requete de facon lisible. En SQL Server, on ecrit tout
en UNE seule requete grace aux CTE (les blocs "WITH ... AS (...)"), qui
sont des requetes nommees temporaires, valables le temps de la requete.
Le resultat est identique, en une etape au lieu de quatre.

LA TABLE "Risque Agrege" EST UNE TABLE ACCESS LOCALE : elle n'existe pas
sur SQL Server. Comme elle ne contient que 12 lignes fixes, on la
reconstruit directement dans la requete avec une clause VALUES, plutot
que de creer une vraie table (ce qui demanderait un script de creation et
une maintenance). Voir _cte_risque_agrege() ci-dessous.
"""

import pandas as pd
import contrat

from backend.config import get_bases
from backend.connexion_sqlserver import get_connection


# ---------------------------------------------------------------------------
# CONSTANTES
# ---------------------------------------------------------------------------

# Statut a partir duquel un dossier compte dans le CRD (capital restant du).
CODE_STATUT_CRD_MINI = 200

# Seuil Access : on ne retient que les clients dont Impayes + CRD depasse
# 10 KDA -- filtre destine a ecarter les residus comptables insignifiants.
SEUIL_TOTAL_MINI = 10

# Hassi-Messaoud, exclue du reporting par demande metier.
BRANCHE_EXCLUE = 4


# ---------------------------------------------------------------------------
# FONCTIONS INTERNES
# ---------------------------------------------------------------------------

def _vers_dataframe(cursor):
    """Voir l'explication detaillee dans stock_logic.py."""
    colonnes = [col[0] for col in cursor.description]
    return pd.DataFrame(cursor.fetchall(), columns=colonnes)


def _executer(requete):
    """Ouvre, execute en lecture, renvoie un DataFrame, ferme."""
    conn = get_connection()
    cursor = conn.cursor()
    try:
        cursor.execute(requete)
        return _vers_dataframe(cursor)
    finally:
        cursor.close()
        conn.close()


def _cte_risque_agrege():
    """
    Reconstruit la table Access locale "Risque Agrege" directement dans la
    requete SQL.

    POURQUOI PAS UNE VRAIE TABLE : elle ne contient que 12 lignes qui ne
    changent jamais (c'est une nomenclature reglementaire). Creer une
    table sur SQL Server pour ca imposerait un script de creation, une
    maintenance, et un risque de desynchronisation avec Access. Ici, la
    nomenclature est dans le code, versionnee avec lui.

    La syntaxe "VALUES (...), (...) " suivie de "AS ra(colonnes)" cree une
    table a la volee -- on appelle ca une "table de valeurs". C'est
    l'equivalent SQL d'ecrire une petite liste en dur.

    Contenu repris tel quel de la table Access :
      codes 0 a 4   -> categories 0 a 4 (En regle, puis retards croissants)
      codes 5 a 9   -> categorie 5 "Contentieux"
      codes 10 et 11-> categorie 6 "Write off"
    """
    return """
        Risque_Agrege AS (
            SELECT * FROM (VALUES
                (0,  0, 'En regle (0j)'),
                (1,  1, 'Retard 1 a 30j'),
                (2,  2, 'Retard 31 a 60j'),
                (3,  3, 'Retard 61 a 90j'),
                (4,  4, 'Retard > 90j'),
                (5,  5, 'Contentieux'),
                (6,  5, 'Contentieux'),
                (7,  5, 'Contentieux'),
                (8,  5, 'Contentieux'),
                (9,  5, 'Contentieux'),
                (10, 6, 'Write off'),
                (11, 6, 'Write off')
            ) AS ra(Code_Risque, Code_Categorie, Libelle_Agrege)
        )
    """


def _cte_crd(bases):
    """
    Traduction de la requete Access "Rqt Calcul CRD".

    Capital restant du par client : somme des Contract_Outstanding des
    dossiers dont le statut est >= 200 (dossiers en vie), en KDA.
    """
    return f"""
        CRD_Par_Client AS (
            SELECT
                f.Client_ID,
                SUM(f.Contract_Outstanding / 1000.0) AS CRD
            FROM {bases['gestion']}.dbo.Files f
            WHERE f.File_Status_Code >= {CODE_STATUT_CRD_MINI}
            GROUP BY f.Client_ID
        )
    """


def _cte_impayes(bases):
    """
    Traduction de la requete Access "Rqt calcul impayes".

    Le IIf() imbrique d'Access --
        IIf(montant Is Null, 0, IIf(montant < 0, 0, montant))
    -- dit deux choses : un montant absent compte pour 0, et un montant
    NEGATIF compte aussi pour 0. Autrement dit, on ne retient QUE les
    montants strictement positifs ; un trop-percu (montant negatif) ne
    vient pas diminuer les impayes des autres factures.

    En SQL Server, ces deux conditions tiennent dans un seul CASE WHEN :
    "si le montant est superieur a 0, prends-le ; sinon 0". Le cas NULL
    est couvert automatiquement, puisqu'une comparaison avec NULL est
    toujours fausse en SQL -- donc on tombe sur le ELSE 0.

    Le LEFT JOIN est important : un client SANS aucune facture doit quand
    meme apparaitre, avec 0 d'impaye. Un INNER JOIN le ferait disparaitre.

    Third_Party_ID > 1 ecarte le client technique numero 1.
    """
    return f"""
        Impayes_Par_Client AS (
            SELECT
                c.Third_Party_ID AS Client_ID,
                SUM(CASE WHEN ci.Remaining_Amount_IOT > 0
                         THEN ci.Remaining_Amount_IOT / 1000.0
                         ELSE 0 END) AS Impayes
            FROM {bases['gestion']}.dbo.Client c
            LEFT JOIN {bases['gestion']}.dbo.Client_Invoice ci
                ON c.Third_Party_ID = ci.Client_ID
            WHERE c.Third_Party_ID > 1
            GROUP BY c.Third_Party_ID
        )
    """


# ---------------------------------------------------------------------------
# FONCTIONS PUBLIQUES
# ---------------------------------------------------------------------------

def calculer_structure_portefeuille():
    """
    Structure du portefeuille, tous clients confondus. LECTURE SEULE.

    Renvoie une ligne par categorie de risque agregee, avec le nombre de
    clients, les impayes, le CRD et le total.

    POURQUOI ON PART DE Risque_Agrege ET NON DES CLIENTS :
    la requete Access part des clients, donc une categorie sans aucun
    client ce mois-la disparait du resultat -- et les lignes se decalent
    dans le fichier Excel final. On inverse : on part de la nomenclature
    des categories, et on y rattache les clients par LEFT JOIN. Les 7
    categories apparaissent donc toujours, avec 0 si elles sont vides.

    Le DISTINCT dans "SELECT DISTINCT Code_Categorie, Libelle_Agrege"
    est necessaire : la table de valeurs contient plusieurs codes risque
    pointant vers le meme libelle agrege (5 codes pour "Contentieux",
    2 pour "Write off"). Sans DISTINCT, on aurait 12 lignes au lieu de 7.
    """
    bases = get_bases()
    requete = f"""
        WITH {_cte_risque_agrege()},
             {_cte_crd(bases)},
             {_cte_impayes(bases)},

        -- Un client, sa categorie agregee, ses impayes et son CRD.
        Clients_Enrichis AS (
            SELECT
                ra.Code_Categorie,
                ra.Libelle_Agrege,
                c.Third_Party_ID,
                COALESCE(imp.Impayes, 0) AS Impayes,
                COALESCE(crd.CRD, 0)     AS CRD
            FROM {bases['gestion']}.dbo.Client c
            INNER JOIN Risque_Agrege ra
                ON ra.Code_Risque = c.Client_Risk_ID
            INNER JOIN CRD_Par_Client crd
                ON crd.Client_ID = c.Third_Party_ID
            INNER JOIN Impayes_Par_Client imp
                ON imp.Client_ID = c.Third_Party_ID
            INNER JOIN {bases['gestion']}.dbo.Internal_Index ii
                ON ii.Internal_Index_ID = c.Front_Internal_Index_ID
            WHERE COALESCE(imp.Impayes, 0) + COALESCE(crd.CRD, 0) > {SEUIL_TOTAL_MINI}
        )

        SELECT
            cat.Libelle_Agrege                     AS [Libelle agrege],
            COUNT(ce.Third_Party_ID)               AS [Nb Clients],
            COALESCE(SUM(ce.Impayes), 0)           AS Impayes,
            COALESCE(SUM(ce.CRD), 0)               AS CRD,
            COALESCE(SUM(ce.Impayes + ce.CRD), 0)  AS Total
        FROM (SELECT DISTINCT Code_Categorie, Libelle_Agrege FROM Risque_Agrege) cat
        LEFT JOIN Clients_Enrichis ce
            ON ce.Code_Categorie = cat.Code_Categorie
        GROUP BY cat.Libelle_Agrege, cat.Code_Categorie
        ORDER BY cat.Code_Categorie
    """
    return _executer(requete)


def calculer_structure_portefeuille_par_agence():
    """
    Structure du portefeuille ventilee par agence. LECTURE SEULE.

    DIFFERENCE VOLONTAIRE AVEC ACCESS :
    la requete Access se termine par
        HAVING Branch_ID = [Code Agence]
    -- ce qui oblige a saisir un numero d'agence a chaque execution, et
    donc a relancer la requete 14 fois pour couvrir tout le reseau. Ici,
    on renvoie TOUTES les agences en une seule fois, ce qui evite 14
    lancements manuels et garantit qu'aucune n'est oubliee.
    Hassi-Messaoud (Branch_ID 4) est exclue, conformement a la demande.

    On produit un CROSS JOIN (produit croise) entre les agences et les
    categories : c'est ce qui garantit que chaque agence a bien ses 7
    lignes de categories, meme celles ou elle n'a aucun client. Sans ce
    croisement, les tableaux seraient irreguliers d'une agence a l'autre
    et impossibles a coller proprement dans le template Excel.
    """
    bases = get_bases()
    requete = f"""
        WITH {_cte_risque_agrege()},
             {_cte_crd(bases)},
             {_cte_impayes(bases)},

        Clients_Enrichis AS (
            SELECT
                ii.Branch_ID,
                ra.Code_Categorie,
                c.Third_Party_ID,
                COALESCE(imp.Impayes, 0) AS Impayes,
                COALESCE(crd.CRD, 0)     AS CRD
            FROM {bases['gestion']}.dbo.Client c
            INNER JOIN Risque_Agrege ra
                ON ra.Code_Risque = c.Client_Risk_ID
            INNER JOIN CRD_Par_Client crd
                ON crd.Client_ID = c.Third_Party_ID
            INNER JOIN Impayes_Par_Client imp
                ON imp.Client_ID = c.Third_Party_ID
            INNER JOIN {bases['gestion']}.dbo.Internal_Index ii
                ON ii.Internal_Index_ID = c.Front_Internal_Index_ID
            WHERE COALESCE(imp.Impayes, 0) + COALESCE(crd.CRD, 0) > {SEUIL_TOTAL_MINI}
        ),

        -- Toutes les combinaisons agence x categorie, meme les vides.
        Grille AS (
            SELECT bp.Branch_ID, bp.Branch, cat.Code_Categorie, cat.Libelle_Agrege
            FROM {bases['gestion']}.dbo._Branch_Parameters bp
            CROSS JOIN (SELECT DISTINCT Code_Categorie, Libelle_Agrege
                        FROM Risque_Agrege) cat
            WHERE bp.Branch_ID <> {BRANCHE_EXCLUE}
        )

        SELECT
            g.Branch_ID,
            g.Branch,
            g.Libelle_Agrege                       AS [Libelle agrege],
            COUNT(ce.Third_Party_ID)               AS [Nb Clients],
            COALESCE(SUM(ce.Impayes), 0)           AS Impayes,
            COALESCE(SUM(ce.CRD), 0)               AS CRD,
            COALESCE(SUM(ce.Impayes + ce.CRD), 0)  AS Total
        FROM Grille g
        LEFT JOIN Clients_Enrichis ce
            ON ce.Branch_ID      = g.Branch_ID
           AND ce.Code_Categorie = g.Code_Categorie
        GROUP BY g.Branch_ID, g.Branch, g.Libelle_Agrege, g.Code_Categorie
        ORDER BY g.Branch_ID, g.Code_Categorie
    """
    return _executer(requete)


# ---------------------------------------------------------------------------
# ADAPTATEUR POUR LE DASHBOARD  --  table_portefeuille()
# ---------------------------------------------------------------------------

# Correspondance entre les libelles renvoyes par ce module et ceux imposes
# par le contrat. NECESSAIRE : les deux textes different volontairement
# (accents, casse, formulation) -- voir contrat.CATEGORIES_RISQUE. Cette
# table est la traduction explicite entre les deux mondes.
_CORRESPONDANCE_CATEGORIE = {
    "En regle (0j)":     "Clients en règle (0j)",
    "Retard 1 a 30j":    "Clients avec retard de 1 à 30 j",
    "Retard 31 a 60j":   "Clients avec retard de 31 à 60 j",
    "Retard 61 a 90j":   "Clients avec retard de 61 à 90 j",
    "Retard > 90j":      "Clients avec retard > 90 J",
    "Contentieux":       "Contentieux",
    "Write off":         "Write off",
}


def table_portefeuille(cnx, annee: int, mois: int):
    """
    Assemble la table 'portefeuille' attendue par le dashboard.

    Cette table est une PHOTO au jour de l'execution (comme le stock et
    l'encours) : ni 'annee' ni 'mois' ne changent le resultat de
    calculer_structure_portefeuille_par_agence(), puisque le risque client
    (Client_Risk_ID) est un statut courant, non historise. Les deux
    parametres sont conserves dans la signature pour respecter le contrat
    commun, mais sans effet ici.
    """
    import numpy as np
    import pandas as pd

    df = calculer_structure_portefeuille_par_agence()

    df["agence"] = df["Branch"].map(contrat.normaliser_agence)
    df["categorie"] = df["Libelle agrege"].map(_CORRESPONDANCE_CATEGORIE)

    non_reconnues = sorted(set(df.loc[df["categorie"].isna(), "Libelle agrege"]
                               .dropna().unique()))
    if non_reconnues:
        import warnings
        warnings.warn(
            f"table_portefeuille : catégories non reconnues {non_reconnues}. "
            f"Complétez _CORRESPONDANCE_CATEGORIE.")

    df = df.rename(columns={"Nb Clients": "nb_clients", "Impayes": "impayes",
                            "CRD": "encours", "Total": "risque_total"})

    ordre_categorie = {lib: i for i, lib in enumerate(contrat.CATEGORIES_RISQUE)}
    df["ordre"] = df["categorie"].map(ordre_categorie)
    df["sain"] = df["ordre"] <= 1     # les deux premieres tranches uniquement

    # Consolide national : somme des agences, categorie par categorie.
    consolide = (df.groupby(["categorie", "ordre", "sain"], as_index=False)
                   [["nb_clients", "impayes", "encours", "risque_total"]]
                   .sum())
    consolide["agence"] = "LeaseCo"

    colonnes = ["agence", "categorie", "ordre", "sain", "nb_clients",
                "impayes", "encours", "risque_total"]
    resultat = pd.concat([consolide[colonnes], df[colonnes]],
                         ignore_index=True)

    return contrat.valider("portefeuille", resultat)


