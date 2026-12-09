"""
recouvrement_logic.py
----------------------
Domaine "Recouvrement" -- facturation et encaissements.
Traduction des 8 requetes Access :
    Facturation amiable du mois / par agence
    Encaissements courants / par agence
    Cumul facturation de l'annee / par agence
    Cumul encaissement de l'annee / par agence

TOUTES LES FONCTIONS SONT EN LECTURE SEULE.

DEUX POINTS METIER IMPORTANTS, VALABLES POUR TOUT CE FICHIER :

1) LE SIGNE DEPEND DU STATUT. Access ecrit
       IIf([Invoice_Status_ID]<=3, montant, -montant)
   -- autrement dit, une facture de statut 1 a 3 compte en POSITIF, et
   tout statut superieur compte en NEGATIF (annulation, avoir, rejet).
   En SQL Server, le IIf() d'Access se traduit par CASE WHEN ... THEN ...
   ELSE ... END. Meme logique pour les encaissements avec
   Payment_Status_ID.

2) L'AGENCE NE VIENT PAS DE LA MEME TABLE QUE POUR LE STOCK.
   Dans stock_logic.py, l'agence vient de Files.Branch_ID (l'agence du
   CONTRAT). Ici, elle vient de Client.Front_Internal_Index_ID ->
   Internal_Index.Branch_ID -- c'est-a-dire l'agence du CHARGE DE
   CLIENTELE qui suit le client. Ce n'est pas forcement la meme, et
   c'est voulu : on rattache la facturation a celui qui gere la
   relation, pas au lieu de signature du contrat.
"""

import pandas as pd
import contrat

from backend.config import get_bases
from backend.connexion_sqlserver import get_connection


# ---------------------------------------------------------------------------
# CONSTANTES
# ---------------------------------------------------------------------------

# Categorie de risque maximale retenue : au-dela de 4, le client est en
# contentieux ou write-off (voir la table Risque Agrege), et sort du
# perimetre du recouvrement amiable.
CATEGORIE_RISQUE_MAX = 4

# Seuil de statut au-dela duquel le montant compte en negatif.
SEUIL_STATUT_POSITIF = 3

# Hassi-Messaoud (Branch_ID 4) : exclue du reporting par demande metier.
BRANCHE_EXCLUE = 4


# ---------------------------------------------------------------------------
# FONCTIONS INTERNES
# ---------------------------------------------------------------------------

def _vers_dataframe(cursor):
    """Voir l'explication detaillee dans stock_logic.py."""
    colonnes = [col[0] for col in cursor.description]
    return pd.DataFrame(cursor.fetchall(), columns=colonnes)


def _executer(requete):
    """Ouvre, execute en lecture, renvoie un DataFrame, ferme.
    Voir stock_logic.py pour le detail du try/finally."""
    conn = get_connection()
    cursor = conn.cursor()
    try:
        cursor.execute(requete)
        return _vers_dataframe(cursor)
    finally:
        cursor.close()
        conn.close()


def _montant_facture_signe():
    """
    Renvoie le fragment SQL qui calcule un montant de facture SIGNE.

    Ecrit une seule fois ici, reutilise par les quatre fonctions de
    facturation -- exactement le meme principe que _sql_selection_mef()
    dans mef_logic.py : si la regle de signe change un jour, on la
    corrige a UN seul endroit.

    Une facture TTC = montant hors taxes + TVA, d'ou l'addition des deux
    colonnes avant division par 1000 (passage en KDA).
    """
    return f"""
        SUM(CASE WHEN ci.Invoice_Status_ID <= {SEUIL_STATUT_POSITIF}
                 THEN  (ci.Invoice_Amount_OOT + ci.Invoice_VAT_Amount) / 1000.0
                 ELSE -(ci.Invoice_Amount_OOT + ci.Invoice_VAT_Amount) / 1000.0
            END)
    """


def _montant_encaisse_signe():
    """
    Renvoie le fragment SQL qui calcule un montant d'encaissement SIGNE.

    Nuance par rapport aux factures : Access place ici la division par
    1000 A L'EXTERIEUR du Sum(), alors que pour les factures elle est a
    l'interieur. Mathematiquement c'est identique (diviser chaque terme
    puis additionner revient au meme qu'additionner puis diviser), donc
    on garde la forme la plus lisible sans changer le resultat.
    """
    return f"""
        SUM(CASE WHEN cp.Payment_Status_ID <= {SEUIL_STATUT_POSITIF}
                 THEN  cp.Payment_Amount
                 ELSE -cp.Payment_Amount
            END) / 1000.0
    """


# ---------------------------------------------------------------------------
# FACTURATION
# ---------------------------------------------------------------------------

def calculer_facturation_mois(mois, annee):
    """
    Facturation amiable d'un mois donne, en KDA. LECTURE SEULE.

    NOTE SUR LA TRADUCTION : Access utilise ici un HAVING pour filtrer le
    mois et l'annee, alors qu'un WHERE suffirait. La difference compte :
    WHERE filtre les lignes AVANT le regroupement, HAVING filtre les
    groupes APRES. Filtrer avant est plus efficace (on regroupe moins de
    lignes) et donne le meme resultat ici. On traduit donc en WHERE.
    """
    bases = get_bases()
    requete = f"""
        SELECT
            MONTH(ci.Accounting_Date) AS Mois_,
            YEAR(ci.Accounting_Date)  AS Annee_,
            {_montant_facture_signe()} AS Fact_TTC
        FROM {bases['gestion']}.dbo.Client_Invoice ci
        INNER JOIN {bases['gestion']}.dbo.Client c
            ON ci.Client_ID = c.Third_Party_ID
        WHERE c.Client_Risk_ID <= {CATEGORIE_RISQUE_MAX}
          AND MONTH(ci.Accounting_Date) = {int(mois)}
          AND YEAR(ci.Accounting_Date)  = {int(annee)}
        GROUP BY MONTH(ci.Accounting_Date), YEAR(ci.Accounting_Date)
    """
    return _executer(requete)


def calculer_facturation_mois_par_agence(mois, annee):
    """
    Facturation amiable du mois, par agence. LECTURE SEULE.

    Comme dans stock_logic.py, on part de la table des agences pour que
    TOUTES apparaissent, meme celles sans facturation ce mois-la (avec 0
    plutot qu'une ligne absente).

    Noter la chaine de jointures pour retrouver l'agence :
        Client_Invoice -> Client -> Internal_Index -> _Branch_Parameters
    C'est l'agence du charge de clientele, pas celle du contrat (voir
    l'explication en tete de fichier).
    """
    bases = get_bases()
    requete = f"""
        SELECT
            bp.Branch_ID,
            bp.Branch,
            {int(mois)}  AS Mois_,
            {int(annee)} AS Annee_,
            COALESCE({_montant_facture_signe()}, 0) AS TTC
        FROM {bases['gestion']}.dbo._Branch_Parameters bp
        LEFT JOIN {bases['gestion']}.dbo.Internal_Index ii
            ON ii.Branch_ID = bp.Branch_ID
        LEFT JOIN {bases['gestion']}.dbo.Client c
            ON c.Front_Internal_Index_ID = ii.Internal_Index_ID
           AND c.Client_Risk_ID <= {CATEGORIE_RISQUE_MAX}
        LEFT JOIN {bases['gestion']}.dbo.Client_Invoice ci
            ON ci.Client_ID = c.Third_Party_ID
           AND MONTH(ci.Accounting_Date) = {int(mois)}
           AND YEAR(ci.Accounting_Date)  = {int(annee)}
        WHERE bp.Branch_ID <> {BRANCHE_EXCLUE}
        GROUP BY bp.Branch_ID, bp.Branch
        ORDER BY bp.Branch_ID
    """
    return _executer(requete)


def calculer_cumul_facturation_annee(annee):
    """Cumul de facturation sur toute une annee, en KDA. LECTURE SEULE.
    Meme calcul que calculer_facturation_mois(), sans le filtre de mois."""
    bases = get_bases()
    requete = f"""
        SELECT
            YEAR(ci.Accounting_Date) AS Annee_,
            {_montant_facture_signe()} AS Fact_TTC
        FROM {bases['gestion']}.dbo.Client_Invoice ci
        INNER JOIN {bases['gestion']}.dbo.Client c
            ON ci.Client_ID = c.Third_Party_ID
        WHERE c.Client_Risk_ID <= {CATEGORIE_RISQUE_MAX}
          AND YEAR(ci.Accounting_Date) = {int(annee)}
        GROUP BY YEAR(ci.Accounting_Date)
    """
    return _executer(requete)


def calculer_cumul_facturation_annee_par_agence(annee):
    """Cumul de facturation de l'annee, par agence. LECTURE SEULE."""
    bases = get_bases()
    requete = f"""
        SELECT
            bp.Branch_ID,
            bp.Branch,
            {int(annee)} AS Annee_,
            COALESCE({_montant_facture_signe()}, 0) AS TTC
        FROM {bases['gestion']}.dbo._Branch_Parameters bp
        LEFT JOIN {bases['gestion']}.dbo.Internal_Index ii
            ON ii.Branch_ID = bp.Branch_ID
        LEFT JOIN {bases['gestion']}.dbo.Client c
            ON c.Front_Internal_Index_ID = ii.Internal_Index_ID
           AND c.Client_Risk_ID <= {CATEGORIE_RISQUE_MAX}
        LEFT JOIN {bases['gestion']}.dbo.Client_Invoice ci
            ON ci.Client_ID = c.Third_Party_ID
           AND YEAR(ci.Accounting_Date) = {int(annee)}
        WHERE bp.Branch_ID <> {BRANCHE_EXCLUE}
        GROUP BY bp.Branch_ID, bp.Branch
        ORDER BY bp.Branch_ID
    """
    return _executer(requete)


# ---------------------------------------------------------------------------
# ENCAISSEMENTS
# ---------------------------------------------------------------------------

def calculer_encaissements_mois(mois, annee):
    """Encaissements courants d'un mois donne, en KDA. LECTURE SEULE."""
    bases = get_bases()
    requete = f"""
        SELECT
            MONTH(cp.Accounting_Date) AS Mois_,
            YEAR(cp.Accounting_Date)  AS Annee_,
            {_montant_encaisse_signe()} AS [Enc global]
        FROM {bases['gestion']}.dbo.Client_Payment cp
        INNER JOIN {bases['gestion']}.dbo.Client c
            ON cp.Client_ID = c.Third_Party_ID
        WHERE c.Client_Risk_ID <= {CATEGORIE_RISQUE_MAX}
          AND MONTH(cp.Accounting_Date) = {int(mois)}
          AND YEAR(cp.Accounting_Date)  = {int(annee)}
        GROUP BY MONTH(cp.Accounting_Date), YEAR(cp.Accounting_Date)
    """
    return _executer(requete)


def calculer_encaissements_mois_par_agence(mois, annee):
    """Encaissements courants du mois, par agence. LECTURE SEULE."""
    bases = get_bases()
    requete = f"""
        SELECT
            bp.Branch_ID,
            bp.Branch,
            {int(mois)}  AS Mois_,
            {int(annee)} AS Annee_,
            COALESCE({_montant_encaisse_signe()}, 0) AS [Enc global]
        FROM {bases['gestion']}.dbo._Branch_Parameters bp
        LEFT JOIN {bases['gestion']}.dbo.Internal_Index ii
            ON ii.Branch_ID = bp.Branch_ID
        LEFT JOIN {bases['gestion']}.dbo.Client c
            ON c.Front_Internal_Index_ID = ii.Internal_Index_ID
           AND c.Client_Risk_ID <= {CATEGORIE_RISQUE_MAX}
        LEFT JOIN {bases['gestion']}.dbo.Client_Payment cp
            ON cp.Client_ID = c.Third_Party_ID
           AND MONTH(cp.Accounting_Date) = {int(mois)}
           AND YEAR(cp.Accounting_Date)  = {int(annee)}
        WHERE bp.Branch_ID <> {BRANCHE_EXCLUE}
        GROUP BY bp.Branch_ID, bp.Branch
        ORDER BY bp.Branch_ID
    """
    return _executer(requete)


def calculer_cumul_encaissements_annee(annee):
    """Cumul des encaissements sur toute une annee, en KDA. LECTURE SEULE."""
    bases = get_bases()
    requete = f"""
        SELECT
            YEAR(cp.Accounting_Date) AS Annee_,
            {_montant_encaisse_signe()} AS [Enc global]
        FROM {bases['gestion']}.dbo.Client_Payment cp
        INNER JOIN {bases['gestion']}.dbo.Client c
            ON cp.Client_ID = c.Third_Party_ID
        WHERE c.Client_Risk_ID <= {CATEGORIE_RISQUE_MAX}
          AND YEAR(cp.Accounting_Date) = {int(annee)}
        GROUP BY YEAR(cp.Accounting_Date)
    """
    return _executer(requete)


def calculer_cumul_encaissements_annee_par_agence(annee):
    """Cumul des encaissements de l'annee, par agence. LECTURE SEULE."""
    bases = get_bases()
    requete = f"""
        SELECT
            bp.Branch_ID,
            bp.Branch,
            {int(annee)} AS Annee_,
            COALESCE({_montant_encaisse_signe()}, 0) AS [Enc global]
        FROM {bases['gestion']}.dbo._Branch_Parameters bp
        LEFT JOIN {bases['gestion']}.dbo.Internal_Index ii
            ON ii.Branch_ID = bp.Branch_ID
        LEFT JOIN {bases['gestion']}.dbo.Client c
            ON c.Front_Internal_Index_ID = ii.Internal_Index_ID
           AND c.Client_Risk_ID <= {CATEGORIE_RISQUE_MAX}
        LEFT JOIN {bases['gestion']}.dbo.Client_Payment cp
            ON cp.Client_ID = c.Third_Party_ID
           AND YEAR(cp.Accounting_Date) = {int(annee)}
        WHERE bp.Branch_ID <> {BRANCHE_EXCLUE}
        GROUP BY bp.Branch_ID, bp.Branch
        ORDER BY bp.Branch_ID
    """
    return _executer(requete)


# ---------------------------------------------------------------------------
# ADAPTATEUR POUR LE DASHBOARD  --  table_recouvrement()
# ---------------------------------------------------------------------------

def table_recouvrement(cnx, annee: int, mois: int):
    """
    Assemble la table 'recouvrement' attendue par le dashboard : une ligne
    par agence et par mois, de janvier au mois demande, pour l'annee ET
    l'annee precedente.

    POURQUOI ON RECALCULE LE CUMUL SOI-MEME, PLUTOT QUE D'APPELER
    calculer_cumul_facturation_annee_par_agence() :
    cette derniere renvoie UNE valeur pour l'annee entiere, pas une SERIE
    mensuelle croissante. Or le dashboard a besoin du cumul ARRETE A
    CHAQUE MOIS (janvier, janvier+fevrier, etc.), pour que le graphique de
    cumul suive fidelement la progression au fil de l'annee -- et pas
    seulement un total final identique sur les douze points. On boucle
    donc mois par mois sur calculer_facturation_mois_par_agence() et
    calculer_encaissements_mois_par_agence(), et on cumule avec un
    cumsum() pandas, agence par agence.

    Cout : 2 x mois appels SQL (facturation + encaissement, pour chaque
    mois de 1 a 'mois'). Pour mois=12, c'est 24 appels. C'est le prix de
    la fidelite du graphique de cumul ; si la performance devient
    genante, une requete unique groupee par mois (au lieu d'une boucle
    Python) sera a envisager avec le binome.
    """
    import numpy as np
    import pandas as pd

    def _serie_annee(annee_demandee):
        lignes = []
        for m in range(1, mois + 1):
            fact = calculer_facturation_mois_par_agence(m, annee_demandee)
            enc = calculer_encaissements_mois_par_agence(m, annee_demandee)
            f = fact.rename(columns={"TTC": "facturation"})
            e = enc.rename(columns={"Enc global": "encaissements"})
            fusion = f.merge(e, on=["Branch_ID", "Branch"], how="outer")
            fusion["mois_num"] = m
            lignes.append(fusion)
        df = pd.concat(lignes, ignore_index=True)
        df["agence"] = df["Branch"].map(contrat.normaliser_agence)
        # pymssql renvoie les SUM() SQL en decimal.Decimal, pas en float --
        # fillna(0.0) seul mele alors Decimal et float, ce qui casse le
        # cumsum() juste en dessous (TypeError). Meme correctif que
        # contentieux_logic.py (26/08/2026), apres un plantage constate en
        # conditions reelles sur exactement ce motif.
        df["facturation"] = df["facturation"].astype(float).fillna(0.0)
        df["encaissements"] = df["encaissements"].astype(float).fillna(0.0)
        df = df.sort_values(["agence", "mois_num"])
        df["cumul_facturation"] = df.groupby("agence")["facturation"].cumsum()
        df["cumul_encaissements"] = df.groupby("agence")["encaissements"].cumsum()
        return df[["agence", "mois_num", "facturation", "encaissements",
                  "cumul_facturation", "cumul_encaissements"]]

    df_n = _serie_annee(annee)
    df_n1 = _serie_annee(annee - 1)

    # Consolides nationaux, ajoutes aux deux series avant assemblage.
    def _avec_leaseco(df):
        consolide = (df.groupby("mois_num", as_index=False)
                       [["facturation", "encaissements",
                         "cumul_facturation", "cumul_encaissements"]]
                       .sum())
        consolide["agence"] = "LeaseCo"
        return pd.concat([consolide, df], ignore_index=True)

    df_n = _avec_leaseco(df_n)

    resultat = df_n.copy()
    resultat["mois"] = resultat["mois_num"].map(
        lambda m: contrat.MOIS_FR[int(m) - 1])

    return contrat.valider("recouvrement", resultat)


