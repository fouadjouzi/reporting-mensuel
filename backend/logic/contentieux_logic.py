"""
contentieux_logic.py
---------------------
Domaine "Recouvrement contentieux" -- traduction du fichier Access
"3- Contentieux.mdb".

TOUTES LES FONCTIONS SONT EN LECTURE SEULE.

TROIS ETATS, CHACUN EN VERSION GLOBALE ET PAR AGENCE :
  1. Nouvelles entrees au contentieux   (Access 2-0 -> 2-1 / 2-2 -> 2-3)
  2. Facturation additionnelle au Ctx   (Access 3-1/3-2/3-3 -> 3-4, 4-1/4-2/4-3 -> 4-4)
  3. Encaissements contentieux          (Access 5-0 / 5-1)

DEUX BASES SONT NECESSAIRES :
  - Gestion (snapshot mensuel) : Client, Client_Invoice, Client_Payment,
    Internal_Index, _Branch_Parameters
  - JuriLease : la table "tiers", qui porte le suivi juridique des
    dossiers passes au contentieux (date d'entree, impaye et CRD au
    moment de l'entree)

PAS BESOIN DE LA BASE DU MOIS PRECEDENT (pygestion_n1) POUR CE DOMAINE.
On aurait pu croire, en lisant le mode operatoire, que "nouvelles
entrees" implique de comparer le mois courant au mois precedent. Ce
n'est pas le cas : la table JuriLease.tiers stocke DIRECTEMENT la date
d'entree en contentieux (colonne dtentreecont). Il suffit donc de
filtrer sur le mois de cette date. Le "rafraichissement ODBC" du mode
operatoire Access sert seulement a pointer les tables Gestion sur le bon
snapshot mensuel -- ce que notre .env fait deja.
"""

import pandas as pd
import contrat

from backend.config import get_bases
from backend.connexion_sqlserver import get_connection


# ---------------------------------------------------------------------------
# CONSTANTES
# ---------------------------------------------------------------------------

# Un client est au CONTENTIEUX a partir de la categorie de risque 5.
# Access ecrit tantot ">= 5", tantot "> 4" selon les requetes : c'est
# strictement equivalent sur des entiers. On garde une seule constante.
CATEGORIE_RISQUE_CONTENTIEUX = 5

# Au-dela du statut 3, une facture est un avoir / une annulation : son
# montant compte en NEGATIF.
SEUIL_STATUT_POSITIF = 3

# Statuts de paiement retenus pour les encaissements contentieux.
STATUTS_PAIEMENT_RETENUS = (1, 2)
_LISTE_STATUTS_PAIEMENT = ",".join(map(str, STATUTS_PAIEMENT_RETENUS))

# Types de facture, utilises pour la facturation additionnelle.
TYPE_FACTURE_1 = 1
TYPE_FACTURE_2 = 2

# Hassi-Messaoud : exclue du reporting par demande metier.
BRANCHE_EXCLUE = 4

# Bornes de risque pour la MASSE A RECOUVRER, differentes du reste du
# fichier : ici Access ecrit ">= 5 AND < 10", donc le write-off (10, 11)
# est EXCLU. Ailleurs dans ce fichier (nouvelles entrees, facturation,
# encaissements), le seuil est simplement ">= 5" sans borne haute, donc
# le write-off EST inclus. Ce n'est pas une incoherence de traduction :
# c'est ce qu'ecrivent les requetes Access respectives. La masse a
# recouvrer ne compte donc que les categories 5 a 9 (contentieux "actif"),
# pas les dossiers passes en perte -- logique, puisqu'un dossier en
# write-off n'est plus considere comme "a recouvrer" au sens strict.
CATEGORIE_RISQUE_MASSE_MIN = 5
CATEGORIE_RISQUE_MASSE_MAX = 10  # exclue (< 10, pas <= 9)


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


def _montant_signe(colonnes):
    """
    Fabrique le fragment SQL "somme signee" utilise partout dans la
    facturation additionnelle.

    Access ecrit systematiquement :
        Sum(IIf([Invoice_Status_ID] > 3, -1 * (montant), montant)) / 1000
    -- une facture de statut superieur a 3 (avoir, annulation) compte en
    negatif, les autres en positif.

    Le parametre "colonnes" est le morceau de calcul a sommer, par
    exemple "ci.Invoice_VAT_Amount" ou
    "ci.Invoice_Amount_OOT + ci.Invoice_VAT_Amount". Ecrire cette
    fonction evite de recopier neuf fois la meme structure CASE WHEN --
    et garantit qu'une correction de la regle de signe se fait a UN seul
    endroit.
    """
    return f"""
        SUM(CASE WHEN ci.Invoice_Status_ID > {SEUIL_STATUT_POSITIF}
                 THEN -1.0 * ({colonnes})
                 ELSE ({colonnes})
            END) / 1000.0
    """


def _cte_facturation_par_type(bases, mois, annee, condition_type, suffixe):
    """
    Construit une CTE de facturation additionnelle pour un type de
    facture donne. Traduction commune de 3-1, 3-2 et 3-3 (versions
    globales) -- les trois requetes Access sont IDENTIQUES a une seule
    chose pres : la condition sur Invoice_Type_ID.

    Plutot que d'ecrire trois fois le meme SQL, on ecrit un modele et on
    lui passe la condition en parametre. Le "suffixe" (1, 2 ou 3) sert a
    nommer les colonnes de sortie comme dans Access (TVA1, TVA2, etc.),
    pour que la comparaison reste lisible.
    """
    return f"""
        Fact{suffixe} AS (
            SELECT
                {_montant_signe("ci.Invoice_Amount_OOT + ci.Invoice_VAT_Amount")} AS Fact_TTC{suffixe},
                {_montant_signe("ci.Invoice_VAT_Amount")} AS TVA{suffixe},
                {_montant_signe("ci.Interest_Amount")}    AS Marge{suffixe}
            FROM {bases['gestion']}.dbo.Client_Invoice ci
            INNER JOIN {bases['gestion']}.dbo.Client c
                ON ci.Client_ID = c.Third_Party_ID
            WHERE c.Client_Risk_ID >= {CATEGORIE_RISQUE_CONTENTIEUX}
              AND MONTH(ci.Accounting_Date) = {int(mois)}
              AND YEAR(ci.Accounting_Date)  = {int(annee)}
              AND {condition_type}
        )
    """


def _cte_facturation_par_type_agence(bases, mois, annee, condition_type, suffixe):
    """Meme chose que _cte_facturation_par_type, mais ventile par agence.
    Traduction commune de 4-1, 4-2 et 4-3.

    L'agence vient de Client -> Internal_Index -> _Branch_Parameters,
    c'est-a-dire l'agence du CHARGE DE CLIENTELE (comme pour la
    facturation amiable dans recouvrement_logic.py), et non celle du
    contrat."""
    return f"""
        Fact{suffixe} AS (
            SELECT
                ii.Branch_ID,
                {_montant_signe("ci.Invoice_Amount_OOT + ci.Invoice_VAT_Amount")} AS Fact_TTC{suffixe},
                {_montant_signe("ci.Invoice_VAT_Amount")} AS TVA{suffixe},
                {_montant_signe("ci.Interest_Amount")}    AS Marge{suffixe}
            FROM {bases['gestion']}.dbo.Client_Invoice ci
            INNER JOIN {bases['gestion']}.dbo.Client c
                ON ci.Client_ID = c.Third_Party_ID
            INNER JOIN {bases['gestion']}.dbo.Internal_Index ii
                ON ii.Internal_Index_ID = c.Front_Internal_Index_ID
            WHERE c.Client_Risk_ID >= {CATEGORIE_RISQUE_CONTENTIEUX}
              AND MONTH(ci.Accounting_Date) = {int(mois)}
              AND YEAR(ci.Accounting_Date)  = {int(annee)}
              AND {condition_type}
            GROUP BY ii.Branch_ID
        )
    """


# ---------------------------------------------------------------------------
# 1. NOUVELLES ENTREES AU CONTENTIEUX
# ---------------------------------------------------------------------------

def calculer_nouvelles_entrees_ctx(mois, annee):
    """
    Nouvelles entrees au contentieux du mois, en KDA. LECTURE SEULE.
    Traduction des requetes Access 2-0 + 2-1, fusionnees.

    Le montant est la somme de l'impaye ET du CRD constates AU MOMENT de
    l'entree en contentieux -- c'est-a-dire l'exposition totale du client
    quand son dossier a bascule. Ces deux valeurs sont figees dans
    JuriLease.tiers, elles ne bougent plus ensuite.

    Note : les colonnes impayeentreecont et crdentreecont sont deja
    exprimees en dinars, d'ou la division par 1000 pour obtenir des KDA.
    """
    bases = get_bases()
    requete = f"""
        SELECT
            {int(mois)}  AS Mois_,
            {int(annee)} AS Annee_,
            (COALESCE(SUM(t.impayeentreecont), 0)
             + COALESCE(SUM(t.crdentreecont), 0)) / 1000.0 AS Montant
        FROM {bases['jurilease']}.dbo.tiers t
        WHERE MONTH(t.dtentreecont) = {int(mois)}
          AND YEAR(t.dtentreecont)  = {int(annee)}
    """
    return _executer(requete)


def calculer_nouvelles_entrees_ctx_par_agence(mois, annee):
    """
    Nouvelles entrees au contentieux du mois, par agence. LECTURE SEULE.
    Traduction des requetes Access 2-2 + 2-3, fusionnees.

    Comme partout ailleurs, on part de la table des agences pour que
    TOUTES apparaissent, meme celles sans nouvelle entree ce mois-la
    (avec 0 plutot qu'une ligne absente). Hassi-Messaoud est exclue.

    ATTENTION -- JOINTURE ENTRE DEUX BASES DIFFERENTES : JuriLease.tiers
    est jointe a Gestion.Client. C'est possible car les deux bases sont
    sur le meme serveur SQL Server -- c'est justement ce qui supprime l'etape
    manuelle de "rafraichissement ODBC" du mode operatoire Access.
    """
    bases = get_bases()
    requete = f"""
        SELECT
            bp.Branch_ID,
            bp.Branch,
            {int(mois)}  AS Mois_,
            {int(annee)} AS Annee_,
            (COALESCE(SUM(t.impayeentreecont), 0)
             + COALESCE(SUM(t.crdentreecont), 0)) / 1000.0 AS Montant
        FROM {bases['gestion']}.dbo._Branch_Parameters bp
        LEFT JOIN {bases['gestion']}.dbo.Internal_Index ii
            ON ii.Branch_ID = bp.Branch_ID
        LEFT JOIN {bases['gestion']}.dbo.Client c
            ON c.Front_Internal_Index_ID = ii.Internal_Index_ID
        LEFT JOIN {bases['jurilease']}.dbo.tiers t
            ON t.Client_ID = c.Third_Party_ID
           AND MONTH(t.dtentreecont) = {int(mois)}
           AND YEAR(t.dtentreecont)  = {int(annee)}
        WHERE bp.Branch_ID <> {BRANCHE_EXCLUE}
        GROUP BY bp.Branch_ID, bp.Branch
        ORDER BY bp.Branch_ID
    """
    return _executer(requete)


# ---------------------------------------------------------------------------
# 2. FACTURATION ADDITIONNELLE AU CONTENTIEUX
# ---------------------------------------------------------------------------

def calculer_facturation_additionnelle_ctx(mois, annee):
    """
    Facturation additionnelle au contentieux du mois, en KDA.
    LECTURE SEULE. Traduction des requetes Access 3-1, 3-2, 3-3 et 3-4,
    fusionnees en une seule.

    LOGIQUE METIER INHABITUELLE -- A LIRE ATTENTIVEMENT :
    Access calcule trois blocs selon le TYPE de facture, puis n'en
    retient PAS les memes composantes :

        Exp1 = TVA + Marge   des factures de type 1
        Exp2 = TVA           des factures de type 2
        Exp3 = TTC complet   des factures des autres types
        Total = Exp1 + Exp2 + Exp3

    Autrement dit, sur les types 1 et 2 on ne facture "en plus" que la
    TVA (et la marge pour le type 1), alors que sur les autres types on
    prend la facture entiere. Ce n'est pas une erreur de traduction :
    c'est bien ce qu'ecrit Access. La raison est metier (probablement le
    fait que le principal des types 1 et 2 est deja compte ailleurs dans
    le reporting), et merite d'etre confirmee aupres du metier.

    Les colonnes Fact_TTC1, Fact_TTC2, Marge2, Marge3, TVA3 sont
    calculees par Access mais JAMAIS utilisees dans le total. On les
    calcule quand meme, pour que la comparaison avec Access reste
    possible ligne a ligne.

    Le "IIf([Exp1],[Exp1],0)" d'Access merite un mot : IIf teste la
    valeur elle-meme, et en VBA une valeur nulle ou NULL est consideree
    comme "faux". Ca revient donc a "si Exp1 vaut quelque chose, prends
    Exp1, sinon 0" -- exactement ce que fait COALESCE(Exp1, 0) en SQL.
    """
    bases = get_bases()
    requete = f"""
        WITH {_cte_facturation_par_type(bases, mois, annee, f"ci.Invoice_Type_ID = {TYPE_FACTURE_1}", 1)},
             {_cte_facturation_par_type(bases, mois, annee, f"ci.Invoice_Type_ID = {TYPE_FACTURE_2}", 2)},
             {_cte_facturation_par_type(bases, mois, annee, f"ci.Invoice_Type_ID NOT IN ({TYPE_FACTURE_1}, {TYPE_FACTURE_2})", 3)}

        SELECT
            COALESCE(f1.TVA1, 0) + COALESCE(f1.Marge1, 0)
              + COALESCE(f2.TVA2, 0)
              + COALESCE(f3.Fact_TTC3, 0)                       AS Total,
            COALESCE(f1.TVA1, 0) + COALESCE(f1.Marge1, 0)       AS Exp1,
            COALESCE(f2.TVA2, 0)                                 AS Exp2,
            COALESCE(f3.Fact_TTC3, 0)                            AS Exp3
        FROM Fact1 f1
        CROSS JOIN Fact2 f2
        CROSS JOIN Fact3 f3
    """
    return _executer(requete)


def calculer_facturation_additionnelle_ctx_par_agence(mois, annee):
    """
    Facturation additionnelle au contentieux, par agence. LECTURE SEULE.
    Traduction des requetes Access 4-1, 4-2, 4-3 et 4-4, fusionnees.

    Meme logique de composantes que la version globale (voir la fonction
    ci-dessus).

    DIFFERENCE VOLONTAIRE AVEC ACCESS : la requete 4-4 se termine par un
    WHERE qui elimine les agences dont les trois composantes valent 0.
    On ne le reproduit pas : conformement au choix fait sur tous les
    autres etats du projet, TOUTES les agences apparaissent, avec 0 si
    elles n'ont rien -- sinon les lignes se decalent dans le template
    Excel. Au moment de comparer avec Access, il faut donc s'attendre a
    voir chez nous des agences a 0 qu'Access n'affiche pas.
    """
    bases = get_bases()
    requete = f"""
        WITH {_cte_facturation_par_type_agence(bases, mois, annee, f"ci.Invoice_Type_ID = {TYPE_FACTURE_1}", 1)},
             {_cte_facturation_par_type_agence(bases, mois, annee, f"ci.Invoice_Type_ID = {TYPE_FACTURE_2}", 2)},
             {_cte_facturation_par_type_agence(bases, mois, annee, f"ci.Invoice_Type_ID NOT IN ({TYPE_FACTURE_1}, {TYPE_FACTURE_2})", 3)}

        SELECT
            bp.Branch_ID,
            bp.Branch,
            COALESCE(f1.TVA1, 0) + COALESCE(f1.Marge1, 0)
              + COALESCE(f2.TVA2, 0)
              + COALESCE(f3.Fact_TTC3, 0)                       AS Total,
            COALESCE(f1.TVA1, 0) + COALESCE(f1.Marge1, 0)       AS Exp1,
            COALESCE(f2.TVA2, 0)                                 AS Exp2,
            COALESCE(f3.Fact_TTC3, 0)                            AS Exp3
        FROM {bases['gestion']}.dbo._Branch_Parameters bp
        LEFT JOIN Fact1 f1 ON f1.Branch_ID = bp.Branch_ID
        LEFT JOIN Fact2 f2 ON f2.Branch_ID = bp.Branch_ID
        LEFT JOIN Fact3 f3 ON f3.Branch_ID = bp.Branch_ID
        WHERE bp.Branch_ID <> {BRANCHE_EXCLUE}
        ORDER BY bp.Branch_ID
    """
    return _executer(requete)


# ---------------------------------------------------------------------------
# 3. ENCAISSEMENTS CONTENTIEUX
# ---------------------------------------------------------------------------

def calculer_encaissements_ctx(mois, annee):
    """
    Encaissements contentieux du mois, en KDA. LECTURE SEULE.
    Traduction de la requete Access 5-0.

    DIFFERENCE NOTABLE AVEC LES ENCAISSEMENTS AMIABLES (dans
    recouvrement_logic.py) : ici, AUCUNE inversion de signe. Access
    somme directement Payment_Amount, sans CASE WHEN sur le statut.
    C'est coherent, puisque le filtre ne retient que les statuts 1 et 2 :
    les paiements annules ou rejetes sont simplement exclus, plutot que
    comptes en negatif. Deux facons differentes de traiter le meme
    probleme selon le domaine -- reproduites telles quelles.
    """
    bases = get_bases()
    requete = f"""
        SELECT
            {int(mois)}  AS Mois_,
            {int(annee)} AS Annee_,
            COALESCE(SUM(cp.Payment_Amount / 1000.0), 0) AS Montant
        FROM {bases['gestion']}.dbo.Client c
        INNER JOIN {bases['gestion']}.dbo.Client_Payment cp
            ON c.Third_Party_ID = cp.Client_ID
        WHERE c.Client_Risk_ID >= {CATEGORIE_RISQUE_CONTENTIEUX}
          AND cp.Payment_Status_ID IN ({_LISTE_STATUTS_PAIEMENT})
          AND MONTH(cp.Accounting_Date) = {int(mois)}
          AND YEAR(cp.Accounting_Date)  = {int(annee)}
    """
    return _executer(requete)


def calculer_encaissements_ctx_par_agence(mois, annee):
    """Encaissements contentieux du mois, par agence. LECTURE SEULE.
    Traduction de la requete Access 5-1.

    Toutes les agences apparaissent (0 si aucun encaissement),
    Hassi-Messaoud exclue."""
    bases = get_bases()
    requete = f"""
        SELECT
            bp.Branch_ID,
            bp.Branch,
            {int(mois)}  AS Mois_,
            {int(annee)} AS Annee_,
            COALESCE(SUM(cp.Payment_Amount / 1000.0), 0) AS Montant
        FROM {bases['gestion']}.dbo._Branch_Parameters bp
        LEFT JOIN {bases['gestion']}.dbo.Internal_Index ii
            ON ii.Branch_ID = bp.Branch_ID
        LEFT JOIN {bases['gestion']}.dbo.Client c
            ON c.Front_Internal_Index_ID = ii.Internal_Index_ID
           AND c.Client_Risk_ID >= {CATEGORIE_RISQUE_CONTENTIEUX}
        LEFT JOIN {bases['gestion']}.dbo.Client_Payment cp
            ON cp.Client_ID = c.Third_Party_ID
           AND cp.Payment_Status_ID IN ({_LISTE_STATUTS_PAIEMENT})
           AND MONTH(cp.Accounting_Date) = {int(mois)}
           AND YEAR(cp.Accounting_Date)  = {int(annee)}
        WHERE bp.Branch_ID <> {BRANCHE_EXCLUE}
        GROUP BY bp.Branch_ID, bp.Branch
        ORDER BY bp.Branch_ID
    """
    return _executer(requete)


# ---------------------------------------------------------------------------
# 4. MASSE A RECOUVRER EN DEBUT DE MOIS
# ---------------------------------------------------------------------------
# C'est un STOCK a un instant donne, pas un flux mensuel comme les trois
# etats precedents. Traduction des requetes Access 1-0, 1-1, 1-2 (CRD,
# Impaye, Montant net des reglements) et de la requete finale qui les
# combine.
#
#     Masse a recouvrer = CRD + Impaye - Montant net des reglements
#
# Lecture : ce que les clients en contentieux doivent encore (capital +
# factures impayees), diminue de ce qui a deja ete recupere par
# reglement. C'est l'ANCRAGE qui manquait au dashboard pour construire
# la serie masse_debut / masse_fin par cumul des flux mensuels
# (nouvelles entrees + facturation additionnelle - encaissements).
#
# UTILISATION PAR LE DASHBOARD : la masse en fin de mois M devient la
# masse en debut de mois M+1. Il suffit donc d'appeler cette fonction UNE
# SEULE FOIS, sur les bases restaurees au tout debut de la periode
# etudiee, puis de cumuler les flux mensuels ensuite -- pas besoin de la
# relancer chaque mois si les flux sont deja disponibles.


def calculer_masse_a_recouvrer(mois=None, annee=None):
    """
    Masse a recouvrer en debut de mois, globale. LECTURE SEULE.
    Traduction fusionnee des requetes Access 1-0 + 1-1 + 1-2 + la
    requete finale.

    C'est une PHOTO A L'INSTANT T (comme calculer_encours() dans
    mef_logic.py) : elle ne filtre sur aucune date, elle lit l'etat
    ACTUEL des dossiers, factures et paiements sur les bases pointees
    par le .env. Les parametres mois/annee sont donc IGNORES ici -- ils
    sont conserves uniquement pour que la signature de cette fonction
    reste coherente avec les autres etats du fichier si jamais on doit
    l'appeler de la meme facon depuis un script generique. Pour la
    masse a une date passee precise, il faut executer cette fonction
    contre les bases restaurees de cette date-la (voir la note
    d'utilisation ci-dessus).

    Le NULLIF n'est pas necessaire ici (pas de division), mais le
    COALESCE(..., 0) l'est : si un des trois blocs (CRD, Impaye,
    Reglements) ne renvoie aucune ligne, SUM() donne NULL, et
    NULL + NULL - NULL resterait NULL plutot que 0 -- exactement le
    piege que l'IIf() d'Access neutralise deja dans la version par
    agence.
    """
    bases = get_bases()
    conn = get_connection()
    cursor = conn.cursor()

    requete = f"""
        WITH CRD_Ctx AS (
            SELECT SUM(f.Contract_Outstanding / 1000.0) AS CRD
            FROM {bases['gestion_n1']}.dbo.Client c
            INNER JOIN {bases['gestion_n1']}.dbo.Files f
                ON c.Third_Party_ID = f.Client_ID
            WHERE c.Client_Risk_ID >= {CATEGORIE_RISQUE_MASSE_MIN}
              AND c.Client_Risk_ID <  {CATEGORIE_RISQUE_MASSE_MAX}
        ),
        Impaye_Ctx AS (
            SELECT SUM(ci.Remaining_Amount_IOT / 1000.0) AS Impaye
            FROM {bases['gestion_n1']}.dbo.Client c
            INNER JOIN {bases['gestion_n1']}.dbo.Client_Invoice ci
                ON c.Third_Party_ID = ci.Client_ID
            WHERE c.Client_Risk_ID >= {CATEGORIE_RISQUE_MASSE_MIN}
              AND c.Client_Risk_ID <  {CATEGORIE_RISQUE_MASSE_MAX}
              AND ci.Remaining_Amount_IOT > 0
        ),
        Montant_Net_Reglements_Ctx AS (
            SELECT SUM(cp.Remaining_Amount / 1000.0) AS Mnt_NL_Regl
            FROM {bases['gestion_n1']}.dbo.Client c
            INNER JOIN {bases['gestion_n1']}.dbo.Client_Payment cp
                ON c.Third_Party_ID = cp.Client_ID
            WHERE c.Client_Risk_ID >= {CATEGORIE_RISQUE_MASSE_MIN}
              AND c.Client_Risk_ID <  {CATEGORIE_RISQUE_MASSE_MAX}
              AND cp.Remaining_Amount > 0
        )
        SELECT
            COALESCE(crd.CRD, 0)
              + COALESCE(imp.Impaye, 0)
              - COALESCE(regl.Mnt_NL_Regl, 0) AS [Masse a recouvrer en debut du mois]
        FROM CRD_Ctx crd
        CROSS JOIN Impaye_Ctx imp
        CROSS JOIN Montant_Net_Reglements_Ctx regl
    """
    try:
        cursor.execute(requete)
        return _vers_dataframe(cursor)
    finally:
        cursor.close()
        conn.close()


def calculer_masse_a_recouvrer_par_agence(mois=None, annee=None):
    """
    Masse a recouvrer en debut de mois, par agence. LECTURE SEULE.
    Traduction fusionnee des requetes Access 1-0/1-1/1-2 "par agence" et
    de la requete finale correspondante.

    DIFFERENCE VOLONTAIRE AVEC ACCESS : la requete Access finale filtre
    "WHERE Total <> 0", donc une agence a exactement 0 disparait. Comme
    partout ailleurs dans ce fichier, on ne reproduit PAS ce filtre :
    toutes les agences apparaissent, y compris a 0 -- sinon les lignes se
    decalent dans le template Excel. Hassi-Messaoud reste exclue.

    Les trois CTE utilisent un LEFT JOIN depuis _Branch_Parameters,
    contrairement a la version globale qui n'a pas besoin de cette
    precaution (une seule ligne au total, pas de risque de "perdre" une
    agence).
    """
    bases = get_bases()
    conn = get_connection()
    cursor = conn.cursor()

    requete = f"""
        WITH CRD_Ctx AS (
            SELECT ii.Branch_ID, SUM(f.Contract_Outstanding / 1000.0) AS CRD
            FROM {bases['gestion_n1']}.dbo.Client c
            INNER JOIN {bases['gestion_n1']}.dbo.Files f
                ON c.Third_Party_ID = f.Client_ID
            INNER JOIN {bases['gestion_n1']}.dbo.Internal_Index ii
                ON ii.Internal_Index_ID = c.Front_Internal_Index_ID
            WHERE c.Client_Risk_ID >= {CATEGORIE_RISQUE_MASSE_MIN}
              AND c.Client_Risk_ID <  {CATEGORIE_RISQUE_MASSE_MAX}
            GROUP BY ii.Branch_ID
        ),
        Impaye_Ctx AS (
            SELECT ii.Branch_ID, SUM(ci.Remaining_Amount_IOT / 1000.0) AS Impaye
            FROM {bases['gestion_n1']}.dbo.Client c
            INNER JOIN {bases['gestion_n1']}.dbo.Client_Invoice ci
                ON c.Third_Party_ID = ci.Client_ID
            INNER JOIN {bases['gestion_n1']}.dbo.Internal_Index ii
                ON ii.Internal_Index_ID = c.Front_Internal_Index_ID
            WHERE c.Client_Risk_ID >= {CATEGORIE_RISQUE_MASSE_MIN}
              AND c.Client_Risk_ID <  {CATEGORIE_RISQUE_MASSE_MAX}
              AND ci.Remaining_Amount_IOT > 0
            GROUP BY ii.Branch_ID
        ),
        Montant_Net_Reglements_Ctx AS (
            SELECT ii.Branch_ID, SUM(cp.Remaining_Amount / 1000.0) AS Mnt_NL_Regl
            FROM {bases['gestion_n1']}.dbo.Client c
            INNER JOIN {bases['gestion_n1']}.dbo.Client_Payment cp
                ON c.Third_Party_ID = cp.Client_ID
            INNER JOIN {bases['gestion_n1']}.dbo.Internal_Index ii
                ON ii.Internal_Index_ID = c.Front_Internal_Index_ID
            WHERE c.Client_Risk_ID >= {CATEGORIE_RISQUE_MASSE_MIN}
              AND c.Client_Risk_ID <  {CATEGORIE_RISQUE_MASSE_MAX}
              AND cp.Remaining_Amount > 0
            GROUP BY ii.Branch_ID
        )
        SELECT
            bp.Branch,
            COALESCE(crd.CRD, 0)
              + COALESCE(imp.Impaye, 0)
              - COALESCE(regl.Mnt_NL_Regl, 0) AS [Masse a recouvrer en debut du mois]
        FROM {bases['gestion_n1']}.dbo._Branch_Parameters bp
        LEFT JOIN CRD_Ctx crd                    ON crd.Branch_ID  = bp.Branch_ID
        LEFT JOIN Impaye_Ctx imp                 ON imp.Branch_ID  = bp.Branch_ID
        LEFT JOIN Montant_Net_Reglements_Ctx regl ON regl.Branch_ID = bp.Branch_ID
        WHERE bp.Branch_ID <> {BRANCHE_EXCLUE}
        ORDER BY bp.Branch_ID
    """
    try:
        cursor.execute(requete)
        return _vers_dataframe(cursor)
    finally:
        cursor.close()
        conn.close()


# ---------------------------------------------------------------------------
# 5. TABLE POUR LE DASHBOARD
# ---------------------------------------------------------------------------

def table_contentieux(cnx, annee: int, mois: int):
    """
    Assemble la table 'contentieux' attendue par le dashboard : une ligne
    par agence et par mois, de janvier au mois demande.

    nouvelles_entrees / facturation_add / encaissements : disponibles pour
    TOUS les mois de la serie (janvier a mois demande), comme d'habitude.

    masse_debut / masse_fin : disponibles UNIQUEMENT pour le mois demande
    (mois), pas pour les mois anterieurs de la serie. Particularite propre
    a cet etat : calculer_masse_a_recouvrer_par_agence() est une PHOTO A
    L'INSTANT T (voir sa docstring), qui lit l'etat actuel des dossiers
    sur 'gestion_n1' -- laquelle doit pointer, au moment de cet appel, vers
    la base Gestion restauree a la fin du mois PRECEDENT le mois demande
    (ex. pour generer le reporting de juillet, gestion_n1 = restauration
    au 30/06/2026). Contrairement aux autres etats (uniquement bases sur
    'gestion', restauree au mois en cours), celui-ci a donc besoin d'une
    seconde base pour connaitre le point de depart du mois.

    Consequence : pas de tentative de reconstituer masse_debut/masse_fin
    pour janvier a mois-1 -- ce n'est pas necessaire, archive_mensuelle.py
    n'ecrit de toute facon que la ligne du mois demande a chaque
    generation ; les mois passes de l'archive Excel restent ceux ecrits
    lors de LEUR propre generation mensuelle (avec leur propre gestion_n1
    de l'epoque).

    Si gestion_n1 n'est pas accessible (base non restauree ce mois-ci,
    variable d'environnement absente...), masse_debut/masse_fin restent a
    NaN pour le mois demande aussi : pas de valeur inventee.
    """
    import numpy as np

    def _flux_mois(m, annee_demandee):
        entrees = calculer_nouvelles_entrees_ctx_par_agence(m, annee_demandee)
        factu = calculer_facturation_additionnelle_ctx_par_agence(m, annee_demandee)
        encais = calculer_encaissements_ctx_par_agence(m, annee_demandee)

        e = entrees.rename(columns={"Montant": "nouvelles_entrees"})
        f = factu.rename(columns={"Total": "facturation_add"})[
            ["Branch_ID", "Branch", "facturation_add"]]
        c = encais.rename(columns={"Montant": "encaissements"})[
            ["Branch_ID", "Branch", "encaissements"]]

        fusion = (e[["Branch_ID", "Branch", "nouvelles_entrees"]]
                 .merge(f, on=["Branch_ID", "Branch"], how="outer")
                 .merge(c, on=["Branch_ID", "Branch"], how="outer"))
        fusion["mois_num"] = m
        return fusion

    lignes = [_flux_mois(m, annee) for m in range(1, mois + 1)]
    df = pd.concat(lignes, ignore_index=True)
    df["agence"] = df["Branch"].map(contrat.normaliser_agence)
    for colonne in ("nouvelles_entrees", "facturation_add", "encaissements"):
        # pymssql renvoie les SUM() en decimal.Decimal : fillna(0.0) seul
        # mele alors des float et des Decimal dans la meme colonne, ce
        # qui casse toute addition ulterieure (TypeError). Conversion
        # explicite en float, une fois ici, pour toute la suite.
        df[colonne] = df[colonne].fillna(0.0).astype(float)

    # Consolide LeaseCo = somme des agences pour chaque mois.
    consolide = (df.groupby("mois_num", as_index=False)
                   [["nouvelles_entrees", "facturation_add", "encaissements"]]
                   .sum())
    consolide["agence"] = "LeaseCo"
    df = pd.concat([consolide, df[["agence", "mois_num", "nouvelles_entrees",
                                   "facturation_add", "encaissements"]]],
                   ignore_index=True)

    df["masse_debut"] = np.nan
    df["masse_fin"] = np.nan

    # --- Masse a recouvrer, UNIQUEMENT pour le mois demande ------------------
    try:
        photo = calculer_masse_a_recouvrer_par_agence()
        photo = photo.rename(
            columns={"Masse a recouvrer en debut du mois": "masse_debut_mois"})
        # pymssql renvoie les resultats de SUM() en decimal.Decimal, pas
        # en float -- Python refuse d'additionner un Decimal et un float
        # directement (TypeError). Conversion explicite ici, une seule
        # fois, plutot que de la refaire a chaque operation en aval.
        photo["masse_debut_mois"] = photo["masse_debut_mois"].astype(float)
        photo["agence"] = photo["Branch"].map(contrat.normaliser_agence)
        masse_leaseco = float(photo["masse_debut_mois"].sum())

        masque_mois = df["mois_num"] == mois
        for _, ligne_photo in photo.iterrows():
            m = (df["agence"] == ligne_photo["agence"]) & masque_mois
            df.loc[m, "masse_debut"] = ligne_photo["masse_debut_mois"]
        df.loc[(df["agence"] == "LeaseCo") & masque_mois, "masse_debut"] = masse_leaseco

        # CHANGE (30/09/2026) : regle validee avec le metier le 29/09/2026
        # -- masse fin = masse debut + nouvelles entrees + facturation
        # additionnelle, SANS soustraire les encaissements (formule
        # d'origine du modele Excel, =H+I+J). Avant, ce calcul-ci
        # soustrayait les encaissements alors que l'archive mensuelle ne
        # le fait plus : les dashboards quotidiens et mensuels n'auraient
        # pas affiche le meme chiffre.
        df.loc[masque_mois, "masse_fin"] = (
            df.loc[masque_mois, "masse_debut"]
            + df.loc[masque_mois, "nouvelles_entrees"]
            + df.loc[masque_mois, "facturation_add"])
    except Exception as erreur:
        # gestion_n1 indisponible ce mois-ci (pas encore restauree, .env
        # non renseigne...) : on continue sans masse_debut/masse_fin
        # plutot que de faire echouer toute la generation pour ca.
        print(f"[avertissement] masse à recouvrer indisponible "
              f"(gestion_n1 ?) : {erreur}")

    df["mois"] = df["mois_num"].map(lambda m: contrat.MOIS_FR[int(m) - 1])

    return contrat.valider("contentieux", df, strict=False)


