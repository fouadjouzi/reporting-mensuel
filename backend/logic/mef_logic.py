"""
mef_logic.py
-------------
Logique metier du domaine "MEF" (Mises En Force) -- traduction des requetes
Access 1-1 a 1-7, plus les etats Encours et Taux productif.

Meme organisation que cr_logic.py et approbation_logic.py : aucun print()
ici, aucune interaction avec l'utilisateur -- seulement du calcul, de la
lecture et de l'ecriture. Les scripts de backend/run/ appellent ces
fonctions et affichent le resultat.

DIFFERENCE IMPORTANTE AVEC LE DOMAINE APPROBATION :
La chaine MEF est INCREMENTALE, pas mensuelle. Approbation filtre sur un
mois precis ("donne-moi juin 2026"). MEF, elle, reprend la ou elle s'est
arretee la derniere fois, grace a MAX(Maj_Date) -- c'est ce qu'on appelle
un "point de reprise". Il n'y a donc pas de parametre mois/annee pour
l'import ; seulement pour les etats de restitution.
"""

import datetime
import pandas as pd
from backend.logic import contrat

from backend.config import get_bases
from backend.connexion_sqlserver import get_connection


# ---------------------------------------------------------------------------
# CONSTANTES DU MODULE
# ---------------------------------------------------------------------------

# Les 7 clients "techniques" exclus de tous les calculs -- meme liste que
# dans approbation_logic.py. On la redefinit ici plutot que de l'importer,
# pour que chaque domaine reste independant : si un jour la regle change
# pour un domaine et pas l'autre, on ne casse rien par effet de bord.
CLIENTS_TECHNIQUES = (1, 108066, 100271, 105086, 108010, 108011, 108110)
_LISTE_CLIENTS_TECHNIQUES = ",".join(map(str, CLIENTS_TECHNIQUES))

# Codes de statut d'un dossier considere comme "productif" (en cours de vie)
# pour le calcul de l'encours et du taux productif.
CODES_STATUT_PRODUCTIF = (200, 209, 210, 219)
_LISTE_CODES_PRODUCTIF = ",".join(map(str, CODES_STATUT_PRODUCTIF))

# Comptes comptables Oracle qui identifient une mise en force.
COMPTES_MEF = ("274000", "274610")

# Codes de type d'ecriture Oracle retenus (filtre present dans la vue CRO).
CODES_TCR = ("DOSMES", "VBFVAR", "VBFIN", "EXTOURN")

TABLE_MEF = "MEF"
TABLE_CORRESPONDANCE = "Leasing_Product_Correspondance"
TABLE_CODE_PRODUIT = "[Code Produit Leasing]"

# Nom du serveur lie Oracle configure sur le serveur SQL Server. La table dbo.CRO est une
# vue qui pointe dessus, mais l'interroger directement provoque une erreur
# DBCOLUMNFLAGS_ISFIXEDLENGTH (bug du pilote OLE DB Oracle). On passe donc
# par OPENQUERY, qui force Oracle a executer la requete de son cote et a
# renvoyer un resultat deja fige -- voir _sql_temp_cro_mef() plus bas.
SERVEUR_LIE_ORACLE = "ORA"


# ---------------------------------------------------------------------------
# FONCTIONS INTERNES
# ---------------------------------------------------------------------------

def _vers_dataframe(cursor):
    """Identique a la fonction du meme nom dans cr_logic.py."""
    colonnes = [col[0] for col in cursor.description]
    return pd.DataFrame(cursor.fetchall(), columns=colonnes)


def _sql_temp_cro_mef():
    """
    Construit le SELECT ... INTO #Select_CRO_MEF -- traduction de la
    requete Access "Select CRO_MEF", qui lit les ecritures comptables
    Oracle.

    POURQUOI OPENQUERY plutot qu'un simple SELECT sur pyentrepot.dbo.CRO :
    dbo.CRO est une VUE qui pointe vers Oracle via un serveur lie. Quand
    SQL Server l'interroge normalement, il negocie les types de colonnes
    une par une avec le pilote Oracle -- et ce pilote (MSDAORA) a un bug
    connu sur les colonnes DATE, qui fait echouer la requete avec une
    erreur "metadonnees incoherentes". OPENQUERY contourne le probleme :
    on envoie une requete SQL ORACLE complete a Oracle, il l'execute
    entierement de son cote, et renvoie un resultat deja fige -- plus
    aucune negociation, plus de bug.

    POURQUOI UNE TABLE TEMPORAIRE (#Select_CRO_MEF) ET NON UNE CTE :
    Meme avec OPENQUERY, si le resultat est immediatement reutilise dans
    la MEME requete pour un JOIN + GROUP BY (comme c'etait le cas avec
    la CTE precedente), SQL Server tente A NOUVEAU de negocier les
    metadonnees des colonnes AVANT d'executer -- et retombe sur le meme
    genre de bug (par ex. "Invalid column name 'Compte'", alors que la
    colonne existe bel et bien). En passant par SELECT ... INTO, on force
    SQL Server a d'abord executer completement l'OPENQUERY et a MATERIALISER
    le resultat dans une vraie table temporaire, dont le schema est alors
    connu avec certitude. Le JOIN + GROUP BY qui suit, dans une requete
    separee, porte sur une table SQL Server normale -- plus aucune
    negociation avec Oracle, plus de bug.

    ATTENTION AUX APOSTROPHES : le texte entre les parentheses d'OPENQUERY
    est une CHAINE DE CARACTERES pour SQL Server. Or cette chaine contient
    elle-meme des apostrophes (celles du SQL Oracle). Pour que SQL Server
    ne croie pas que la chaine se termine la, chaque apostrophe Oracle
    doit etre ECRITE EN DOUBLE ('' au lieu de '). C'est pour ca qu'on
    voit ''274000'' ci-dessous et non '274000'.
    """
    comptes = ",".join("''" + c + "''" for c in COMPTES_MEF)
    tcr = ",".join("''" + c + "''" for c in CODES_TCR)

    return f"""
        IF OBJECT_ID('tempdb..#Select_CRO_MEF') IS NOT NULL
            DROP TABLE #Select_CRO_MEF;

        SELECT
            Compte,
            CAST(Client  AS INT)  AS Client_ID,
            CAST(Contrat AS INT)  AS Contract_ID,
            CONVERT(DATE, Date_Comptable, 103) AS Dt,
            CAST(Montant AS FLOAT) / 100       AS Mnt,
            [Débit-Crédit]
        INTO #Select_CRO_MEF
        FROM OPENQUERY({SERVEUR_LIE_ORACLE}, '
            SELECT
                aeccompte                                AS "Compte",
                aecactcode                                AS "Client",
                aecdosnum                                 AS "Contrat",
                TO_CHAR(aecdtcomptable, ''DD/MM/YYYY'')   AS "Date_Comptable",
                aecmtligne                                AS "Montant",
                aecdebitcredit                            AS "Débit-Crédit",
                TO_CHAR(crodtexploit, ''DD/MM/YYYY'')     AS "CRODTEXPLOIT"
            FROM auditecriture@srv_erp a, cro@srv_erp
            WHERE a.croid = cro.croid
              AND crodtexploit IS NOT NULL
              AND tcrcode IN ({tcr})
              AND aectcrcode IN ({tcr})
              AND to_date(to_char(cro.crodtexploit,''dd/mm/yyyy''),''dd/mm/yyyy'') > to_date(''01/09/2012'',''dd/mm/yyyy'')
              AND aeccompte IN ({comptes})
        ');
    """


def _borne_fin(fin_mois):
    """Borne haute de l'import (date incluse). None = pas de borne, comme
    avant (usage manuel / Streamlit). L'orchestrateur passe le dernier jour
    du mois traite : un lancement tardif (le 3 du mois suivant, ou en cours
    de mois) n'importe jamais de MEF posterieures a ce jour.
    """
    return (fin_mois or datetime.date(9999, 12, 31)).isoformat()


def _sql_selection_mef(bases):
    """
    Construit le SELECT commun a l'apercu et a l'INSERT reel -- traduction
    de la requete Access "1-1 Maj Table_MEF".

    Suppose que la CTE Select_CRO_MEF est deja ouverte par un WITH juste
    avant. Meme principe que _sql_selection_approbations() dans
    approbation_logic.py : ecrit UNE fois, utilise DEUX fois.

    Le CASE WHEN [Débit-Crédit] = 'C' THEN Mnt * -1 ELSE Mnt END traduit
    le IIf() d'Access : une ecriture au CREDIT compte en negatif, une au
    DEBIT en positif. C'est la convention comptable classique.
    """
    return f"""
        SELECT
            bp.Branch_Code            AS Agence,
            lp.Leasing_Product_ID     AS Type_Leasing,
            scm.Client_ID              AS Code_Client,
            scm.Contract_ID            AS Code_Contrat,
            SUM(CASE WHEN scm.[Débit-Crédit] = 'C'
                     THEN scm.Mnt * -1
                     ELSE scm.Mnt END) AS Montant_MEF,
            scm.Dt                      AS Date_MEF
        FROM #Select_CRO_MEF scm
        INNER JOIN {bases['gestion']}.dbo.Files f
            ON f.Contract_Code = scm.Contract_ID
        INNER JOIN {bases['gestion']}.dbo.Leasing_Product lp
            ON lp.Leasing_Product_ID = f.Leasing_Product_ID
        INNER JOIN {bases['gestion']}.dbo._Branch_Parameters bp
            ON bp.Branch_ID = f.Branch_ID
        WHERE scm.Dt > @Max_Date
          AND scm.Dt <= @Fin_Mois
        GROUP BY bp.Branch_Code, lp.Leasing_Product_ID, scm.Client_ID,
                 scm.Contract_ID, scm.Dt
    """


# ---------------------------------------------------------------------------
# FONCTIONS PUBLIQUES DE LECTURE
# ---------------------------------------------------------------------------

def get_max_date_mef():
    """
    Renvoie le point de reprise : la derniere Maj_Date presente dans MEF.
    LECTURE SEULE.

    Si la table est vide, MAX() renvoie NULL -- et en SQL, "Dt > NULL" n'est
    JAMAIS vrai (toute comparaison avec NULL est fausse, meme "NULL = NULL").
    Un import partirait donc de zero ligne, silencieusement. Le COALESCE
    evite ce piege en repartant d'une date tres ancienne dans ce cas.
    """
    bases = get_bases()
    conn = get_connection()
    cursor = conn.cursor()

    requete = f"""
        SELECT COALESCE(MAX(Maj_Date), '1900-01-01')
        FROM {bases['entrepot']}.dbo.{TABLE_MEF}
    """
    try:
        cursor.execute(requete)
        return cursor.fetchone()[0]
    finally:
        cursor.close()
        conn.close()


def get_apercu_mef_a_ajouter(fin_mois=None):
    """
    Renvoie l'apercu de ce qui SERAIT insere dans MEF, SANS RIEN ECRIRE.
    LECTURE SEULE. Traduction de "1-1" sans son INSERT.

    Validee avec toi : 312 lignes a partir du point de reprise 31/05/2026,
    chiffre identique a celui produit par Access sur la meme periode.
    """
    bases = get_bases()
    conn = get_connection()
    cursor = conn.cursor()

    requete = f"""
        DECLARE @Max_Date DATE = (
            SELECT COALESCE(MAX(Maj_Date), '1900-01-01')
            FROM {bases['entrepot']}.dbo.{TABLE_MEF}
        );
        DECLARE @Fin_Mois DATE = '{_borne_fin(fin_mois)}';
        {_sql_selection_mef(bases)}
        ORDER BY Agence, Type_Leasing, Code_Contrat
    """
    try:
        # 1er temps : Oracle -> table temporaire #Select_CRO_MEF
        cursor.execute(_sql_temp_cro_mef())
        # 2e temps : lecture depuis la table temporaire (meme connexion)
        cursor.execute(requete)
        return _vers_dataframe(cursor)
    finally:
        cursor.close()
        conn.close()


def calculer_mef_par_type_leasing(mois, annee):
    """
    Etat "1-6 MEF par Type Leasing". LECTURE SEULE.
    Montants en KDA (division par 1000).
    """
    bases = get_bases()
    conn = get_connection()
    cursor = conn.cursor()

    requete = f"""
        SELECT
            cpl.[Type de Leasing],
            SUM(m.Montant_MEF / 1000.0) AS MEF
        FROM {bases['entrepot']}.dbo.{TABLE_MEF} m
        LEFT JOIN {bases['entrepot']}.dbo.{TABLE_CODE_PRODUIT} cpl
            ON cpl.Leasing_Product_ID = m.Type_Leasing
        WHERE MONTH(m.Date_MEF) = {int(mois)}
          AND YEAR(m.Date_MEF)  = {int(annee)}
        GROUP BY cpl.[Type de Leasing], cpl.ordre
        ORDER BY cpl.ordre
    """
    try:
        cursor.execute(requete)
        return _vers_dataframe(cursor)
    finally:
        cursor.close()
        conn.close()


def calculer_mef_par_agence(mois, annee):
    """Etat "1-7 MEF par Agence". LECTURE SEULE."""
    bases = get_bases()
    conn = get_connection()
    cursor = conn.cursor()

    requete = f"""
        SELECT
            bp.Branch,
            cpl.[Type de Leasing],
            SUM(m.Montant_MEF / 1000.0) AS MEF
        FROM {bases['entrepot']}.dbo.{TABLE_MEF} m
        INNER JOIN {bases['gestion']}.dbo._Branch_Parameters bp
            ON bp.Branch_Code COLLATE DATABASE_DEFAULT = m.Agence COLLATE DATABASE_DEFAULT
        LEFT JOIN {bases['entrepot']}.dbo.{TABLE_CODE_PRODUIT} cpl
            ON cpl.Leasing_Product_ID = m.Type_Leasing
        WHERE MONTH(m.Date_MEF) = {int(mois)}
          AND YEAR(m.Date_MEF)  = {int(annee)}
        GROUP BY bp.Branch, cpl.[Type de Leasing], bp.Branch_ID, cpl.ordre
        ORDER BY bp.Branch_ID, cpl.ordre
    """
    try:
        cursor.execute(requete)
        return _vers_dataframe(cursor)
    finally:
        cursor.close()
        conn.close()


def calculer_encours():
    """Etat "Encours" global. LECTURE SEULE. Montant en KDA."""
    bases = get_bases()
    conn = get_connection()
    cursor = conn.cursor()

    requete = f"""
        SELECT SUM(f.Contract_Outstanding / 1000.0) AS Encours
        FROM {bases['gestion']}.dbo.Client c
        INNER JOIN {bases['gestion']}.dbo.Files f
            ON c.Third_Party_ID = f.Client_ID
        WHERE c.Client_Risk_ID <= 4
          AND f.Client_ID NOT IN ({_LISTE_CLIENTS_TECHNIQUES})
    """
    try:
        cursor.execute(requete)
        return _vers_dataframe(cursor)
    finally:
        cursor.close()
        conn.close()


def calculer_encours_par_agence():
    """Etat "Encours par agence". LECTURE SEULE."""
    bases = get_bases()
    conn = get_connection()
    cursor = conn.cursor()

    requete = f"""
        SELECT
            bp.Branch,
            SUM(f.Contract_Outstanding / 1000.0) AS Encours
        FROM {bases['gestion']}.dbo.Files f
        INNER JOIN {bases['gestion']}.dbo.Client c
            ON f.Client_ID = c.Third_Party_ID
        INNER JOIN {bases['gestion']}.dbo._Branch_Parameters bp
            ON f.Branch_ID = bp.Branch_ID
        WHERE c.Client_Risk_ID <= 4
          AND f.Client_ID NOT IN ({_LISTE_CLIENTS_TECHNIQUES})
        GROUP BY bp.Branch, f.Branch_ID
        ORDER BY f.Branch_ID
    """
    try:
        cursor.execute(requete)
        return _vers_dataframe(cursor)
    finally:
        cursor.close()
        conn.close()


def calculer_taux_productif():
    """
    Etat "Taux productif" global. LECTURE SEULE.
    Fusion des requetes Access 8-0 Tx p et 8-1 Tx p en une seule.

    Le taux productif est une MOYENNE PONDEREE PAR L'ENCOURS :
        somme(encours x taux) / somme(encours)
    Autrement dit, un gros contrat pese plus lourd qu'un petit dans la
    moyenne -- contrairement a une moyenne simple ou chaque contrat
    compterait pareil. C'est la bonne facon de calculer un taux moyen
    sur un portefeuille de tailles heterogenes.

    NULLIF(x, 0) renvoie NULL quand x vaut 0 : ca evite une division par
    zero, qui ferait planter la requete. Diviser par NULL donne NULL --
    donc un resultat vide plutot qu'une erreur.
    """
    bases = get_bases()
    conn = get_connection()
    cursor = conn.cursor()

    requete = f"""
        SELECT
            SUM((f.Contract_Outstanding / 1000.0) * f.Indexation_Rate)
                / NULLIF(SUM(f.Contract_Outstanding / 1000.0), 0) AS Tx_productif
        FROM {bases['gestion']}.dbo.Client c
        INNER JOIN {bases['gestion']}.dbo.Files f
            ON c.Third_Party_ID = f.Client_ID
        WHERE f.Client_ID NOT IN ({_LISTE_CLIENTS_TECHNIQUES})
          AND f.File_Status_Code IN ({_LISTE_CODES_PRODUCTIF})
          AND (f.Contract_Outstanding / 1000.0) <> 0
          AND f.Residual_Length >= 1
          AND c.Client_Risk_ID <= 4
    """
    try:
        cursor.execute(requete)
        return _vers_dataframe(cursor)
    finally:
        cursor.close()
        conn.close()


def calculer_taux_productif_par_agence():
    """Etat "Taux productif par agence". LECTURE SEULE. Voir la fonction
    ci-dessus pour l'explication de la ponderation."""
    bases = get_bases()
    conn = get_connection()
    cursor = conn.cursor()

    requete = f"""
        SELECT
            bp.Branch,
            SUM((f.Contract_Outstanding / 1000.0) * f.Indexation_Rate)
                / NULLIF(SUM(f.Contract_Outstanding / 1000.0), 0) AS Tx_productif
        FROM {bases['gestion']}.dbo.Client c
        INNER JOIN {bases['gestion']}.dbo.Files f
            ON c.Third_Party_ID = f.Client_ID
        LEFT JOIN {bases['gestion']}.dbo._Branch_Parameters bp
            ON f.Branch_ID = bp.Branch_ID
        WHERE f.Client_ID NOT IN ({_LISTE_CLIENTS_TECHNIQUES})
          AND f.File_Status_Code IN ({_LISTE_CODES_PRODUCTIF})
          AND (f.Contract_Outstanding / 1000.0) <> 0
          AND f.Residual_Length >= 1
          AND c.Client_Risk_ID <= 4
        GROUP BY bp.Branch, f.Branch_ID
        ORDER BY f.Branch_ID
    """
    try:
        cursor.execute(requete)
        return _vers_dataframe(cursor)
    finally:
        cursor.close()
        conn.close()


def calculer_taux_mef_par_type_leasing(mois, annee):
    """
    Etat "Taux MEF par Type Leasing". LECTURE SEULE.

    Utilise Leasing_Product_Correspondance (table recreee depuis Access),
    et non [Code Produit Leasing] -- ce sont deux tables de correspondance
    differentes, avec des libelles et un regroupement differents.

    AVG(Taux) est ici une moyenne ARITHMETIQUE simple, pas ponderee comme
    le taux productif. C'est le choix fait dans Access, reproduit tel quel.
    """
    bases = get_bases()
    conn = get_connection()
    cursor = conn.cursor()

    requete = f"""
        SELECT
            lpc.libelle_Final,
            SUM(m.Montant_MEF / 1000.0) AS MEF,
            MONTH(m.Date_MEF)            AS Mois_,
            YEAR(m.Date_MEF)             AS Annee_,
            AVG(m.Taux)                   AS Taux_
        FROM {bases['entrepot']}.dbo.{TABLE_MEF} m
        LEFT JOIN {bases['entrepot']}.dbo.{TABLE_CORRESPONDANCE} lpc
            ON m.Type_Leasing = lpc.Leasing_Product_ID_Ksiop
        WHERE MONTH(m.Date_MEF) = {int(mois)}
          AND YEAR(m.Date_MEF)  = {int(annee)}
        GROUP BY lpc.libelle_Final, MONTH(m.Date_MEF), YEAR(m.Date_MEF), lpc.ordre
        ORDER BY lpc.ordre
    """
    try:
        cursor.execute(requete)
        return _vers_dataframe(cursor)
    finally:
        cursor.close()
        conn.close()


def calculer_taux_mef_par_type_leasing_agence(mois, annee):
    """Etat "Taux MEF par Type Leasing par Agence". LECTURE SEULE."""
    bases = get_bases()
    conn = get_connection()
    cursor = conn.cursor()

    requete = f"""
        SELECT
            bp.Branch,
            lpc.libelle_Final,
            SUM(m.Montant_MEF / 1000.0) AS MEF,
            AVG(m.Taux)                   AS Taux_,
            MONTH(m.Date_MEF)            AS Mois_,
            YEAR(m.Date_MEF)             AS Annee_
        FROM {bases['entrepot']}.dbo.{TABLE_MEF} m
        INNER JOIN {bases['gestion']}.dbo._Branch_Parameters bp
            ON bp.Branch_Code COLLATE DATABASE_DEFAULT = m.Agence COLLATE DATABASE_DEFAULT
        LEFT JOIN {bases['entrepot']}.dbo.{TABLE_CORRESPONDANCE} lpc
            ON m.Type_Leasing = lpc.Leasing_Product_ID_Ksiop
        WHERE MONTH(m.Date_MEF) = {int(mois)}
          AND YEAR(m.Date_MEF)  = {int(annee)}
        GROUP BY bp.Branch, lpc.libelle_Final, MONTH(m.Date_MEF),
                 YEAR(m.Date_MEF), bp.Branch_ID, lpc.ordre
        ORDER BY bp.Branch_ID, lpc.ordre
    """
    try:
        cursor.execute(requete)
        return _vers_dataframe(cursor)
    finally:
        cursor.close()
        conn.close()


# ---------------------------------------------------------------------------
# FONCTION PUBLIQUE D'ECRITURE
# ---------------------------------------------------------------------------

def appliquer_import_mef(fin_mois=None):
    """
    Execute TOUTE la chaine 1-1 a 1-5 dans UNE SEULE TRANSACTION. ECRITURE.

    POURQUOI UNE SEULE TRANSACTION ET PAS CINQ FONCTIONS SEPAREES :
    les cinq etapes sont dependantes. 1-1 insere des lignes incompletes
    (6 colonnes sur 10), et 1-2 a 1-5 les completent. Si le programme
    s'arretait entre les deux (panne reseau, erreur, coupure), on se
    retrouverait avec des lignes a moitie remplies en base -- et pire,
    1-5 n'aurait pas fixe Maj_Date, donc au prochain lancement le point
    de reprise n'aurait pas bouge et 1-1 REIMPORTERAIT les memes lignes
    en double.

    En enfermant les cinq etapes dans une transaction, on obtient une
    garantie simple : soit TOUT reussit et est valide d'un coup par le
    commit, soit TOUT est annule par le rollback et la base reste
    exactement comme avant. Jamais d'etat intermediaire.

    ORDRE OBLIGATOIRE : 1-1, puis 1-2/1-3/1-4, puis 1-5 EN DERNIER.
    1-5 fixe Maj_Date, qui sert de point de reprise a 1-1 au prochain
    lancement. Si 1-5 passait avant les autres, les colonnes resteraient
    vides sans qu'aucun rattrapage ne soit possible (les UPDATE ne
    ciblent que les lignes ou la colonne est encore NULL).

    Les 4 UPDATE n'ont volontairement AUCUN filtre de date : ils traitent
    toutes les lignes encore incompletes, y compris d'anciens mois passes
    a travers les mailles. C'est un rattrapage automatique, fidele au
    comportement d'Access.

    Renvoie un dictionnaire des compteurs par etape, et un message
    d'erreur (ou None si tout s'est bien passe).
    """
    bases = get_bases()
    conn = get_connection()
    cursor = conn.cursor()

    # Le dictionnaire qui collectera le nombre de lignes traitees par etape.
    # En Python, un dictionnaire associe des cles a des valeurs : ici, le
    # nom de l'etape -> le nombre de lignes. On le remplit au fur et a
    # mesure, et on le renvoie a la fin pour affichage par le script run/.
    compteurs = {"1-1_insert": 0, "1-2_starting_date": 0,
                 "1-3_front_officer": 0, "1-4_taux": 0, "1-5_maj_date": 0}

    # --- Etape 1-1 : INSERT des nouvelles lignes ---------------------------
    sql_insert = f"""
        DECLARE @Max_Date DATE = (
            SELECT COALESCE(MAX(Maj_Date), '1900-01-01')
            FROM {bases['entrepot']}.dbo.{TABLE_MEF}
        );
        DECLARE @Fin_Mois DATE = '{_borne_fin(fin_mois)}';
        INSERT INTO {bases['entrepot']}.dbo.{TABLE_MEF}
            (Agence, Type_Leasing, Code_Client, Code_Contrat, Montant_MEF, Date_MEF)
        {_sql_selection_mef(bases)}
    """

    # --- Etapes 1-2 a 1-4 : completion depuis Files ------------------------
    # Ces trois UPDATE ont exactement la meme forme -- seule change la
    # colonne mise a jour. Plutot que de repeter trois fois le meme texte,
    # on ecrit un modele et on le remplit trois fois avec .format().
    # C'est le meme principe qu'une f-string, mais applique plus tard :
    # ici le modele est ecrit une fois, et rempli au moment de la boucle.
    modele_update = """
        UPDATE m
        SET m.{colonne} = f.{source}
        FROM {entrepot}.dbo.{table} m
        INNER JOIN {gestion}.dbo.Files f ON f.Contract_Code = m.Code_Contrat
        WHERE m.{colonne} IS NULL
    """

    # Une LISTE de TUPLES : chaque tuple contient (cle_du_compteur,
    # colonne_destination, colonne_source). La boucle for va parcourir
    # cette liste et executer un UPDATE pour chaque element.
    updates = [
        ("1-2_starting_date",  "Starting_Date",            "Starting_Date"),
        ("1-3_front_officer",  "Front_Internal_Index_ID",  "Front_Internal_Index_ID"),
        ("1-4_taux",            "Taux",                     "Indexation_Rate"),
    ]

    # --- Etape 1-5 : Maj_Date (pas de jointure, recopie simple) ------------
    sql_maj_date = f"""
        UPDATE {bases['entrepot']}.dbo.{TABLE_MEF}
        SET Maj_Date = Date_MEF
        WHERE Maj_Date IS NULL
    """

    try:
        # 0 - Lecture Oracle dans la table temporaire, puis commit de cette
        # seule lecture : la transaction d'ecriture qui suit ne contient
        # ainsi aucun appel au serveur lie Oracle (evite toute tentative
        # de transaction distribuee). La table #temp reste disponible
        # jusqu'a la fermeture de la connexion.
        cursor.execute(_sql_temp_cro_mef())
        conn.commit()

        # 1-1
        cursor.execute(sql_insert)
        compteurs["1-1_insert"] = cursor.rowcount

        # 1-2, 1-3, 1-4 -- la boucle deballe chaque tuple en trois variables
        for cle, colonne, source in updates:
            cursor.execute(modele_update.format(
                colonne=colonne, source=source,
                entrepot=bases["entrepot"], gestion=bases["gestion"], table=TABLE_MEF,
            ))
            compteurs[cle] = cursor.rowcount

        # 1-5 -- toujours en dernier
        cursor.execute(sql_maj_date)
        compteurs["1-5_maj_date"] = cursor.rowcount

        # Rien n'est definitif avant cette ligne. Aucune lecture depuis une
        # AUTRE connexion entre l'execute et le commit -- c'est ce qui evite
        # l'interblocage rencontre sur la chaine Approbation (voir le
        # commentaire detaille dans approbation_logic.py).
        conn.commit()
        return compteurs, None

    except Exception as erreur:
        # Une seule erreur, meme a la derniere etape, annule TOUT --
        # y compris l'INSERT de 1-1. La base revient exactement a son
        # etat d'avant l'appel de cette fonction.
        conn.rollback()
        return compteurs, str(erreur)

    finally:
        cursor.close()
        conn.close()


# ---------------------------------------------------------------------------
# ADAPTATEUR POUR LE DASHBOARD  --  table_encours()
# ---------------------------------------------------------------------------

def table_encours(cnx, annee: int, mois: int):
    """
    Assemble la table 'encours' attendue par le dashboard.

    MEME LIMITE QUE table_stock() DANS stock_logic.py : calculer_encours()
    et calculer_taux_productif() ne prennent pas de date, elles renvoient
    l'etat DU JOUR. Une seule ligne temporelle est donc renseignee (le mois
    courant, plafonne au mois demande) ; les mois anterieurs de la fenetre
    restent a NaN.

    Si un historique mensuel de l'encours est necessaire (pour tracer une
    vraie courbe sur douze mois), il faudra soit une nouvelle requete
    s'appuyant sur un instantane mensuel deja archive quelque part, soit
    accepter que 'encours' ne soit alimente en temps reel que pour le mois
    en cours -- ce qui correspond exactement au mode "Temps reel" deja
    prevu cote dashboard (voir CAPACITE_TEMPS_REEL dans data_source.py).
    """
    import datetime
    import numpy as np
    import pandas as pd

    aujourdhui = datetime.date.today()
    mois_courant = aujourdhui.month if annee >= aujourdhui.year else 12
    mois_dispo = min(mois_courant, mois)

    enc = calculer_encours_par_agence()
    taux = calculer_taux_productif_par_agence()

    df = enc.merge(taux, on="Branch", how="outer")
    df["agence"] = df["Branch"].map(contrat.normaliser_agence)

    # calculer_encours_par_agence() et calculer_taux_productif_par_agence()
    # n'excluent PAS Hassi-Messaoud (Branch_ID 4), contrairement a
    # stock_logic.py, recouvrement_logic.py et portefeuille_logic.py qui
    # filtrent toutes explicitement "WHERE Branch_ID <> 4". C'est une
    # incoherence entre les requetes du backend, decouverte en test reel
    # le 21/08/2026 (contrat.valider() a refuse la table a cause d'une
    # 15e agence inattendue). On la retire ici, cote adaptateur, plutot
    # que de modifier les fonctions de lecture existantes -- mais la
    # requete SQL elle-meme gagnerait a etre alignee sur les autres.
    df = df[df["agence"] != contrat.AGENCE_HORS_PERIMETRE]

    df = df.rename(columns={"Encours": "encours_n", "Tx_productif": "taux_n"})

    consolide = pd.DataFrame({
        "agence": ["LeaseCo"],
        "encours_n": [df["encours_n"].sum()],
        # Le taux consolide est une MOYENNE PONDEREE par l'encours de
        # chaque agence, pas une moyenne simple des taux d'agence : une
        # petite agence a fort taux ne doit pas peser autant qu'une grosse
        # agence a taux plus faible. Meme logique que calculer_taux_
        # productif() elle-meme, appliquee ici au niveau des agences.
        "taux_n": [(df["encours_n"] * df["taux_n"]).sum()
                   / df["encours_n"].sum() if df["encours_n"].sum() else np.nan],
    })
    df = pd.concat([consolide, df[["agence", "encours_n", "taux_n"]]],
                   ignore_index=True)

    df["mois_num"] = mois_dispo
    df["encours_n1"] = np.nan
    df["taux_n1"] = np.nan

    return contrat.valider("encours", df)


# ---------------------------------------------------------------------------
# FRAGMENT REUTILISABLE PAR reporting_logic.py
# ---------------------------------------------------------------------------
# Ces deux fonctions ne font PAS partie du contrat (elles ne produisent pas
# une table complete a elles seules) : elles servent de brique a
# reporting_logic.py pour construire la partie MEF + Taux MEF de la table
# 'commercial'. Les laisser ici évite de dupliquer la lecture des tables
# MEF, ENTREPOT et Leasing_Product_Correspondance ailleurs.

def _mef_mensuel_par_agence_et_produit(mois: int, annee: int):
    """
    Assemble, pour un mois et une annee donnes, les mises en force ET leur
    taux, par agence et par famille de produit (Auto / Mobilier /
    Immobilier), plus le montant global tous produits.

    S'appuie sur calculer_taux_mef_par_type_leasing_agence() qui donne deja
    montant ET taux dans le meme appel -- plus economique que d'appeler
    separement calculer_mef_par_agence().
    """
    import pandas as pd

    df = calculer_taux_mef_par_type_leasing_agence(mois, annee)
    if df.empty:
        return pd.DataFrame(columns=["agence", "produit", "mef", "taux"])

    df["agence"] = df["Branch"].map(contrat.normaliser_agence)

    # ⚠️ A CONFIRMER, comme deja signale dans qualite_acceptation_logic.py
    # pour un cas similaire : les libelles exacts renvoyes par
    # Leasing_Product_Correspondance.libelle_Final ne sont pas connus avec
    # certitude a l'ecriture de cet adaptateur. La table ci-dessous est une
    # HYPOTHESE a verifier par un SELECT DISTINCT libelle_Final sur la
    # table reelle, puis a corriger ici si besoin -- un seul endroit a
    # changer, comme pour Produit_Leasing.
    correspondance_produit = {
        "Leasing Auto": "Leasing Auto",
        "Leasing Mobilier": "Leasing Mobilier",
        "Leasing Immobilier": "Leasing Immobilier",
        "Auto": "Leasing Auto",
        "Mobilier": "Leasing Mobilier",
        "Immobilier": "Leasing Immobilier",
    }
    df["produit"] = df["libelle_Final"].map(
        lambda v: correspondance_produit.get(str(v).strip(), None))

    non_reconnus = sorted(set(df.loc[df["produit"].isna(), "libelle_Final"]
                              .dropna().unique()))
    if non_reconnus:
        import warnings
        warnings.warn(
            f"table_commercial (MEF) : libellés de produit non reconnus "
            f"{non_reconnus}. Complétez correspondance_produit dans "
            f"_mef_mensuel_par_agence_et_produit().")

    df = df.dropna(subset=["produit"])
    return df.rename(columns={"MEF": "mef", "Taux_": "taux"})[
        ["agence", "produit", "mef", "taux"]]


