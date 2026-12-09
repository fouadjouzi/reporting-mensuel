"""
approbation_logic.py
---------------------
Logique metier de la chaine "Approbation par type leasing" -- traduction
des 3 requetes Access (Contrats Signes du Mois, Ajout_Approbation,
Approbation par type leasing) qu'on a validees ensemble sur SQL Server.

Meme organisation que cr_logic.py : aucun print() ici, aucune interaction
avec l'utilisateur -- seulement du calcul, de la lecture et de l'ecriture.
Les scripts de backend/run/ appellent ces fonctions et affichent le
resultat. Les notions de base (DataFrame, try/except/finally,
transaction commit/rollback, f-string) sont expliquees plus en detail
dans cr_logic.py et ne sont pas toutes reexpliquees ici.
"""

import pandas as pd

from backend.config import get_bases
from backend.connexion_sqlserver import get_connection


# ---------------------------------------------------------------------------
# CONSTANTES DU MODULE
# ---------------------------------------------------------------------------

# Les 7 identifiants de clients "techniques" (comptes de test, regroupements
# internes...) exclus de TOUTES les requetes de cette chaine. Ecrite une
# seule fois ici, reutilisee partout -- meme principe que CAS_CR dans
# cr_logic.py : une seule source de verite pour une regle metier.
#
# C'est un TUPLE Python (des parentheses, pas des crochets) : une liste
# "figee" qu'on ne modifie jamais une fois creee. On l'utilise ici plutot
# qu'une liste [..] pour bien montrer que ces valeurs ne doivent JAMAIS
# changer en cours de route -- un tuple empeche meme accidentellement de
# faire .append() dessus plus tard.
CLIENTS_TECHNIQUES = (1, 108066, 100271, 105086, 108010, 108011, 108110)

# On transforme le tuple en texte SQL une seule fois ici : "1,108066,..."
# ",".join(...) colle chaque element de la liste avec une virgule entre
# deux. map(str, ...) convertit chaque nombre du tuple en texte AVANT de
# les coller, car join() ne sait coller que du texte, pas des nombres.
_LISTE_CLIENTS_TECHNIQUES = ",".join(map(str, CLIENTS_TECHNIQUES))

# Codes de statut de dossier qui signifient "contrat signe" dans
# File_Status_History. Comme CAS_CR, cette regle metier est ecrite UNE FOIS.
CODES_STATUT_SIGNE = (140, 150, 160)
_LISTE_CODES_STATUT_SIGNE = ",".join(map(str, CODES_STATUT_SIGNE))

TABLE_APPROBATION = "Approbation"  # respecte la casse reelle en base


# ---------------------------------------------------------------------------
# FONCTIONS INTERNES
# ---------------------------------------------------------------------------

def _vers_dataframe(cursor):
    """Identique a la fonction du meme nom dans cr_logic.py."""
    colonnes = [col[0] for col in cursor.description]
    return pd.DataFrame(cursor.fetchall(), columns=colonnes)


def _bornes_mois(mois, annee):
    """
    Calcule les deux dates qui delimitent un mois : le premier jour du mois
    demande, et le premier jour du mois SUIVANT.

    Pourquoi une borne "< premier jour du mois suivant" plutot que
    "<= dernier jour du mois" : calculer le dernier jour d'un mois est
    complique (28, 29, 30 ou 31 jours selon le mois et les annees
    bissextiles). Utiliser une borne EXCLUSIVE sur le mois suivant evite
    totalement ce probleme -- c'est exactement ce qui se faisait a la main
    dans Access avec ">=#01/06/2026#" et "<#01/07/2026#".

    Parametres :
        mois  -> un entier de 1 (janvier) a 12 (decembre)
        annee -> un entier, ex 2026

    Renvoie un tuple (date_debut, date_fin), deux objets date Python.
    """
    # On importe "date" ici, au debut de la fonction plutot qu'en haut du
    # fichier, uniquement pour montrer qu'un import peut aussi se faire a
    # l'interieur d'une fonction -- ce n'est pas obligatoire ici, mais ca
    # arrive quand un import n'est utile qu'a un seul endroit precis.
    from datetime import date

    date_debut = date(annee, mois, 1)

    # Cas particulier : si le mois demande est decembre (12), le mois
    # "suivant" est janvier de l'ANNEE SUIVANTE, pas le mois 13 qui
    # n'existe pas. D'ou ce if/else.
    if mois == 12:
        date_fin = date(annee + 1, 1, 1)
    else:
        date_fin = date(annee, mois + 1, 1)

    return date_debut, date_fin


def _sql_contrats_signes_mois(bases, date_debut, date_fin):
    """
    Construit le texte SQL de la requete "Contrats Signes du Mois"
    (traduction de la requete Access 0-1), sous forme de CTE (Common Table
    Expression -- un "WITH ... AS (...)" en SQL, qui permet de nommer un
    resultat intermediaire et de le reutiliser dans une requete plus
    grande, comme une variable temporaire).

    On la met dans sa propre fonction car elle est utilisee A LA FOIS par
    l'apercu en lecture seule ET par l'ecriture reelle -- exactement le
    meme principe que _requete_impacts() dans cr_logic.py : une seule
    ecriture, deux usages.
    """
    return f"""
        Contrats_Signes_Mois AS (
            SELECT
                f.File_ID,
                MIN(h.Process_Date) AS PremierDeProcess_Date,
                h.Modification_No
            FROM {bases['gestion']}.dbo.Files f
            INNER JOIN {bases['gestion']}.dbo.File_Status_History h
                ON f.File_ID = h.File_ID
            WHERE h.File_Status_Code IN ({_LISTE_CODES_STATUT_SIGNE})
              AND f.Client_ID NOT IN ({_LISTE_CLIENTS_TECHNIQUES})
            GROUP BY f.File_ID, h.Modification_No
            HAVING MIN(h.Process_Date) >= '{date_debut}'
               AND MIN(h.Process_Date) <  '{date_fin}'
        )
    """


def _sql_selection_approbations(bases):
    """
    Construit la partie SELECT commune a l'apercu et a l'INSERT reel
    (traduction de la requete Access Ajout_Approbation). Suppose que la CTE
    Contrats_Signes_Mois (voir fonction au-dessus) est deja ouverte par un
    "WITH" juste avant, dans la requete appelante.
    """
    return f"""
        SELECT
            bp.Branch_ID,
            f.File_ID,
            f.Client_ID,
            tpi.Name                                     AS nom,
            f.Contract_Code                              AS Contrat_ID,
            csm.PremierDeProcess_Date                    AS [Date],
            CAST(cpl.Leasing_Product_ID AS NVARCHAR(50))  AS Type_Leasing_ID,
            cpl.[Type de Leasing]                        AS Type_Leasing,
            SUM(fc.Financed_Amount / 1000.0)             AS Montant,
            1                                             AS Utilise,
            ''                                            AS Remarque,
            NULL                                          AS Code_Commercial,
            ''                                            AS Nom_Commercial,
            f.Indexation_Rate                            AS Taux,
            bp.Branch                                    AS Agence
        FROM Contrats_Signes_Mois csm
        INNER JOIN {bases['gestion']}.dbo.Files f
            ON f.File_ID = csm.File_ID
        LEFT JOIN {bases['gestion']}.dbo.Third_Party_Index tpi
            ON tpi.Third_Party_ID = f.Client_ID
        LEFT JOIN {bases['entrepot']}.dbo.[Code Produit Leasing] cpl
            ON cpl.Leasing_Product_ID = f.Leasing_Product_ID
        LEFT JOIN {bases['gestion']}.dbo.Financial_Condition fc
            ON fc.File_ID = csm.File_ID
        LEFT JOIN {bases['gestion']}.dbo._Branch_Parameters bp
            ON bp.Branch_ID = f.Branch_ID
        LEFT JOIN {bases['entrepot']}.dbo.{TABLE_APPROBATION} appro
            ON appro.Contrat_ID = f.Contract_Code
        WHERE f.Client_ID <> 1
          AND (appro.Contrat_ID IS NULL OR appro.Montant = 0)
        GROUP BY bp.Branch_ID, f.File_ID, f.Client_ID, tpi.Name, f.Contract_Code,
                 csm.PremierDeProcess_Date, cpl.Leasing_Product_ID,
                 cpl.[Type de Leasing], f.Indexation_Rate, bp.Branch
    """


# ---------------------------------------------------------------------------
# FONCTIONS PUBLIQUES DE LECTURE
# ---------------------------------------------------------------------------

def calculer_contrats_signes(mois, annee):
    """
    Renvoie la liste des contrats signes pour le mois demande. LECTURE
    SEULE. Traduction directe de la requete Access "0-1 Contrats Signes du
    Mois", validee avec toi : 240 lignes en juin 2026.
    """
    bases = get_bases()
    date_debut, date_fin = _bornes_mois(mois, annee)
    conn = get_connection()
    cursor = conn.cursor()

    requete = f"""
        SELECT
            f.File_ID,
            MIN(h.Process_Date) AS PremierDeProcess_Date,
            h.Modification_No
        FROM {bases['gestion']}.dbo.Files f
        INNER JOIN {bases['gestion']}.dbo.File_Status_History h
            ON f.File_ID = h.File_ID
        WHERE h.File_Status_Code IN ({_LISTE_CODES_STATUT_SIGNE})
          AND f.Client_ID NOT IN ({_LISTE_CLIENTS_TECHNIQUES})
        GROUP BY f.File_ID, h.Modification_No
        HAVING MIN(h.Process_Date) >= '{date_debut}'
           AND MIN(h.Process_Date) <  '{date_fin}'
        ORDER BY f.File_ID
    """
    try:
        cursor.execute(requete)
        return _vers_dataframe(cursor)
    finally:
        cursor.close()
        conn.close()


def get_apercu_approbations_a_ajouter(mois, annee):
    """
    Renvoie l'apercu de ce qui SERAIT insere dans Approbation pour le mois
    demande, SANS RIEN ECRIRE. Traduction de l'etape A qu'on a testee
    ensemble dans SSMS (160 lignes deja presentes exclues sur les 240 de
    juin, donc 80 lignes attendues en apercu ce mois-la).
    """
    bases = get_bases()
    date_debut, date_fin = _bornes_mois(mois, annee)
    conn = get_connection()
    cursor = conn.cursor()

    # On assemble la requete complete a partir des deux morceaux ecrits une
    # seule fois plus haut : "WITH " + la CTE + le SELECT qui l'utilise.
    requete = "WITH " + _sql_contrats_signes_mois(bases, date_debut, date_fin) \
        + _sql_selection_approbations(bases)

    try:
        cursor.execute(requete)
        return _vers_dataframe(cursor)
    finally:
        cursor.close()
        conn.close()


def calculer_approbation_par_type_leasing(mois, annee):
    """
    Renvoie l'etat final : la somme des montants approuves, regroupee par
    type de leasing, pour le mois demande. LECTURE SEULE.
    Traduction de la requete Access "Approbation par type leasing".

    Le CAST(Type_Leasing_ID AS INT) convertit le texte stocke en base en
    nombre, pour pouvoir le comparer a Leasing_Product_ID (qui est un vrai
    entier dans la table Code Produit Leasing). On a verifie ensemble avec
    ISNUMERIC qu'aucune valeur actuelle ne ferait echouer cette conversion.
    """
    bases = get_bases()
    conn = get_connection()
    cursor = conn.cursor()

    requete = f"""
        SELECT
            a.Type_Leasing,
            SUM(a.Montant) AS SommeDeMontant
        FROM {bases['entrepot']}.dbo.{TABLE_APPROBATION} a
        LEFT JOIN {bases['entrepot']}.dbo.[Code Produit Leasing] cpl
            ON CAST(a.Type_Leasing_ID AS INT) = cpl.Leasing_Product_ID
        WHERE MONTH(a.[Date]) = {int(mois)}
          AND YEAR(a.[Date]) = {int(annee)}
          AND a.Client_ID NOT IN ({_LISTE_CLIENTS_TECHNIQUES})
        GROUP BY a.Type_Leasing, cpl.ordre
        ORDER BY cpl.ordre
    """
    try:
        cursor.execute(requete)
        return _vers_dataframe(cursor)
    finally:
        cursor.close()
        conn.close()


def compter_approbations_existantes(mois, annee):
    """
    Compte combien de lignes existent DEJA dans Approbation pour le mois
    demande, avant meme de songer a inserer quoi que ce soit. Utile pour
    afficher un message clair plutot que de laisser un "0 ligne ajoutee"
    silencieux et ambigu (est-ce parce que tout etait deja fait, ou parce
    qu'il y a un probleme ?).
    """
    bases = get_bases()
    conn = get_connection()
    cursor = conn.cursor()

    requete = f"""
        SELECT COUNT(*)
        FROM {bases['entrepot']}.dbo.{TABLE_APPROBATION}
        WHERE MONTH([Date]) = {int(mois)}
          AND YEAR([Date]) = {int(annee)}
    """
    try:
        cursor.execute(requete)
        return cursor.fetchone()[0]
    finally:
        cursor.close()
        conn.close()


# ---------------------------------------------------------------------------
# FONCTIONS PUBLIQUES D'ECRITURE
# ---------------------------------------------------------------------------

def appliquer_ajout_approbations(mois, annee):
    """
    Insere REELLEMENT les nouvelles approbations dans Approbation pour le
    mois demande. ECRITURE.

    IMPORTANT -- pourquoi on ne compte PAS les lignes apres l'INSERT :

    Une premiere version de cette fonction appelait
    compter_approbations_existantes() juste apres l'INSERT, pour comparer
    "avant" et "apres". Ca provoquait un BLOCAGE DU SCRIPT CONTRE
    LUI-MEME, et voici pourquoi.

    compter_approbations_existantes() ouvre sa PROPRE connexion au serveur
    (elle appelle get_connection() toute seule). Or, entre l'INSERT et le
    commit(), les lignes inserees sont verrouillees par la transaction en
    cours : aucune AUTRE connexion ne peut les lire tant que la transaction
    n'est pas terminee. On se retrouvait donc avec :
        - la transaction qui attend le resultat du comptage pour finir,
        - le comptage qui attend la fin de la transaction pour lire.
    Chacun attend l'autre : le script reste bloque indefiniment, sans
    message d'erreur. En vocabulaire base de donnees, on parle d'une
    situation d'interblocage (deadlock) -- ici entre deux connexions du
    MEME programme.

    La regle a retenir : pendant une transaction, on ne lit JAMAIS les
    donnees qu'on est en train de modifier depuis une autre connexion.
    Soit on reutilise le meme curseur (donc la meme transaction), soit --
    comme ici -- on n'a tout simplement pas besoin de relire : on sait
    deja combien de lignes vont etre inserees, puisque l'apercu est
    calcule AVANT d'ouvrir la transaction.

    Renvoie (nombre de lignes inserees, message d'erreur ou None).
    """
    bases = get_bases()
    date_debut, date_fin = _bornes_mois(mois, annee)

    # Le comptage se fait AVANT d'ouvrir la connexion d'ecriture : a ce
    # moment-la aucune transaction n'est en cours, donc aucun verrou, donc
    # aucun risque de blocage. get_apercu_approbations_a_ajouter() ouvre et
    # referme proprement sa connexion avant qu'on continue.
    nb_a_inserer = len(get_apercu_approbations_a_ajouter(mois, annee))

    # S'il n'y a rien a inserer, inutile d'ouvrir une transaction d'ecriture.
    if nb_a_inserer == 0:
        return 0, None

    conn = get_connection()
    cursor = conn.cursor()

    requete_insert = (
        "WITH " + _sql_contrats_signes_mois(bases, date_debut, date_fin) +
        f"""
        INSERT INTO {bases['entrepot']}.dbo.{TABLE_APPROBATION}
            (Branch_ID, File_ID, Client_ID, nom, Contrat_ID, [Date],
             Type_Leasing_ID, Type_Leasing, Montant, Utilise, Remarque,
             Code_Commercial, Nom_Commercial, Taux, Agence)
        """
        + _sql_selection_approbations(bases)
    )

    try:
        cursor.execute(requete_insert)

        # commit() valide DEFINITIVEMENT l'insertion. Sans cet appel, rien
        # n'est reellement enregistre -- voir cr_logic.py pour le detail de
        # commit/rollback. Aucune lecture entre l'execute et le commit :
        # c'est exactement ce qui evite le blocage explique plus haut.
        conn.commit()

        return nb_a_inserer, None

    except Exception as erreur:
        conn.rollback()
        return 0, str(erreur)

    finally:
        cursor.close()
        conn.close()


def annuler_import_mois(mois, annee):
    """
    SUPPRIME les lignes de Approbation inserees pour le mois demande.

    CETTE FONCTION EST UN OUTIL DE TEST, PAS UN OUTIL DE PRODUCTION.
    Elle existe pour permettre de relancer appliquer_ajout_approbations()
    plusieurs fois de suite sur un environnement de developpement (pyentrepot),
    sans devoir nettoyer a la main en SQL a chaque fois -- exactement le
    "levier de rollback apres coup" dont on avait besoin pour tester le
    code Python, puisqu'une fois qu'un script Python se termine, sa
    transaction est deja validee (contrairement a SSMS ou on peut laisser
    une transaction ouverte le temps de verifier).

    Elle ne fait AUCUNE distinction entre "environnement de test" et
    "production" -- c'est a la personne qui l'utilise de ne l'appeler que
    sur la base de developpement pendant les essais, et de demander une
    confirmation tapee a la main avant de l'appeler.

    Renvoie (nombre de lignes supprimees, message d'erreur ou None).
    """
    bases = get_bases()
    conn = get_connection()
    cursor = conn.cursor()

    requete = f"""
        DELETE FROM {bases['entrepot']}.dbo.{TABLE_APPROBATION}
        WHERE MONTH([Date]) = {int(mois)}
          AND YEAR([Date]) = {int(annee)}
    """
    try:
        cursor.execute(requete)
        # Ici, contrairement a un UPDATE ... FROM avec jointure (ou
        # cursor.rowcount peut renvoyer -1, voir cr_logic.py), un simple
        # DELETE sans jointure renvoie normalement le vrai nombre de lignes
        # supprimees. On le garde quand meme sous surveillance : si ce
        # nombre semble incoherent avec ce qui est observe, comparer avec un
        # SELECT COUNT(*) direct en base.
        nb_supprimees = cursor.rowcount
        conn.commit()
        return nb_supprimees, None

    except Exception as erreur:
        conn.rollback()
        return 0, str(erreur)

    finally:
        cursor.close()
        conn.close()



def calculer_approbation_par_type_leasing_agence(mois, annee):
    """
    Approbations du mois, par agence ET par type de leasing. LECTURE
    SEULE.

    Meme filtre que calculer_approbation_par_type_leasing() (clients
    techniques exclus), avec en plus le rattachement a l'agence via
    Branch_ID -> _Branch_Parameters, pour que TOUTES les agences
    apparaissent (0 si aucune approbation ce mois-la), Hassi-Messaoud
    exclue -- meme principe que partout ailleurs dans le projet.
    """
    bases = get_bases()
    conn = get_connection()
    cursor = conn.cursor()

    requete = f"""
        SELECT
            bp.Branch_ID,
            bp.Branch,
            a.Type_Leasing,
            SUM(a.Montant) AS SommeDeMontant
        FROM {bases['gestion']}.dbo._Branch_Parameters bp
        LEFT JOIN {bases['entrepot']}.dbo.{TABLE_APPROBATION} a
            ON a.Branch_ID = bp.Branch_ID
           AND MONTH(a.[Date]) = {int(mois)}
           AND YEAR(a.[Date])  = {int(annee)}
           AND a.Client_ID NOT IN ({_LISTE_CLIENTS_TECHNIQUES})
        LEFT JOIN {bases['entrepot']}.dbo.[Code Produit Leasing] cpl
            ON CAST(a.Type_Leasing_ID AS INT) = cpl.Leasing_Product_ID
        WHERE bp.Branch_ID <> 4
        GROUP BY bp.Branch_ID, bp.Branch, a.Type_Leasing, cpl.ordre
        ORDER BY bp.Branch_ID, cpl.ordre
    """
    try:
        cursor.execute(requete)
        return _vers_dataframe(cursor)
    finally:
        cursor.close()
        conn.close()