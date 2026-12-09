"""
cr_logic.py
-----------
Ce fichier contient TOUTE la logique metier des Categories de Risque (CR).
"Logique metier" veut dire : les regles de gestion propres a l'entreprise
(comment on calcule une categorie, comment on l'applique, comment on trace
les changements), par opposition a l'affichage a l'ecran ou a la
presentation.

REGLE IMPORTANTE DE CE FICHIER : aucun print(), aucun Streamlit ici. Ce
fichier ne fait que calculer, lire et ecrire. Les scripts du dossier run/
et le futur dashboard app.py APPELLENT les fonctions d'ici et se chargent,
eux, d'afficher les resultats. Cette separation s'appelle la "separation
des responsabilites" : un meme calcul ne doit exister qu'a un seul endroit,
et peut ensuite etre affiche de plusieurs facons differentes (console,
Streamlit, fichier Excel...) sans jamais dupliquer le calcul lui-meme.
"""

# getpass est une bibliotheque standard qui sait recuperer le nom de
# l'utilisateur Windows/Linux actuellement connecte -- utile pour savoir
# QUI a declenche une modification, pour le journal.
import getpass

# pandas est LA bibliotheque de reference en Python pour manipuler des
# tableaux de donnees. Son objet principal s'appelle un DataFrame : on peut
# le voir comme une feuille Excel manipulable en code (des lignes, des
# colonnes, des filtres, des tris...).
import pandas as pd

from backend.config import get_bases
from backend.connexion_sqlserver import get_connection


# ---------------------------------------------------------------------------
# CONSTANTES DU MODULE
#
# Une "constante" en Python n'est techniquement qu'une variable normale --
# le langage n'empeche pas de la modifier. Mais l'ecrire en MAJUSCULES est
# une convention universelle qui signifie "cette valeur ne doit pas changer
# pendant l'execution, elle est fixee une fois pour toutes en haut du
# fichier". Ca rend le code plus facile a lire : en voyant CAS_CR, on sait
# immediatement que c'est une valeur de reference, pas une variable qui
# bouge au fil du programme.
# ---------------------------------------------------------------------------

# CAS_CR est un texte (une chaine de caracteres, type str) qui contient du
# SQL. On l'ecrit UNE SEULE FOIS ici et on le reutilise a 3 endroits plus
# bas (calcul, apercu, mise a jour). Avant cette version, ce meme texte SQL
# etait recopie a la main 3 fois dans le projet : si le metier change une
# borne (par exemple 90 jours -> 120 jours), il fallait penser a modifier
# les 3 copies. Avec une seule constante, on ne modifie qu'un endroit.
#
# ATTENTION - CAS NON COUVERT : un retard NEGATIF ne correspond a aucun des
# WHEN ci-dessous. Le CASE renvoie alors NULL (l'equivalent SQL de "aucune
# valeur"), et la mise a jour ignore silencieusement ces clients (une
# comparaison "categorie <> NULL" n'est jamais vraie en SQL). Ce
# comportement est identique a la version d'origine du projet : je ne l'ai
# pas modifie sans une decision explicite du metier. Utilise la fonction
# compter_retards_negatifs() plus bas pour savoir si ce cas existe vraiment
# dans les donnees. Si le metier confirme qu'une avance de paiement doit
# valoir categorie 0, il suffira d'ajouter une ligne en tete du CASE :
#     WHEN x.retard < 0 THEN 0
CAS_CR = """
        CASE
            WHEN x.retard IS NULL OR x.retard = 0 THEN 0
            WHEN x.retard > 0  AND x.retard < 31 THEN 1
            WHEN x.retard > 30 AND x.retard < 61 THEN 2
            WHEN x.retard > 60 AND x.retard < 91 THEN 3
            WHEN x.retard > 90 THEN 4
        END
"""

# Filtres SQL partages par toutes les requetes qui touchent aux CR : on
# exclut le client "technique" 999999 (probablement un compte de test ou de
# regroupement dans Cassiopae) et on ne touche jamais aux clients deja en
# categorie 5 ou plus (categories "hors calcul automatique", gerees a la
# main via les derogations).
FILTRES_CR = """
        WHERE c.Third_Party_ID <> 999999
          AND c.Client_Risk_ID < 5
"""

# Noms des deux tables utilisees pour la tracabilite. Les regrouper ici
# evite de retaper le texte "Client_Avant_MAJ_CR" a plusieurs endroits --
# une faute de frappe dans un des endroits casserait silencieusement le lien
# avec les autres.
TABLE_SAUVEGARDE = "Client_Avant_MAJ_CR"
TABLE_JOURNAL = "Client_CR_Historique"

# Ces deux constantes servent d'"etiquette" pour dire d'ou vient un
# changement de categorie dans le journal : recalcul automatique, ou
# derogation manuelle demandee par la DRC.
ORIGINE_AUTO = "automatique"
ORIGINE_DEROGATION = "derogation"


# ---------------------------------------------------------------------------
# FONCTIONS INTERNES (le "_" au debut = usage prive a ce fichier)
#
# Ces fonctions ne sont pas destinees a etre appelees depuis l'exterieur du
# fichier (depuis maj_cr.py par exemple). Elles factorisent du code utilise
# plusieurs fois par les "vraies" fonctions publiques plus bas.
# ---------------------------------------------------------------------------

def _vers_dataframe(cursor):
    """
    Transforme le resultat brut d'une requete SQL en DataFrame pandas avec
    les bons noms de colonnes.

    Sans cette fonction, on devrait ecrire ces 2 lignes a chaque requete.
    cursor.description contient, entre autres choses, le nom de chaque
    colonne renvoyee par la requete -- on les extrait avec une "comprehension
    de liste" : [col[0] for col in cursor.description] veut dire "pour
    chaque element col dans cursor.description, prends sa premiere valeur
    col[0], et mets tout ca dans une nouvelle liste". C'est une facon
    compacte d'ecrire une boucle for qui construit une liste.
    """
    colonnes = [col[0] for col in cursor.description]
    # cursor.fetchall() recupere TOUTES les lignes du resultat d'un coup
    # (par opposition a fetchone() qui n'en prend qu'une). pd.DataFrame(...)
    # les assemble avec les noms de colonnes trouves juste avant.
    return pd.DataFrame(cursor.fetchall(), columns=colonnes)


def _est_table_absente(erreur):
    """
    Renvoie True seulement si l'erreur SQL recue signifie precisement
    "cette table n'existe pas" (erreur SQL Server numero 208), et False pour
    toute autre erreur (reseau coupe, mot de passe expire, droits
    insuffisants...).

    Pourquoi cette distinction est importante : plus bas, get_clients_
    impactes() a besoin de savoir si la table de sauvegarde n'existe pas
    encore (cas normal en debut de mois, avant le premier maj_cr.py) pour
    renvoyer un resultat vide sans planter. Mais si on attrapait TOUTE
    erreur sans distinction, une vraie panne ressemblerait exactement a
    "aucun client impacte" -- ce qui est trompeur et dangereux dans un
    contexte financier.
    """
    # getattr(erreur, "args", None) recupere l'attribut "args" de l'objet
    # erreur s'il existe, sinon renvoie None au lieu de planter. C'est une
    # facon defensive de lire une propriete qui pourrait ne pas exister
    # selon le type exact d'erreur recue.
    numero = erreur.args[0] if getattr(erreur, "args", None) else None
    texte = str(erreur).lower()
    return numero == 208 or "invalid object name" in texte or "nom d'objet" in texte


def _assurer_journal(cursor):
    """
    Cree la table d'historique Client_CR_Historique si elle n'existe pas
    deja. Si elle existe deja, ne fait rien (grace au IF OBJECT_ID... IS NULL
    dans le SQL).

    Detail technique SQL Server : on ne peut pas ecrire directement un
    CREATE TABLE avec un nom en 3 parties (base.schema.table) dans une
    requete normale. Il faut passer par sp_executesql, qui execute du SQL
    fourni sous forme de texte a l'interieur de la base ciblee.
    """
    journal = get_bases()["journal"]
    cursor.execute(
        "EXEC " + journal + ".sys.sp_executesql N'"
        "IF OBJECT_ID(''dbo." + TABLE_JOURNAL + "'', ''U'') IS NULL "
        "CREATE TABLE dbo." + TABLE_JOURNAL + " ("
        "  Id INT IDENTITY(1,1) NOT NULL PRIMARY KEY,"
        "  Date_MAJ DATETIME NOT NULL DEFAULT GETDATE(),"
        "  Base_Source VARCHAR(50) NOT NULL,"
        "  Third_Party_ID INT NOT NULL,"
        "  CR_Avant INT NULL,"
        "  CR_Apres INT NULL,"
        "  Origine VARCHAR(20) NOT NULL,"
        "  Utilisateur VARCHAR(100) NULL"
        ");'"
    )


def _journaliser(cursor, lignes, origine, utilisateur: str | None = None):
    """
    Ecrit une ligne dans le journal pour chaque changement de categorie.

    Parametres :
        lignes      -> une liste de tuples (third_party_id, cr_avant, cr_apres).
        origine     -> ORIGINE_AUTO ou ORIGINE_DEROGATION.
        utilisateur -> identite a journaliser. Si non fournie, repli sur
                       getpass.getuser() (le compte Windows/Linux du
                       PROCESSUS qui execute ce code) -- correct pour les
                       scripts lances a la main ou en tache planifiee
                       (maj_cr.py), ou "getuser()" designe bien la personne
                       ou le compte de service qui a declenche l'action.
                       INCORRECT pour un appel depuis le dashboard web :
                       la ou getuser() renverrait le compte technique qui
                       fait tourner Streamlit, pas la personne authentifiee
                       via LDAP qui a reellement soumis les derogations.
                       Le dashboard DOIT donc passer explicitement l'identite
                       LDAP de l'utilisateur (voir appliquer_derogations()).
    """
    if not lignes:
        return

    bases = get_bases()
    utilisateur = utilisateur or getpass.getuser()

    requete = (
        "INSERT INTO " + bases["journal"] + ".dbo." + TABLE_JOURNAL + " "
        "(Base_Source, Third_Party_ID, CR_Avant, CR_Apres, Origine, Utilisateur) "
        "VALUES (%s, %s, %s, %s, %s, %s)"
    )
    valeurs = [
        (bases["gestion"], int(tid), None if avant is None else int(avant),
         None if apres is None else int(apres), origine, utilisateur)
        for tid, avant, apres in lignes
    ]
    cursor.executemany(requete, valeurs)


def _sauvegarder_client(cursor):
    """
    Prend une photo de securite de la table Client, UNE SEULE FOIS par base
    restauree du mois.

    Le IF OBJECT_ID(...) IS NULL est la cle : si la table existe deja, cette
    requete ne fait RIEN. C'est ce qui empeche la photo d'etre ecrasee si on
    relance le script plusieurs fois dans le meme mois -- avant cette
    protection, un deuxieme lancement remplaçait la photo par l'etat APRES
    la premiere mise a jour, et on perdait la trace du tout premier etat.
    """
    gestion = get_bases()["gestion"]
    cursor.execute(
        "IF OBJECT_ID('" + gestion + ".dbo." + TABLE_SAUVEGARDE + "', 'U') IS NULL "
        "SELECT * INTO " + gestion + ".dbo." + TABLE_SAUVEGARDE + " "
        "FROM " + gestion + ".dbo.Client;"
    )


# ---------------------------------------------------------------------------
# FONCTIONS PUBLIQUES DE LECTURE (aucune n'ecrit en base)
# ---------------------------------------------------------------------------

def calculer_cr():
    """
    Calcule la categorie de risque de chaque client SANS RIEN MODIFIER en
    base -- une simple lecture.

    Renvoie un DataFrame pandas a 4 colonnes :
        Third_Party_ID  -> identifiant du client
        Cat_Risq        -> categorie CALCULEE a partir du retard (0 a 4)
        Client_Risk_ID  -> categorie ACTUELLEMENT enregistree en base
        retard          -> le nombre de jours de retard (la donnee source)
    """
    bases = get_bases()
    conn = get_connection()
    cursor = conn.cursor()

    # f""" ... """ est une "f-string" (chaine formatee) : tout ce qui est
    # entre accolades {} a l'interieur est remplace par sa valeur Python.
    # {bases['gestion']} devient par exemple "GESTION31072026" au moment de
    # l'execution. C'est plus lisible que de "coller" des morceaux de texte
    # avec des +.
    requete = f"""
        SELECT
            c.Third_Party_ID,
            {CAS_CR} AS Cat_Risq,
            c.Client_Risk_ID,
            x.retard
        FROM {bases['gestion']}.dbo.Client c
        INNER JOIN {bases['entrepot_cr']}.dbo.clientx x
            ON c.Third_Party_ID = x.idclient
        {FILTRES_CR}
    """
    # "try / finally" garantit que le bloc finally s'execute TOUJOURS, que
    # la requete ait reussi ou qu'une erreur soit survenue. Ici, on veut
    # etre certain de toujours refermer le curseur et la connexion, meme en
    # cas de probleme -- une connexion oubliee ouverte finit par saturer le
    # serveur au bout de nombreuses executions.
    try:
        cursor.execute(requete)
        return _vers_dataframe(cursor)
    finally:
        cursor.close()
        conn.close()


def compter_retards_negatifs():
    """
    Compte combien de clients ont un retard NEGATIF -- le cas que le CASE
    ne couvre pas (voir le commentaire au-dessus de CAS_CR).

    A executer avant de decider si la regle doit etre completee. Si ce
    nombre vaut 0, la question ne se pose pas en pratique aujourd'hui, mais
    elle pourrait se reposer si de nouvelles donnees apparaissent.
    """
    bases = get_bases()
    conn = get_connection()
    cursor = conn.cursor()

    requete = f"""
        SELECT COUNT(*)
        FROM {bases['gestion']}.dbo.Client c
        INNER JOIN {bases['entrepot_cr']}.dbo.clientx x
            ON c.Third_Party_ID = x.idclient
        {FILTRES_CR}
          AND x.retard < 0
    """
    try:
        cursor.execute(requete)
        # fetchone() renvoie une ligne sous forme de tuple, meme s'il n'y a
        # qu'une seule valeur dedans (ex: (37,)). [0] prend cette valeur.
        return cursor.fetchone()[0]
    finally:
        cursor.close()
        conn.close()


def _requete_impacts(bases):
    """
    SQL partage entre l'apercu (lecture seule) et la mise a jour reelle :
    la liste des clients dont la categorie CALCULEE differe de la categorie
    ACTUELLE en base. C'est exactement la liste des clients qui seraient
    touches par un maj_cr.py.

    Cette fonction prend "bases" en parametre plutot que de rappeler
    get_bases() elle-meme : ca evite d'ouvrir une lecture du .env a chaque
    appel, et ca permet a l'appelant de reutiliser le meme dictionnaire
    "bases" pour plusieurs requetes d'affilee.
    """
    return f"""
        SELECT
            c.Third_Party_ID,
            c.Client_Risk_ID AS CR_Avant,
            {CAS_CR} AS CR_Apres,
            x.retard
        FROM {bases['gestion']}.dbo.Client c
        INNER JOIN {bases['entrepot_cr']}.dbo.clientx x
            ON c.Third_Party_ID = x.idclient
        {FILTRES_CR}
          AND c.Client_Risk_ID <> {CAS_CR}
        ORDER BY c.Third_Party_ID
    """


def get_impacts_a_appliquer():
    """
    Renvoie la liste des clients dont la categorie CHANGERAIT si on
    lancait la mise a jour maintenant. LECTURE SEULE : c'est cette fonction
    qui alimente l'apercu affiche en MODE_TEST, avant toute ecriture.
    """
    bases = get_bases()
    conn = get_connection()
    cursor = conn.cursor()

    try:
        cursor.execute(_requete_impacts(bases))
        return _vers_dataframe(cursor)
    finally:
        cursor.close()
        conn.close()


def get_clients_impactes():
    """
    Renvoie la liste des clients dont la categorie a REELLEMENT change en
    base, en comparant l'etat actuel a la photo de securite
    Client_Avant_MAJ_CR prise au debut du mois.

    Deux cas possibles :
        - la table de sauvegarde n'existe pas encore (avant le premier
          maj_cr.py du mois) -> on renvoie un DataFrame vide, c'est un etat
          normal, pas une erreur.
        - toute autre erreur (reseau, droits...) -> on la laisse remonter
          avec "raise", car elle NE DOIT PAS etre confondue avec "aucun
          client impacte".
    """
    bases = get_bases()
    gestion = bases["gestion"]

    conn = get_connection()
    cursor = conn.cursor()

    requete = f"""
        SELECT
            c.Third_Party_ID,
            t.Name,
            avant.Client_Risk_ID AS CR_Avant_MAJ,
            c.Client_Risk_ID     AS CR_Apres_MAJ
        FROM {gestion}.dbo.Client c
        INNER JOIN {gestion}.dbo.Third_Party_Index t
            ON c.Third_Party_ID = t.Third_Party_ID
        INNER JOIN {gestion}.dbo.{TABLE_SAUVEGARDE} avant
            ON c.Third_Party_ID = avant.Third_Party_ID
        WHERE avant.Client_Risk_ID <> c.Client_Risk_ID
        ORDER BY c.Third_Party_ID
    """
    try:
        cursor.execute(requete)
        return _vers_dataframe(cursor)
    except Exception as erreur:
        # On ne rattrape QUE le cas "table absente", identifie precisement
        # par _est_table_absente(). Toute autre erreur repart avec "raise"
        # (sans rien apres le mot raise, ca veut dire "relance l'erreur
        # qu'on vient d'attraper, telle quelle") -- elle remontera jusqu'a
        # l'appelant, qui devra la traiter ou plantera avec un message clair.
        if _est_table_absente(erreur):
            return pd.DataFrame(
                columns=["Third_Party_ID", "Name", "CR_Avant_MAJ", "CR_Apres_MAJ"]
            )
        raise
    finally:
        cursor.close()
        conn.close()


def get_historique_cr(limite=None):
    """
    Relit le journal Client_CR_Historique -- tous les changements de
    categorie, toutes origines et tous mois confondus.

    Parametre :
        limite -> si on precise un nombre, ne renvoie que les N lignes les
                  plus recentes. Si on ne precise rien (limite=None, la
                  valeur par defaut), renvoie tout l'historique.
    """
    bases = get_bases()
    conn = get_connection()
    cursor = conn.cursor()

    # Expression conditionnelle : si limite a ete fournie, on construit un
    # bout de SQL "TOP 20 " ; sinon on utilise une chaine vide.
    tete = "TOP " + str(int(limite)) + " " if limite else ""
    requete = (
        "SELECT " + tete + "Date_MAJ, Base_Source, Third_Party_ID, CR_Avant, "
        "CR_Apres, Origine, Utilisateur "
        "FROM " + bases["journal"] + ".dbo." + TABLE_JOURNAL + " "
        "ORDER BY Date_MAJ DESC, Id DESC"
    )
    try:
        cursor.execute(requete)
        return _vers_dataframe(cursor)
    except Exception as erreur:
        if _est_table_absente(erreur):
            # Meme logique que get_clients_impactes() : le journal n'a
            # peut-etre simplement jamais ete cree (avant la toute premiere
            # ecriture du projet). Ce n'est pas une erreur, juste un debut.
            return pd.DataFrame(
                columns=["Date_MAJ", "Base_Source", "Third_Party_ID",
                         "CR_Avant", "CR_Apres", "Origine", "Utilisateur"]
            )
        raise
    finally:
        cursor.close()
        conn.close()


# ---------------------------------------------------------------------------
# FONCTIONS PUBLIQUES D'ECRITURE (celles-ci MODIFIENT la base)
# ---------------------------------------------------------------------------

def appliquer_cr():
    """
    Applique REELLEMENT les nouvelles categories de risque en base.
    C'est la fonction la plus sensible du fichier : elle ecrit dans la
    table Client.

    Deroulement, dans une seule "transaction" SQL (un ensemble d'operations
    qui reussissent ou echouent TOUTES ENSEMBLE, jamais a moitie) :
        1. on s'assure que le journal existe
        2. on lit la liste des clients qui vont changer
        3. on prend la photo de securite (si pas deja fait ce mois-ci)
        4. on execute la mise a jour
        5. on ecrit le journal
        6. on valide (commit) -- ou on annule tout (rollback) en cas de probleme

    Renvoie un tuple (nombre de clients modifies, message d'erreur ou None).
    Un appelant fait alors :
        nb, erreur = appliquer_cr()
        if erreur: ... sinon ...
    C'est une facon courante en Python de renvoyer "soit un resultat, soit
    une erreur" sans avoir besoin d'un try/except cote appelant.
    """
    bases = get_bases()
    conn = get_connection()
    cursor = conn.cursor()

    requete_maj = f"""
        UPDATE c
        SET c.Client_Risk_ID = {CAS_CR}
        FROM {bases['gestion']}.dbo.Client c
        INNER JOIN {bases['entrepot_cr']}.dbo.clientx x
            ON c.Third_Party_ID = x.idclient
        {FILTRES_CR}
          AND c.Client_Risk_ID <> {CAS_CR}
    """

    try:
        # On cree le journal a part et on valide (commit) tout de suite :
        # ainsi, meme si la mise a jour plus bas echoue et declenche un
        # rollback, la table du journal, elle, reste creee pour la
        # prochaine fois.
        _assurer_journal(cursor)
        conn.commit()

        # On relit la liste des impacts JUSTE AVANT d'ecrire, pour etre sur
        # de compter exactement ce qu'on s'apprete a modifier -- plutot que
        # de faire confiance a cursor.rowcount apres l'UPDATE, qui avec
        # pymssql renvoie souvent -1 (un "je ne sais pas combien") apres ce
        # type de requete avec une jointure.
        cursor.execute(_requete_impacts(bases))
        # On transforme chaque ligne en tuple (l[0], l[1], l[2]) -- les 3
        # premieres colonnes de la requete : identifiant, avant, apres.
        impacts = [(l[0], l[1], l[2]) for l in cursor.fetchall()]

        if not impacts:
            # Rien a faire : pas d'erreur, mais 0 client modifie.
            return 0, None

        _sauvegarder_client(cursor)
        cursor.execute(requete_maj)
        _journaliser(cursor, impacts, ORIGINE_AUTO)

        # commit() valide DEFINITIVEMENT toutes les operations depuis le
        # debut du bloc try. Sans cet appel, aucune des modifications
        # n'est reellement enregistree en base -- elles restent "en
        # attente" dans la transaction.
        conn.commit()
        return len(impacts), None

    except Exception as erreur:
        # rollback() annule TOUT ce qui a ete fait depuis le dernier
        # commit() : si l'UPDATE a reussi mais que _journaliser() plante
        # juste apres, on ne veut surtout pas se retrouver avec des
        # categories modifiees mais aucune trace dans le journal. Soit tout
        # reussit, soit rien ne change.
        conn.rollback()
        return 0, str(erreur)

    finally:
        # finally s'execute que le bloc try ait reussi ou echoue : la
        # connexion est TOUJOURS refermee.
        cursor.close()
        conn.close()


def controler_derogations(derogations):
    """
    Verifie qu'un fichier de derogations envoye par la DRC est exploitable,
    SANS RIEN ECRIRE en base. C'est la premiere etape d'un processus a
    double validation : on controle et on montre un apercu, et seulement
    ENSUITE, si l'utilisateur confirme, appliquer_derogations() ecrit
    reellement.

    Parametre :
        derogations -> un DataFrame pandas lu depuis le fichier Excel
                        envoye par la DRC (colonnes attendues :
                        Third_Party_ID, CR_Derogation).

    Renvoie un tuple (erreurs, apercu) :
        - fichier invalide : (liste de messages d'erreur, None)
        - fichier valide   : ([], DataFrame enrichi d'une colonne CR_Actuel)
    """
    erreurs = []  # liste vide au depart, on y ajoute un message par probleme trouve

    # --- Controle 0 : le fichier contient-il au moins une ligne ? ---
    # "len(derogations)" donne le nombre de lignes d'un DataFrame. Sans ce
    # controle, un fichier vide provoquait plus loin un morceau de SQL
    # invalide "IN ()" -- une erreur SQL brute et peu comprehensible pour
    # quelqu'un qui n'a fait qu'envoyer un fichier vide par erreur.
    if derogations is None or len(derogations) == 0:
        return ["Fichier vide : aucune derogation a traiter."], None

    # --- Controle 1 : les colonnes attendues sont-elles presentes ? ---
    # derogations.columns est la liste des noms de colonnes du DataFrame.
    if "Third_Party_ID" not in derogations.columns:
        erreurs.append("Colonne 'Third_Party_ID' absente.")
    if "CR_Derogation" not in derogations.columns:
        erreurs.append("Colonne 'CR_Derogation' absente.")
    if erreurs:
        # On s'arrete tout de suite : les controles suivants supposent que
        # ces colonnes existent, ils planteraient sinon.
        return erreurs, None

    # --- Controle 2 : les deux colonnes sont-elles bien numeriques ? ---
    # .copy() cree une copie independante du DataFrame recu en parametre :
    # on modifie cette copie ("travail") sans jamais toucher au DataFrame
    # d'origine que l'appelant nous a passe. C'est une bonne habitude :
    # une fonction ne devrait pas modifier discretement ce qu'on lui donne.
    travail = derogations.copy()

    # pd.to_numeric(colonne, errors="coerce") essaie de convertir chaque
    # valeur de la colonne en nombre. Tout ce qui n'y arrive pas (texte,
    # cellule vide...) devient NaN ("Not a Number", l'equivalent pandas de
    # "valeur manquante"), au lieu de faire planter tout le programme.
    travail["Third_Party_ID"] = pd.to_numeric(travail["Third_Party_ID"], errors="coerce")
    travail["CR_Derogation"] = pd.to_numeric(travail["CR_Derogation"], errors="coerce")

    # .isna() renvoie une colonne de True/False, True la ou la valeur est
    # NaN. Le "|" (barre verticale) est un "ou" logique applique ligne par
    # ligne sur tout le DataFrame -- on garde les lignes ou AU MOINS une
    # des deux colonnes est invalide.
    non_numeriques = travail[
        travail["Third_Party_ID"].isna() | travail["CR_Derogation"].isna()
    ]
    if len(non_numeriques) > 0:
        erreurs.append(
            str(len(non_numeriques)) + " ligne(s) avec une valeur non numerique "
            "ou vide (identifiant ou categorie)."
        )
        return erreurs, None

    # Une fois qu'on sait que toutes les valeurs sont numeriques, on peut
    # les convertir en entiers (sans virgule) sans risque.
    travail["Third_Party_ID"] = travail["Third_Party_ID"].astype(int)
    travail["CR_Derogation"] = travail["CR_Derogation"].astype(int)

    # --- Controle 3 : les categories demandees sont-elles valides (0 a 5) ? ---
    hors_bornes = travail[
        (travail["CR_Derogation"] < 0) | (travail["CR_Derogation"] > 5)
    ]
    if len(hors_bornes) > 0:
        erreurs.append(str(len(hors_bornes)) + " categorie(s) hors bornes (0-5).")

    # --- Controle 4 : un meme client n'apparait-il pas deux fois ? ---
    # .duplicated() renvoie True pour chaque ligne qui repete une valeur
    # deja vue plus haut dans la colonne (la premiere occurrence reste
    # False, seules les repetitions suivantes deviennent True).
    doublons = travail[travail["Third_Party_ID"].duplicated()]
    if len(doublons) > 0:
        erreurs.append(str(len(doublons)) + " client(s) en double.")

    if erreurs:
        return erreurs, None

    # --- Controle 5 : les clients existent-ils vraiment en base ? ---
    # Sans ce controle, un identifiant errone dans le fichier Excel
    # modifierait 0 ligne EN SILENCE lors de l'UPDATE (aucune ligne ne
    # correspondrait au WHERE), et personne ne s'en apercevrait.
    bases = get_bases()
    conn = get_connection()
    cursor = conn.cursor()

    # .tolist() transforme une colonne pandas en simple liste Python.
    ids = travail["Third_Party_ID"].tolist()
    # On construit "%s,%s,%s,..." -- un espace reserve par identifiant --
    # car un IN (...) SQL a besoin d'autant de %s que de valeurs, et ce
    # nombre varie selon le fichier recu.
    placeholders = ",".join(["%s"] * len(ids))

    try:
        cursor.execute(
            "SELECT Third_Party_ID, Client_Risk_ID "
            "FROM " + bases["gestion"] + ".dbo.Client "
            "WHERE Third_Party_ID IN (" + placeholders + ")",
            tuple(ids),
        )
        # On construit un dictionnaire {identifiant: categorie_actuelle} a
        # partir des lignes recues, avec une comprehension de dictionnaire
        # (meme principe que la comprehension de liste vue plus haut, mais
        # qui produit des paires cle: valeur au lieu d'une simple liste).
        actuels = {ligne[0]: ligne[1] for ligne in cursor.fetchall()}
    finally:
        cursor.close()
        conn.close()

    # Liste des identifiants demandes qui n'ont PAS ete trouves en base :
    # "i for i in ids if i not in actuels" veut dire "parcours ids, et ne
    # garde que les i qui ne sont PAS une cle du dictionnaire actuels".
    introuvables = [i for i in ids if i not in actuels]
    if introuvables:
        erreurs.append("Clients introuvables en base : " + str(introuvables))
        return erreurs, None

    # --- Tout est valide : on prepare l'apercu "avant -> apres" ---
    # .map(actuels) remplace chaque Third_Party_ID par sa valeur actuelle
    # trouvee dans le dictionnaire "actuels" -- ca permet a l'appelant de
    # voir immediatement le changement (CR_Actuel vs CR_Derogation) avant
    # de confirmer.
    travail["CR_Actuel"] = travail["Third_Party_ID"].map(actuels)
    return [], travail


def appliquer_derogations(derogations, utilisateur: str | None = None):
    """
    Applique REELLEMENT les derogations en base. ECRITURE.
    A appeler UNIQUEMENT apres un controler_derogations() qui n'a renvoye
    aucune erreur -- l'apercu recu en parametre doit donc deja contenir la
    colonne CR_Actuel ajoutee par cette fonction.

    'utilisateur' : identite a journaliser (voir _journaliser ci-dessus).
    Le dashboard web DOIT la fournir explicitement (l'identite LDAP de la
    personne connectee) -- sans ce parametre, le journal attribuerait
    l'ecriture au compte technique qui fait tourner Streamlit, pas a la
    personne DRC qui a reellement soumis le fichier.

    Renvoie (nombre de clients reellement modifies, message d'erreur ou
    None). Les lignes ou la derogation demandee est identique a la valeur
    deja en base sont ignorees : ni ecriture, ni entree de journal inutile.
    """
    bases = get_bases()
    conn = get_connection()
    cursor = conn.cursor()

    requete = (
        "UPDATE " + bases["gestion"] + ".dbo.Client "
        "SET Client_Risk_ID = %s WHERE Third_Party_ID = %s"
    )

    try:
        _assurer_journal(cursor)
        conn.commit()

        changements = []
        # .iterrows() parcourt le DataFrame ligne par ligne. A chaque tour
        # de boucle, on recoit l'index de la ligne (ignore ici avec "_",
        # convention pour "je recois cette valeur mais je ne m'en sers
        # pas") et la ligne elle-meme.
        for _, ligne in derogations.iterrows():
            avant = ligne.get("CR_Actuel")
            apres = int(ligne["CR_Derogation"])
            identifiant = int(ligne["Third_Party_ID"])

            # Si la derogation demandee est deja la valeur actuelle, pas la
            # peine d'ecrire une ligne inutile en base ni au journal.
            if avant is not None and int(avant) == apres:
                continue  # "continue" saute directement au tour de boucle suivant

            cursor.execute(requete, (apres, identifiant))
            changements.append((identifiant, avant, apres))

        _journaliser(cursor, changements, ORIGINE_DEROGATION, utilisateur)

        conn.commit()
        return len(changements), None

    except Exception as erreur:
        conn.rollback()
        return 0, str(erreur)

    finally:
        cursor.close()
        conn.close()
