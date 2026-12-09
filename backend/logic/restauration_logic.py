"""
restauration_logic.py
----------------------
Etapes 0 et 1 de la fin de mois :
  0. trouver les sauvegardes AUTOMATIQUES du dernier jour du mois
     (Gestion ~22h00, ENTREPOT ~23h00) dans l'historique msdb du serveur SQL Server ;
  1. les restaurer sous GESTIONmmaaaa / ENTREPOTmmaaaa (+ suffixe eventuel).

Le mois a traiter et le suffixe suivent EXACTEMENT les memes regles que
get_bases() dans config.py (date de reference + SUFFIXE_BASES) : les bases
creees ici sont donc celles que le reste du code lira ensuite.

Aucun print ici. Convention du projet : (resultat, erreur).

SECURITE :
  - jamais d'option REPLACE : si la base cible existe deja, on refuse ;
  - MOVE systematique vers des fichiers NEUFS : les fichiers de
    production (Gestion.mdf, ENTREPOT.mdf...) ne sont jamais vises ;
  - mode_test=True par defaut : on renvoie les commandes sans les executer.
"""

import calendar
import datetime
import ntpath
import os

from backend.config import get_date_reference, get_suffixe_bases
from backend.connexion_sqlserver import get_connection

DOSSIER_DATA = r"M:\SQLDATA"

# Les .bak sont deplaces apres coup hors de leur dossier d'origine (celui que
# msdb a memorise, ex. C:\Backup\ENTREPOT). On les cherche alors, sous le MEME
# nom de fichier, dans ces dossiers du serveur SQL Server. Surchargeable dans le .env :
#   DOSSIERS_BAK_SECOURS=D:\Sauvegardes\ENTREPOT;D:\Sauvegardes\GESTION
DOSSIERS_BAK_SECOURS = [d.strip() for d in os.getenv(
    "DOSSIERS_BAK_SECOURS",
    r"D:\Sauvegardes\ENTREPOT;D:\Sauvegardes\GESTION").split(";") if d.strip()]

# Base source -> prefixe du nom restaure, et (nom logique, modele de fichier).
# Convention des restaurations manuelles :
# GESTION092026 -> M:\SQLDATA\Gestion092026.mdf + Gestion_log092026.ldf
BASES = {
    "Gestion": {
        "prefixe": "GESTION",
        "fichiers": [("GESTION",     "Gestion{suffixe}.mdf"),
                     ("GESTION_log", "Gestion_log{suffixe}.ldf")],
    },
    "ENTREPOT": {
        "prefixe": "ENTREPOT",
        "fichiers": [("entrepot_donnees", "ENTREPOT{suffixe}.mdf"),
                     ("entrepot_journal",  "ENTREPOT{suffixe}.ldf")],
    },
}


def mois_a_traiter():
    """(annee, mois) du dernier mois clos, d'apres la date de reference.
    Le 01/11/2026 (reel ou simule) -> (2026, 10)."""
    veille_du_1er = get_date_reference().replace(day=1) - datetime.timedelta(days=1)
    return veille_du_1er.year, veille_du_1er.month


def dernier_jour(annee, mois):
    """Dernier jour calendaire du mois (ex. 2026, 9 -> 30/09/2026)."""
    return datetime.date(annee, mois, calendar.monthrange(annee, mois)[1])


def trouver_sauvegardes(annee, mois):
    """
    LECTURE SEULE. Renvoie {"Gestion": (fin_sauvegarde, chemin_bak),
    "ENTREPOT": (...)} pour les sauvegardes AUTOMATIQUES (nom contenant
    _backup_) du dernier jour du mois. Une base absente du dictionnaire
    signifie : aucune sauvegarde automatique trouvee ce jour-la.
    """
    jour = dernier_jour(annee, mois)
    debut = datetime.datetime(jour.year, jour.month, jour.day)
    fin = debut + datetime.timedelta(days=1)

    # %% : pymssql utilise % pour ses parametres, il faut donc doubler les
    # % du LIKE pour qu'ils arrivent tels quels a SQL Server.
    requete = """
        SELECT x.database_name, x.backup_finish_date, x.physical_device_name
        FROM (
            SELECT bs.database_name, bs.backup_finish_date,
                   bmf.physical_device_name,
                   ROW_NUMBER() OVER (PARTITION BY bs.database_name
                                      ORDER BY bs.backup_finish_date DESC) AS rang
            FROM msdb.dbo.backupset bs
            JOIN msdb.dbo.backupmediafamily bmf
              ON bmf.media_set_id = bs.media_set_id
            WHERE bs.database_name IN ('Gestion', 'ENTREPOT')
              AND bs.type = 'D'
              AND bs.backup_finish_date >= %s
              AND bs.backup_finish_date <  %s
              AND bmf.physical_device_name LIKE '%%[_]backup[_]%%'
        ) x
        WHERE x.rang = 1
    """
    conn = get_connection()
    cursor = conn.cursor()
    try:
        cursor.execute(requete, (debut, fin))
        resultat = {}
        for nom_base, fin_sauvegarde, chemin in cursor.fetchall():
            for cle in BASES:
                if cle.lower() == nom_base.lower():
                    resultat[cle] = (fin_sauvegarde, chemin)
        return resultat
    finally:
        cursor.close()
        conn.close()


def _fichier_existe(cursor, chemin):
    """True / False si le serveur SQL Server voit le fichier ; None si on ne peut pas le
    verifier (droits sur xp_fileexist) -- dans ce cas on laisse RESTORE juger."""
    try:
        cursor.execute("EXEC master.dbo.xp_fileexist %s", (chemin,))
        return cursor.fetchone()[0] == 1
    except Exception:
        return None


def localiser_sauvegardes(sauvegardes):
    """
    LECTURE SEULE. Pour chaque .bak trouve dans msdb, verifie qu'il existe
    encore a son emplacement d'origine ; sinon le cherche (meme nom) dans
    DOSSIERS_BAK_SECOURS. Renvoie (sauvegardes_avec_chemin_reel, absents).
    absents = liste de messages pour les .bak introuvables partout.
    """
    corrigees, absents = {}, []
    conn = get_connection()
    cursor = conn.cursor()
    try:
        for base, (fin_sauvegarde, chemin) in sauvegardes.items():
            if _fichier_existe(cursor, chemin) is not False:
                corrigees[base] = (fin_sauvegarde, chemin)
                continue
            nom = ntpath.basename(chemin)
            for dossier in DOSSIERS_BAK_SECOURS:
                candidat = ntpath.join(dossier, nom)
                if _fichier_existe(cursor, candidat):
                    corrigees[base] = (fin_sauvegarde, candidat)
                    break
            else:
                absents.append(f"{base} : {nom} introuvable (ni dans {ntpath.dirname(chemin)}, "
                               f"ni dans {' ; '.join(DOSSIERS_BAK_SECOURS)})")
        return corrigees, absents
    finally:
        cursor.close()
        conn.close()


def construire_commandes_restore(annee, mois, sauvegardes, suffixe=None):
    """
    Construit les commandes RESTORE, sans rien executer.
    suffixe : par defaut "mmaaaa" + SUFFIXE_BASES (ex. "092026" ou "092026t").
    Renvoie une liste de (nom_base_cible, commande_sql).
    """
    suffixe = suffixe or f"{mois:02d}{annee}{get_suffixe_bases()}"
    commandes = []
    for base_source, config in BASES.items():
        _, chemin_bak = sauvegardes[base_source]
        cible = config["prefixe"] + suffixe
        moves = ",\n     ".join(
            f"MOVE N'{logique}' TO N'{DOSSIER_DATA}\\{modele.format(suffixe=suffixe)}'"
            for logique, modele in config["fichiers"]
        )
        sql = (f"RESTORE DATABASE [{cible}]\n"
               f"FROM DISK = N'{chemin_bak}'\n"
               f"WITH {moves};")
        commandes.append((cible, sql))
    return commandes


def restaurer_bases(annee=None, mois=None, suffixe=None, mode_test=True):
    """
    ECRITURE (cree des bases), sauf si mode_test=True.
    Sans annee/mois : le dernier mois clos d'apres la date de reference.
    Renvoie (compte_rendu, erreur). En mode test, compte_rendu contient les
    commandes qui SERAIENT executees.
    """
    if annee is None or mois is None:
        annee, mois = mois_a_traiter()

    sauvegardes = trouver_sauvegardes(annee, mois)
    manquantes = [b for b in BASES if b not in sauvegardes]
    if manquantes:
        return None, (f"Sauvegarde automatique introuvable le "
                      f"{dernier_jour(annee, mois):%d/%m/%Y} pour : {manquantes}")

    # Verifie AVANT toute restauration que les deux .bak sont lisibles : sinon
    # on refuse tout, pour ne jamais laisser une base restauree sur deux.
    sauvegardes, absents = localiser_sauvegardes(sauvegardes)
    if absents:
        return None, "Fichier(s) .bak introuvable(s) -> rien restaure : " + " | ".join(absents)

    commandes = construire_commandes_restore(annee, mois, sauvegardes, suffixe)
    compte_rendu = {"annee": annee, "mois": mois,
                    "sauvegardes": sauvegardes, "commandes": commandes}
    if mode_test:
        return compte_rendu, None

    conn = get_connection()
    # RESTORE est interdit dans une transaction : autocommit obligatoire.
    conn.autocommit(True)
    cursor = conn.cursor()
    try:
        for cible, _ in commandes:
            cursor.execute("SELECT COUNT(*) FROM sys.databases WHERE name = %s", (cible,))
            if cursor.fetchone()[0]:
                return compte_rendu, (f"La base {cible} existe deja : restauration "
                                      f"refusee (jamais d'ecrasement).")
        for _, sql in commandes:
            cursor.execute(sql)
            while cursor.nextset():   # consomme les messages du RESTORE
                pass
        return compte_rendu, None
    except Exception as erreur:
        return compte_rendu, str(erreur)
    finally:
        cursor.close()
        conn.close()
