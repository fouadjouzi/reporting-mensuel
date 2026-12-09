"""
verifier_droits_sql.py
----------------------
Verifie, en LECTURE SEULE, que le compte SQL du .env a les droits dont la fin
de mois automatique a besoin pour restaurer les bases du mois.
Ne modifie rien, ne cree rien.

Lancement, depuis la racine du projet :
    venv\\Scripts\\python.exe verifier_droits_sql.py
"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from backend.connexion_sqlserver import get_connection

conn = get_connection()
cur = conn.cursor()

# Une seule requete, quatre informations :
#   SUSER_NAME()          -> le compte SQL utilise (celui du .env)
#   IS_SRVROLEMEMBER(...) -> 1 si le compte a ce role sur le serveur
#   HAS_PERMS_BY_NAME     -> 1 si le compte peut lire l'historique des sauvegardes
cur.execute("""
    SELECT SUSER_NAME(),
           IS_SRVROLEMEMBER('dbcreator'),
           IS_SRVROLEMEMBER('sysadmin'),
           HAS_PERMS_BY_NAME('msdb.dbo.backupset', 'OBJECT', 'SELECT')
""")
compte, dbcreator, sysadmin, lecture_msdb = cur.fetchone()
conn.close()

peut_restaurer = (dbcreator == 1) or (sysadmin == 1)

print()
print(f"Compte SQL utilise                     : {compte}")
print(f"Peut creer / restaurer des bases       : {'OUI' if peut_restaurer else 'NON'}"
      f"   (dbcreator={dbcreator}, sysadmin={sysadmin})")
print(f"Peut lire l'historique des sauvegardes : {'OUI' if lecture_msdb == 1 else 'NON'}")
print()
if peut_restaurer and lecture_msdb == 1:
    print("=> TOUT EST BON : la restauration automatique pourra se faire.")
else:
    print("=> A DEMANDER AU DBA pour ce compte :")
    if not peut_restaurer:
        print("   - le role serveur 'dbcreator' (creer / restaurer des bases)")
    if lecture_msdb != 1:
        print("   - la lecture de msdb.dbo.backupset et msdb.dbo.backupmediafamily")
input("\nAppuyer sur Entree pour fermer...")
