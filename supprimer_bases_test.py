"""
supprimer_bases_test.py
-----------------------
Supprime les bases de TEST creees par la fin de mois en mode test
(ex. GESTION092026t et ENTREPOT092026t), pour liberer la place sur M: du serveur SQL Server.

SECURITE :
  - ne propose QUE les bases dont le nom est exactement
    GESTION<MM><AAAA><suffixe> ou ENTREPOT<MM><AAAA><suffixe>  (suffixe par defaut : t) ;
    une vraie base (GESTION092026, ENTREPOT, Gestion, pygestion...) ne peut pas correspondre ;
  - affiche la liste et demande de taper OUI avant toute suppression ;
  - ne coupe aucune connexion : si une base est encore utilisee, sa suppression
    echoue proprement et on le dit.

Lancement, depuis la racine du projet :
    venv\\Scripts\\python.exe supprimer_bases_test.py          (suffixe t)
    venv\\Scripts\\python.exe supprimer_bases_test.py n1       (autre suffixe)
"""
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from backend.connexion_sqlserver import get_connection

suffixe = sys.argv[1] if len(sys.argv) > 1 else "t"
if not re.fullmatch(r"[a-z0-9]{1,5}", suffixe):
    sys.exit("Suffixe invalide (lettres minuscules ou chiffres, 5 caracteres maximum).")

# Nom exact attendu : GESTION ou ENTREPOT, puis mois (01-12), annee (20xx), puis le suffixe.
modele = re.compile(r"^(GESTION|ENTREPOT)(0[1-9]|1[0-2])20\d\d" + re.escape(suffixe) + r"$")

conn = get_connection()
conn.autocommit(True)          # DROP DATABASE est interdit dans une transaction
cur = conn.cursor()
cur.execute("SELECT name FROM sys.databases ORDER BY name")
bases = [nom for (nom,) in cur.fetchall() if modele.match(nom)]

if not bases:
    print(f"Aucune base de test avec le suffixe '{suffixe}' : rien a supprimer.")
    conn.close()
    input("\nAppuyer sur Entree pour fermer...")
    sys.exit(0)

print("Bases de TEST trouvees :")
for nom in bases:
    print("   -", nom)
reponse = input("\nTaper OUI pour les supprimer definitivement : ").strip()
if reponse != "OUI":
    print("Annule : rien n'a ete supprime.")
    conn.close()
    input("\nAppuyer sur Entree pour fermer...")
    sys.exit(0)

for nom in bases:
    try:
        cur.execute(f"DROP DATABASE [{nom}]")
        print(f"   {nom} : supprimee")
    except Exception as erreur:
        print(f"   {nom} : NON supprimee ({erreur})")
conn.close()
input("\nAppuyer sur Entree pour fermer...")
