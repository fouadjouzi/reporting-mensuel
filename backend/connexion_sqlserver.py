"""
connexion_sqlserver.py
-----------------
Role de ce fichier : ouvrir une connexion au serveur SQL Server, et
seulement ca. C'est la seule fonction de ce fichier -- il ne fait aucun
calcul, aucune requete metier. On dit que ce fichier a une "responsabilite
unique" : si un jour on change de librairie de connexion (par exemple
pyodbc au lieu de pymssql), c'est le SEUL fichier a modifier.

pymssql est une bibliotheque externe (dans requirements.txt) qui sait
parler le protocole de SQL Server depuis Python.
"""

import pymssql

# Import "absolu" : on part de la racine du projet (backend) et on descend.
# C'est ce qui permet a Python de retrouver config.py quel que soit
# l'endroit d'ou ce fichier-ci est lui-meme importe.
from backend.config import get_sql203_config


def get_connection():
    """
    Ouvre une connexion au serveur SQL Server et la renvoie a qui l'appelle.

    Une "connexion" est un objet qui represente une session ouverte avec la
    base de donnees -- un peu comme un appel telephonique en cours. Tant
    qu'elle est ouverte, on peut envoyer des requetes SQL a travers elle.
    Il faut penser a la refermer avec conn.close() quand on a fini, sinon
    on laisse une session ouverte inutilement sur le serveur.

    "def get_connection():" -> on definit une fonction qui ne prend aucun
    parametre (les parentheses sont vides). Elle va chercher elle-meme sa
    configuration via get_sql203_config(), l'appelant n'a rien a fournir.
    """
    # cfg est un dictionnaire (voir config.py) : cfg["server"] recupere la
    # valeur associee a la cle "server".
    cfg = get_sql203_config()

    # pymssql.connect(...) est la fonction de la bibliotheque qui ouvre
    # reellement la connexion reseau. On lui passe les parametres nommes
    # (server=..., user=..., etc.) plutot que dans un ordre fixe : c'est
    # plus lisible et on ne risque pas de se tromper d'ordre.
    #
    # "return" renvoie l'objet connexion cree a la fonction ou au script qui
    # a appele get_connection(). C'est ce que va utiliser cr_logic.py pour
    # executer ses requetes.
    return pymssql.connect(
        server=cfg["server"],
        user=cfg["user"],
        password=cfg["password"],
        database=cfg["database"],
        port=cfg["port"],
        tds_version=cfg["tds_version"],
    )


# ---------------------------------------------------------------------------
# Le bloc ci-dessous ne s'execute QUE si on lance ce fichier directement
# (python -m backend.connexion_sqlserver), pas quand un autre fichier fait
# "from backend.connexion_sqlserver import get_connection".
#
# __name__ est une variable automatique que Python donne a chaque fichier.
# Elle vaut "__main__" uniquement pour le fichier lance en premier, celui
# qu'on a tape dans le terminal. Cette convention permet d'avoir a la fois
# un fichier reutilisable (la fonction get_connection) ET un petit test
# manuel integre dans le meme fichier.
# ---------------------------------------------------------------------------
if __name__ == "__main__":
    print("Tentative de connexion au serveur SQL Server (pymssql)...")

    # try / except : on tente d'executer le bloc "try", et si une erreur
    # (une "exception" en vocabulaire Python) survient a l'interieur, on
    # l'attrape dans le bloc "except" au lieu de laisser le programme
    # planter brutalement avec un message technique illisible.
    try:
        conn = get_connection()
        cursor = conn.cursor()

        # cursor.execute(...) envoie une requete SQL au serveur.
        cursor.execute("SELECT @@VERSION;")
        # fetchone() recupere UNE ligne de resultat. [0] prend la premiere
        # colonne de cette ligne (ici il n'y en a qu'une).
        version = cursor.fetchone()[0]

        print("Connexion reussie.")
        # [:60] = tranche de texte : on garde seulement les 60 premiers
        # caracteres, pour ne pas afficher un pave de texte trop long.
        print("Version du serveur :", version[:60], "...")

        # On referme proprement ce qu'on a ouvert, dans l'ordre inverse :
        # d'abord le curseur, puis la connexion.
        cursor.close()
        conn.close()

    except Exception as erreur:
        # "Exception" attrape ici TOUTE erreur possible (probleme reseau,
        # mauvais mot de passe, serveur eteint...). "as erreur" donne un nom
        # a l'erreur attrapee pour pouvoir l'afficher juste apres.
        print("Echec de connexion.")
        print("Detail de l'erreur :", erreur)
