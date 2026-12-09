"""
config.py
---------
Role de ce fichier : lire le fichier .env et le transformer en dictionnaires
Python faciles a utiliser dans le reste du projet.

POURQUOI CE FICHIER EXISTE A PART :
Sans lui, chaque script qui a besoin de se connecter au serveur SQL Server devrait ecrire
en dur l'adresse du serveur, le mot de passe, etc. Le jour ou le mot de passe
change, il faudrait le changer dans 10 fichiers differents, et on est sur
d'en oublier un. En centralisant ici, on ne le change qu'a un seul endroit :
le fichier .env (qui n'est meme pas un fichier Python, juste du texte).

C'est un principe general en programmation : "ne pas se repeter"
(en anglais on dit DRY, "Don't Repeat Yourself"). Des qu'une information
existe a plusieurs endroits dans le code, c'est un risque d'incoherence.
"""

# "import" = on charge du code ecrit par quelqu'un d'autre pour pouvoir
# l'utiliser ici. os et pathlib font partie de la bibliotheque standard de
# Python (deja installee avec Python, pas besoin de pip install).
import datetime
import os
from pathlib import Path

# dotenv, lui, est une bibliotheque EXTERNE (installee via pip, elle est
# dans requirements.txt). Elle sait lire un fichier .env et charger son
# contenu dans les "variables d'environnement" du systeme -- un espace de
# stockage cle/valeur que tout programme lancé peut lire avec os.getenv().
from dotenv import load_dotenv


# ---------------------------------------------------------------------------
# TROUVER LE FICHIER .env
# ---------------------------------------------------------------------------
# __file__ est une variable automatiquement fournie par Python : elle contient
# le chemin du fichier dans lequel on ecrit (ici, config.py).
#
# Path(__file__) transforme ce texte en objet "Path", qui sait naviguer dans
# les dossiers sans qu'on ait a manipuler des barres obliques a la main
# (utile car Windows utilise \ et Linux/Mac utilisent /).
#
# .resolve() transforme un chemin relatif ("./config.py") en chemin absolu
# complet (ex: "C:\projets\reporting-mensuel\backend\config.py"). C'est plus fiable.
#
# .parent monte d'un niveau dans l'arborescence, comme "cd .." dans un
# terminal. On l'utilise deux fois pour partir de "backend/config.py"
# et arriver a la racine du projet :
#     backend/config.py
#         .parent       -> backend/
#         .parent.parent -> racine du projet (la ou vit le .env)
RACINE = Path(__file__).resolve().parent.parent
CHEMIN_ENV = RACINE / ".env"  # le "/" entre deux Path les combine en chemin

# Cette ligne lit le fichier .env et charge chaque "CLE=valeur" qu'il
# contient dans l'environnement du programme.
load_dotenv(CHEMIN_ENV)


def _lire(nom, defaut=None):
    """
    Lit UNE variable du .env et la renvoie.

    Convention Python : un nom de fonction qui commence par "_" (underscore)
    signale "usage interne a ce fichier, pas prevu pour etre importe
    ailleurs". Ce n'est pas impose par le langage, juste une convention que
    les autres developpeurs comprennent.

    Parametres (les valeurs entre parentheses quand on appelle la fonction) :
        nom    -> le nom de la variable a lire, ex "SQLSERVER_SERVER"
        defaut -> une valeur a utiliser si la variable n'est pas dans le
                  .env. Si on ne precise rien, defaut vaut None.

    os.getenv(nom, defaut) va chercher "nom" dans l'environnement. S'il ne
    le trouve pas, il renvoie "defaut" au lieu de planter.
    """
    valeur = os.getenv(nom, defaut)

    # "if valeur is None" verifie si la variable etait totalement absente.
    # "or str(valeur).strip() == ''" verifie en plus qu'elle n'est pas une
    # chaine vide (par exemple SQLSERVER_PASSWORD= sans rien apres le signe =).
    # .strip() enleve les espaces au debut/a la fin, au cas ou.
    if valeur is None or str(valeur).strip() == "":
        # "raise" declenche volontairement une erreur : le programme
        # s'arrete ICI avec un message clair, plutot que de continuer avec
        # une valeur invalide et planter plus loin de facon incomprehensible
        # (typiquement "None.dbo.Client" dans une requete SQL).
        #
        # RuntimeError est un type d'erreur generique fourni par Python.
        # Le message qu'on lui donne s'affichera a l'ecran.
        raise RuntimeError(
            "Variable '" + nom + "' absente ou vide dans " + str(CHEMIN_ENV)
        )

    # str(...) garantit qu'on renvoie toujours du texte, meme si quelqu'un
    # a mis un nombre par erreur dans le .env.
    return str(valeur).strip()


def _lire_booleen(nom, defaut="true"):
    """
    Lit une variable et la convertit en True/False Python.

    Un fichier .env ne connait que du texte : on ne peut pas y ecrire
    "True" comme type Python, seulement le texte "true". Cette fonction
    fait la conversion : elle lit le texte, le met en minuscules, et
    regarde s'il correspond a une des facons courantes d'ecrire "oui".
    """
    texte = _lire(nom, defaut).lower()  # .lower() -> tout en minuscules
    # "in" verifie si texte fait partie de cette liste de valeurs acceptees.
    return texte in ("1", "true", "vrai", "oui", "yes", "on")


def get_sql203_config():
    """
    Renvoie un dictionnaire avec tout ce qu'il faut pour se connecter au serveur SQL Server.

    Un dictionnaire Python (type dict) est une collection de paires
    cle: valeur, comme un annuaire ou "server" pointe vers l'adresse du
    serveur. On y accede ensuite par cfg["server"] ailleurs dans le code.
    C'est plus lisible que de se souvenir "le 3eme element d'une liste".
    """
    return {
        "server": _lire("SQLSERVER_SERVER"),
        "database": _lire("SQLSERVER_DATABASE"),
        # int(...) convertit le texte lu ("1433") en nombre entier Python,
        # car pymssql attend un nombre pour le parametre port, pas du texte.
        "port": int(_lire("SQLSERVER_PORT", "1433")),
        "user": _lire("SQLSERVER_USER"),
        "password": _lire("SQLSERVER_PASSWORD"),
        # tds_version="7.0" force un protocole compatible avec le
        # SQL Server 2008 R2 du serveur SQL Server (les versions plus recentes du protocole
        # ne sont pas comprises par un serveur aussi ancien).
        "tds_version": _lire("SQLSERVER_TDS_VERSION", "7.0"),
    }


def get_date_reference():
    """
    Date du jour utilisee pour tous les calculs de mois.

    En production : la date reelle du serveur.
    En test : si la variable DATE_SIMULEE (format AAAA-MM-JJ) est definie,
    on fait « comme si » on etait a cette date. Seul NOTRE code la voit :
    l'horloge du serveur n'est jamais modifiee.
    """
    valeur = os.getenv("DATE_SIMULEE", "").strip()
    if valeur:
        return datetime.date.fromisoformat(valeur)
    return datetime.date.today()


def get_suffixe_bases():
    """
    Suffixe ajoute aux noms de bases CALCULES (valeur AUTO).
    Vide en production ; 't' pour travailler sur des bases de test
    (GESTION092026t...) sans jamais toucher aux vraies bases du mois.
    """
    return os.getenv("SUFFIXE_BASES", "").strip()


def _dernier_mois_clos():
    """(annee, mois) du dernier mois termine, d'apres la date de reference."""
    dernier_jour = get_date_reference().replace(day=1) - datetime.timedelta(days=1)
    return dernier_jour.year, dernier_jour.month


def _resoudre_base(variable, prefixe, mois_avant=False, defaut=None):
    """
    Lit une variable du .env. Si elle vaut AUTO, calcule le nom de la base
    restauree du dernier mois clos (ou du mois d'avant si mois_avant=True),
    suffixe compris. Sinon, renvoie le nom ecrit tel quel.

    'defaut' (AJOUTE le 22/10/2026, v2) : valeur prise si la variable est
    absente du .env. Sert a BASE_ENTREPOT_CR, nouvelle variable : un ancien .env
    qui ne la contient pas continue de fonctionner (AUTO).
    """
    valeur = _lire(variable, defaut)
    if valeur.upper() != "AUTO":
        return valeur
    annee, mois = _dernier_mois_clos()
    if mois_avant:
        annee, mois = (annee - 1, 12) if mois == 1 else (annee, mois - 1)
    return f"{prefixe}{mois:02d}{annee}{get_suffixe_bases()}"


def get_bases():
    """
    Renvoie les noms des bases utilisees.

    BASE_GESTION / BASE_ENTREPOT_CR / BASE_GESTION_N1 peuvent valoir AUTO dans le
    .env : le nom est alors calcule (dernier mois clos + suffixe eventuel).
    Une variable d'environnement deja definie est toujours prioritaire sur
    le .env : load_dotenv() ne l'ecrase pas.

    "entrepot"    -> ENTREPOT VIVANTE : insertion des Approbations et des MEF, et
                 lectures MEF / Approbations / correspondances produit.
    "entrepot_cr" -> ENTREPOT ARRETEE du dernier jour du mois : UNIQUEMENT pour le
                 calcul du CR (table clientx). Decision du 22/10/2026 :
                 procedure officielle (photo figee), comme la Gestion arretee.
    """
    return {
        "gestion": _resoudre_base("BASE_GESTION", "GESTION"),
        "entrepot": _lire("BASE_ENTREPOT"),
        "entrepot_cr": _resoudre_base("BASE_ENTREPOT_CR", "ENTREPOT", defaut="AUTO"),
        "jurilease": os.getenv("BASE_JURILEASE"),
        "gestion_n1": _resoudre_base("BASE_GESTION_N1", "GESTION", mois_avant=True),
        "journal": _lire("BASE_JOURNAL", os.getenv("SQLSERVER_DATABASE", "")),
    }

def get_oracle_config():
    """
    Renvoie les parametres de connexion a Oracle (Cassiopae).
    Pas encore utilisee par le backend actuel, mais deja prete pour le jour
    ou on ira lire des donnees directement dans Cassiopae.
    """
    return {
        "host": _lire("ORACLE_HOST"),
        "port": int(_lire("ORACLE_PORT", "1521")),
        "sid": _lire("ORACLE_SID"),
        "user": _lire("ORACLE_USER"),
        "password": _lire("ORACLE_PASSWORD"),
    }


def get_paths():
    """
    Renvoie des CHEMINS COMPLETS (objets Path), jamais de simples noms de
    fichiers.

    Pourquoi c'est important : si on ecrivait juste "derogations.xlsx" sans
    dossier, Python irait chercher ce fichier dans le "repertoire courant" --
    c'est-a-dire l'endroit d'ou la commande a ete lancee dans le terminal.
    Ce repertoire change selon comment on lance le script, donc le
    comportement devient imprevisible. Un chemin absolu, lui, pointe
    toujours vers le meme endroit sur le disque, quel que soit l'endroit
    d'ou on lance Python.
    """
    exports = Path(_lire("EXPORTS_DIR", str(RACINE / "data" / "exports")))
    dossier_derog = Path(_lire("DEROGATIONS_DIR", str(RACINE / "data" / "derogations")))
    fichier_derog = _lire("FICHIER_DEROGATIONS")

    return {
        "racine": RACINE,
        "exports": exports,
        "derogations_dir": dossier_derog,
        # dossier_derog / fichier_derog combine le dossier et le nom de
        # fichier en un seul chemin complet, comme "/" plus haut pour .env.
        "derogations": dossier_derog / fichier_derog,
    }


def get_mode_test():
    """
    Interrupteur de securite global du projet.

    MODE_TEST=true (valeur par defaut) -> les scripts qui ecrivent en base
    se contentent d'AFFICHER ce qu'ils feraient, sans rien modifier.
    MODE_TEST=false -> les ecritures sont reelles.

    Le fait que ce soit dans le .env et pas ecrit en dur dans le code est
    volontaire : passer en mode reel ne demande pas de toucher a un seul
    fichier Python, donc pas de risque de laisser trainer une modification
    de code non voulue.
    """
    return _lire_booleen("MODE_TEST", "true")
