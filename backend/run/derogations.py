"""
derogations.py
--------------
Etape 3 du processus CR : application des derogations transmises par la
DRC (des exceptions demandees a la main sur certains clients, en dehors du
calcul automatique).

ATTENTION : ce script peut ECRIRE dans la base Gestion restauree, comme
maj_cr.py. Meme securite : MODE_TEST=true par defaut.

A executer APRES maj_cr.py et AVANT l'export final (export_clients_
impactes.py).

Lancement, depuis la racine du projet :
    python -m backend.run.derogations
"""

# pandas sert ici a lire le fichier Excel envoye par la DRC.
import pandas as pd

from backend.config import get_mode_test, get_paths
from backend.logic.cr_logic import appliquer_derogations, controler_derogations

paths = get_paths()
# paths["derogations"] est un objet Path COMPLET (dossier + nom de fichier),
# pas juste un nom -- voir l'explication dans config.py, fonction get_paths().
fichier = paths["derogations"]
mode_test = get_mode_test()

print("Fichier de derogations :", fichier)
print()

# fichier.exists() teste si le fichier existe reellement sur le disque, AVANT
# d'essayer de le lire. Sans ce test, pandas leverait une erreur "fichier
# introuvable" plus technique et moins parlante pour quelqu'un qui debute.
if not fichier.exists():
    print("FICHIER INTROUVABLE.")
    print("Verifier DEROGATIONS_DIR et FICHIER_DEROGATIONS dans le .env,")
    print("et que le fichier est bien depose dans :", paths["derogations_dir"])
    # SystemExit(1) arrete le script immediatement. Le "1" est un code de
    # sortie qui signale "le script s'est arrete a cause d'un probleme"
    # (par convention, 0 = tout s'est bien passe, autre chose = probleme) --
    # utile si un jour ce script est appele automatiquement par une tache
    # planifiee qui doit savoir si ca a marche ou non.
    raise SystemExit(1)

# ---------- 1. Lecture du fichier Excel ----------
# pd.read_excel() lit un fichier .xlsx et le transforme directement en
# DataFrame pandas, en utilisant la premiere ligne comme noms de colonnes.
derogations = pd.read_excel(fichier)

print("Derogations lues :", len(derogations))
print(derogations)
print()

# ---------- 2. Controles + apercu (delegues a cr_logic) ----------
# controler_derogations() fait tous les controles (fichier vide, colonnes
# manquantes, valeurs invalides, doublons, clients introuvables) et renvoie
# soit une liste d'erreurs, soit un apercu pret a etre applique.
erreurs, apercu = controler_derogations(derogations)

if erreurs:
    print("FICHIER REJETE :")
    # boucle for classique : on parcourt chaque message d'erreur de la
    # liste et on l'affiche precede d'un tiret.
    for e in erreurs:
        print("  -", e)
    raise SystemExit(1)

print("Tous les controles sont passes.")
print()
print("Apercu avant / apres :")
# On n'affiche que les colonnes utiles a la lecture humaine, avec la
# notation DataFrame[["col1", "col2", ...]] (une liste de noms de colonnes
# entre crochets DOUBLES : les crochets exterieurs selectionnent, les
# crochets interieurs delimitent la liste des noms voulus).
print(apercu[["Third_Party_ID", "CR_Actuel", "CR_Derogation"]])
print()

# Information utile avant d'ecrire : les lignes ou la derogation demandee
# est deja la valeur actuelle ne seront ni appliquees ni journalisees par
# cr_logic (voir appliquer_derogations).
sans_effet = apercu[apercu["CR_Actuel"] == apercu["CR_Derogation"]]
if len(sans_effet) > 0:
    print(len(sans_effet), "ligne(s) sans effet (categorie deja a cette valeur).")
    print()

# ---------- 3. Application reelle (delegue a cr_logic) ----------
if mode_test:
    print("MODE TEST - aucune ecriture effectuee.")
    print("Pour executer reellement, mettre MODE_TEST=false dans le .env.")
else:
    nb, erreur = appliquer_derogations(apercu)
    if erreur:
        print("ERREUR - aucune derogation appliquee (rollback).")
        print("Detail :", erreur)
    else:
        print("Derogations appliquees :", nb)
