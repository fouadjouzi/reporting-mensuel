"""
export_clients_impactes.py
--------------------------
Etape 4 du processus CR : export Excel des clients dont la categorie a
change ce mois-ci, accompagne du journal detaille des changements.
LECTURE SEULE -- ce script ne modifie rien en base, il ne fait qu'ecrire un
fichier Excel sur le disque.

Le classeur produit contient DEUX feuilles :
    Clients_Impactes -> comparaison photo de debut de mois / etat actuel
    Journal_CR       -> historique detaille (qui, quand, avant, apres,
                         automatique ou derogation)

Lancement, depuis la racine du projet :
    python -m backend.run.export_clients_impactes
"""

# datetime est une bibliotheque standard pour manipuler les dates et
# heures. On l'utilise ici seulement pour horodater le nom du fichier
# exporte, afin de ne jamais ecraser un export precedent par erreur.
from datetime import datetime

import pandas as pd

from backend.config import get_paths
from backend.logic.cr_logic import get_clients_impactes, get_historique_cr

df = get_clients_impactes()
journal = get_historique_cr()

print("Clients impactes :", len(df))
print(df.head(10))
print()
print("Lignes de journal :", len(journal))
print()

if len(df) == 0:
    print("Aucun impact a exporter.")
    print("Si maj_cr.py n'a pas encore ete lance ce mois-ci, c'est normal :")
    print("la photo Client_Avant_MAJ_CR n'existe pas encore.")

paths = get_paths()
# .mkdir() cree le dossier d'export s'il n'existe pas.
#   parents=True  -> cree aussi les dossiers intermediaires manquants
#                     (equivalent de "mkdir -p" dans un terminal)
#   exist_ok=True -> ne provoque pas d'erreur si le dossier existe deja
paths["exports"].mkdir(parents=True, exist_ok=True)

# datetime.now() donne la date et l'heure actuelles. .strftime(...) les
# transforme en texte selon un format precis : %Y = annee sur 4 chiffres,
# %m = mois sur 2 chiffres, %d = jour, %H = heure, %M = minute. Le resultat
# ressemble a "20260810_1432".
horodatage = datetime.now().strftime("%Y%m%d_%H%M")
nom_fichier = paths["exports"] / ("clients_impactes_" + horodatage + ".xlsx")

# pd.ExcelWriter permet d'ecrire PLUSIEURS feuilles dans le meme fichier
# Excel. Le "with ... as writer:" est un "gestionnaire de contexte" : il
# garantit que le fichier est correctement finalise et ferme a la fin du
# bloc indente, meme si une erreur survient au milieu -- similaire dans
# l'esprit au try/finally vu dans cr_logic.py, mais ecrit de facon plus
# compacte pour ce cas d'usage courant (ouvrir une ressource, l'utiliser,
# la refermer).
with pd.ExcelWriter(nom_fichier, engine="openpyxl") as writer:
    df.to_excel(writer, sheet_name="Clients_Impactes", index=False)
    journal.to_excel(writer, sheet_name="Journal_CR", index=False)
    # index=False evite d'ecrire la colonne d'index automatique de pandas
    # (0, 1, 2...) dans le fichier Excel -- elle n'a aucun sens pour le
    # lecteur du fichier.

print("Fichier genere :", nom_fichier)
