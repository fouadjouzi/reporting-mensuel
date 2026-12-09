"""
fin_de_mois_auto.py
------------------
Lanceur de la fin de mois LeaseCo : un seul script pour tout faire.

    restauration des arretes -> CR -> Approbations -> MEF
    -> photo du dernier jour -> classeur mensuel 19 feuilles (recalcule)
    -> mail du classeur (REEL : MAIL_DESTINATAIRES ; SIMULATION : MAIL_ALERTE)

Le travail est fait par backend/run/fin_de_mois.py (deja teste). Ce fichier
ajoute seulement :
  - un menu (simulation ou reel) quand on le lance a la main ;
  - un recapitulatif (mois traite, bases) et une confirmation OUI avant
    toute ecriture reelle ;
  - une pause a la fin pour lire le resultat apres un double-clic.

UTILISATION, depuis la racine du projet (ou double-clic sur fin_de_mois_auto.cmd) :
    venv\\Scripts\\python fin_de_mois_auto.py                   -> menu
    venv\\Scripts\\python fin_de_mois_auto.py --simulation      -> simulation directe
    venv\\Scripts\\python fin_de_mois_auto.py --reel            -> reel, demande OUI
    venv\\Scripts\\python fin_de_mois_auto.py --reel --auto     -> reel sans question
                                                (reserve a la tache planifiee)
Options : --rejouer       refait toutes les etapes meme si deja notees comme faites.
          --jusqua=ETAPE  s'arrete apres cette etape (ex. --jusqua=mef).

Le mode REEL n'est accepte que si le .env contient FIN_DE_MOIS_REEL_AUTORISE=oui
(uniquement sur la production) : une installation de test ne peut que simuler.

Quel que soit le jour d'execution, le mois traite est le mois PRECEDENT,
fige a son dernier jour (exemple : lance le 20/10 -> septembre, MEF bornees
au 30/09).
"""

import os
import sys
from pathlib import Path

RACINE = Path(__file__).resolve().parent
os.chdir(RACINE)
if str(RACINE) not in sys.path:
    sys.path.insert(0, str(RACINE))

AUTO = "--auto" in sys.argv
REJOUER = "--rejouer" in sys.argv
JUSQUA = [a for a in sys.argv if a.startswith("--jusqua=")]


def pause():
    if not AUTO:
        input("\nAppuyer sur Entree pour fermer...")


def choisir_mode() -> str:
    if "--reel" in sys.argv:
        return "reel"
    if "--simulation" in sys.argv:
        return "simulation"
    print("Mode d'execution :")
    print("  1 = SIMULATION  (aucune ecriture en base, fichiers dans les dossiers _TEST)")
    print("  2 = REEL        (restaure, met a jour les bases, produit le vrai classeur")
    print("                   et l'ENVOIE AUX MANAGERS)")
    choix = input("Choix (1 ou 2) : ").strip()
    return {"1": "simulation", "2": "reel"}.get(choix, "")


def recapitulatif(mode: str) -> None:
    from backend.config import get_bases
    from backend.logic.restauration_logic import dernier_jour, mois_a_traiter
    annee, mois = mois_a_traiter()
    b = get_bases()
    print()
    print("=" * 60)
    print(f" Mode            : {mode.upper()}")
    print(f" Mois traite     : {mois:02d}/{annee}  (fige au {dernier_jour(annee, mois):%d/%m/%Y})")
    print(f" Gestion arretee  : {b['gestion']}")
    print(f" ENTREPOT arretee    : {b['entrepot_cr']}   (CR uniquement)")
    print(f" ENTREPOT vivante    : {b['entrepot']}   (Approbations, MEF)")
    print(f" Gestion N-1      : {b['gestion_n1']}")
    print("=" * 60)


def main() -> int:
    mode = choisir_mode()
    if not mode:
        print("Choix invalide : rien n'a ete lance.")
        return 1

    recapitulatif(mode)

    if mode == "reel" and os.getenv("FIN_DE_MOIS_REEL_AUTORISE", "").strip().lower() != "oui":
        print("\nMode REEL refuse : cette installation ne l'autorise pas "
              "(FIN_DE_MOIS_REEL_AUTORISE=oui absent du .env).")
        print("Rien n'a ete lance. Utiliser la simulation (choix 1).")
        return 1

    if mode == "reel" and not AUTO:
        reponse = input("\nTaper OUI pour lancer en REEL (ecritures en base) : ").strip()
        if reponse != "OUI":
            print("Annule : rien n'a ete lance.")
            return 1

    # fin_de_mois.py lit ses options dans sys.argv AU MOMENT DE SON IMPORT :
    # on les fixe donc juste avant de l'importer.
    sys.argv = [sys.argv[0]] + (["--reel"] if mode == "reel" else []) \
        + (["--rejouer"] if REJOUER else []) + JUSQUA
    from backend.run import fin_de_mois
    code = fin_de_mois.main()

    print()
    print("RESULTAT :", "OK" if code == 0 else "ECHEC (voir le journal ci-dessus)")
    print("Journal  :", fin_de_mois.FICHIER_LOG)
    return code


if __name__ == "__main__":
    try:
        code_sortie = main()
    except Exception as erreur:
        print(f"\nERREUR AVANT LE LANCEMENT : {erreur}")
        code_sortie = 1
    pause()
    sys.exit(code_sortie)
