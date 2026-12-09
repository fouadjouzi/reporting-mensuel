"""
recalculer_excel.py
--------------------
Recalcule les formules d'un classeur Excel deja ecrit par openpyxl (qui
n'ecrit jamais les valeurs mises en cache des formules -- seulement les
formules elles-memes). Sans cette etape, des cellules comme "Cumul",
"Variation" ou "Total Portefeuille" restent vides tant qu'un humain n'a
pas ouvert et enregistre le fichier dans un vrai tableur.

DEUX METHODES DISPONIBLES -- une seule doit etre activee, selon ce que
l'IT confirme comme installe sur le serveur qui fera tourner
archive_mensuelle.py en tache planifiee :

  "libreoffice" : appelle LibreOffice en ligne de commande, sans interface
                  graphique (--headless). Ne necessite PAS Excel ni de
                  licence. TESTE ET VALIDE le 27/08/2026 (voir le journal
                  de la conversation) : recalcule correctement les
                  formules de type SUM() imbriquees dans le classeur.

  "excel"       : pilote une vraie instance de Microsoft Excel via COM
                  (bibliotheque pywin32, Windows uniquement). Fidelite
                  parfaite puisque c'est le meme moteur que celui utilise
                  par le metier au quotidien -- mais necessite Excel
                  installe ET sous licence sur la machine qui execute le
                  script, ce qui n'est pas toujours souhaitable sur un
                  serveur. NON TESTABLE dans cet environnement (pas de
                  Windows disponible ici) -- ecrit selon le pattern
                  standard, a valider en conditions reelles avant un
                  premier usage en production.

ACTIVATION
----------
Rien ne se passe tant que LEASECO_RECALCUL n'est pas positionnee dans le
.env :
    LEASECO_RECALCUL=libreoffice     -> active la methode LibreOffice
    LEASECO_RECALCUL=excel           -> active la methode Excel/COM
    (absente, ou toute autre valeur) -> aucun recalcul, comportement
                                        actuel inchange (securite : ne
                                        jamais activer un recalcul sans
                                        confirmation explicite).

Ce module est appele automatiquement a la fin de generer_archive_
mensuelle() (voir archive_mensuelle.py) -- rien a lancer a la main une
fois la methode choisie et activee dans le .env.
"""

from __future__ import annotations

import os
import shutil
import subprocess
import tempfile
from pathlib import Path


def recalculer_avec_libreoffice(chemin_fichier: Path,
                                timeout_secondes: int = 90) -> tuple[bool, str]:
    """
    Recalcule via LibreOffice headless : convertit le fichier vers lui-meme
    (xlsx -> xlsx), ce qui force LibreOffice a l'ouvrir (donc a calculer
    toutes les formules) puis a le re-enregistrer avec les valeurs a jour.

    Necessite le paquet 'libreoffice-calc' installe sur la machine (pas
    besoin d'interface graphique -- fonctionne sur un serveur "headless").

    Renvoie (succes, message).
    """
    if shutil.which("soffice") is None:
        return False, ("LibreOffice (commande 'soffice') introuvable sur "
                       "cette machine. Installation : paquet "
                       "'libreoffice-calc' (Linux) ou LibreOffice complet "
                       "(Windows, depuis libreoffice.org).")

    with tempfile.TemporaryDirectory() as dossier_temp:
        try:
            resultat = subprocess.run(
                ["soffice", "--headless", "--calc",
                 "--convert-to", "xlsx:Calc MS Excel 2007 XML",
                 "--outdir", dossier_temp, str(chemin_fichier)],
                capture_output=True, text=True, timeout=timeout_secondes)
        except subprocess.TimeoutExpired:
            return False, (f"LibreOffice n'a pas répondu en "
                           f"{timeout_secondes}s (fichier volumineux ou "
                           f"processus LibreOffice bloqué au démarrage).")
        except Exception as erreur:
            return False, f"Échec du lancement de LibreOffice : {erreur}"

        if resultat.returncode != 0:
            return False, f"LibreOffice a échoué : {resultat.stderr.strip()}"

        chemin_recalcule = Path(dossier_temp) / chemin_fichier.name
        if not chemin_recalcule.exists():
            return False, ("LibreOffice s'est terminé sans erreur, mais le "
                           "fichier recalculé est introuvable -- résultat "
                           f"inattendu : {resultat.stdout.strip()}")

        # Remplace le fichier d'origine par sa version recalculee.
        shutil.copy2(chemin_recalcule, chemin_fichier)

    return True, "Recalculé avec LibreOffice."


def recalculer_avec_excel(chemin_fichier: Path) -> tuple[bool, str]:
    """
    Recalcule en pilotant une vraie instance Excel via COM (Windows +
    pywin32 + Excel installe et sous licence sur la machine).

    NON TESTE dans l'environnement de developpement (pas de Windows
    disponible) -- pattern standard, a valider manuellement avant premier
    usage en production (lancer une fois a la main sur une archive de
    test, verifier que les cellules Cumul/Variation se remplissent bien).

    Renvoie (succes, message).
    """
    try:
        import win32com.client
    except ImportError:
        return False, ("Le paquet 'pywin32' n'est pas installé. "
                       "Installation : pip install pywin32 --break-system-packages")

    excel = None
    classeur = None
    try:
        # DispatchEx (pas Dispatch) force une NOUVELLE instance Excel,
        # separee de toute session deja ouverte -- important sur un poste
        # de travail normal (pas seulement un serveur dedie) : Dispatch()
        # peut, selon les cas, s'accrocher a une instance Excel deja
        # lancee par la personne, et DisplayAlerts=False supprimerait
        # alors aussi les alertes de SES propres fichiers ouverts.
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False  # pas de popup "format different ?"
        classeur = excel.Workbooks.Open(str(chemin_fichier.resolve()))
        classeur.Save()
        return True, "Recalculé avec Microsoft Excel."
    except Exception as erreur:
        return False, f"Échec Excel/COM : {erreur}"
    finally:
        # Toujours fermer, meme en cas d'echec -- une instance Excel
        # laissee ouverte en arriere-plan finit par saturer la memoire
        # d'un serveur qui tourne des jours durant.
        if classeur is not None:
            try:
                classeur.Close(SaveChanges=False)
            except Exception:
                pass
        if excel is not None:
            try:
                excel.Quit()
            except Exception:
                pass


def recalculer_si_configure(chemin_fichier: Path) -> tuple[bool, str]:
    """
    Point d'entree utilise par archive_mensuelle.py : ne fait RIEN si
    LEASECO_RECALCUL n'est pas positionnee -- comportement actuel inchange
    tant que ce n'est pas activé consciemment.
    """
    methode = os.environ.get("LEASECO_RECALCUL", "").strip().lower()

    if methode == "libreoffice":
        return recalculer_avec_libreoffice(chemin_fichier)
    elif methode == "excel":
        return recalculer_avec_excel(chemin_fichier)
    else:
        return True, "Recalcul désactivé (LEASECO_RECALCUL non positionnée)."


if __name__ == "__main__":
    import sys
    if len(sys.argv) < 2:
        print("Usage : python recalculer_excel.py <chemin_fichier.xlsx> [libreoffice|excel]")
        sys.exit(1)

    chemin = Path(sys.argv[1])
    methode = sys.argv[2] if len(sys.argv) > 2 else "libreoffice"

    print(f"Recalcul de {chemin.name} via {methode}...")
    if methode == "excel":
        ok, message = recalculer_avec_excel(chemin)
    else:
        ok, message = recalculer_avec_libreoffice(chemin)

    print("OK" if ok else "ÉCHEC", "-", message)
