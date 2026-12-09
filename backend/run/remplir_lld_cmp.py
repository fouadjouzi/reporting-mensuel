"""
remplir_lld_cmp.py
------------------
Script de RATTRAPAGE pour les feuilles LLD et CMP Ressources -- CONCU POUR
TOURNER SANS INTERVENTION (tache planifiee quotidienne).

QUAND L'UTILISER
----------------
generer_archive_mensuelle() remplit LLD/CMP automatiquement SI le metier a
deja depose au moment de la generation (dernier jour du mois). S'il depose
apres (cas frequent), l'archive existe deja mais ces deux feuilles restent
vides. Ce script les complete sans regenerer toute l'archive.

COMMENT IL CHOISIT QUOI TRAITER (mode automatique, sans -mois/-annee)
----------------------------------------------------------------------
Aucune question posee : le script regarde le contenu du dossier
data/archives_mensuelles/, trouve les DEUX archives les plus recentes
(mois en cours + mois precedent), et tente de completer LLD/CMP sur les
deux a chaque execution.

Pourquoi les deux derniers mois, pas juste le dernier : si la tache
planifiee tombe en panne un jour ou que le metier depose en retard, le
mois d'avant doit quand meme pouvoir se completer au prochain passage,
sans intervention manuelle.

Pourquoi ce n'est jamais dangereux de le relancer : le script est
IDEMPOTENT (voir _ecrire_lld / _ecrire_cmp dans archive_mensuelle.py) --
chaque execution ecrit "ce que dit le CSV maintenant", sans se souvenir
de ce qui a ete fait hier. Le relancer 50 fois sur la meme archive donne
toujours le meme resultat final. Pas de fichier d'etat, pas de risque de
desynchronisation.

MODE MANUEL (optionnel, pour forcer un mois precis)
------------------------------------------------------
    python backend\\run\\remplir_lld_cmp.py --mois 7 --annee 2026

MODE AUTOMATIQUE (tache planifiee quotidienne, aucun argument)
------------------------------------------------------------------
    python backend\\run\\remplir_lld_cmp.py

Un journal est ecrit dans data/logs/remplir_lld_cmp.log a chaque
execution (append), pour qu'une tache planifiee sans personne devant
l'ecran laisse une trace consultable le lendemain.
"""

from __future__ import annotations

import argparse
import datetime
import sys
from pathlib import Path

# --- sys.path : meme logique que tous les scripts run/ ---
ICI = Path(__file__).resolve().parent          # backend/run/
RACINE_PROJET = ICI.parent.parent               # racine du projet
DOSSIER_FRONTEND = RACINE_PROJET / "frontend"

for _chemin in (str(DOSSIER_FRONTEND), str(RACINE_PROJET)):
    if _chemin not in sys.path:
        sys.path.insert(0, _chemin)

import archive_mensuelle                        # noqa: E402
import contrat                                  # noqa: E402

DOSSIER_ARCHIVES = RACINE_PROJET / "data" / "archives_mensuelles"
DOSSIER_LOGS = RACINE_PROJET / "data" / "logs"
FICHIER_LOG = DOSSIER_LOGS / "remplir_lld_cmp.log"


def _mois_courant_et_precedent() -> list[tuple[int, int]]:
    """
    Renvoie [(mois_courant, annee_courante), (mois_precedent, annee)] par
    rapport a la date d'aujourd'hui -- ce sont les deux mois dont une
    archive peut raisonnablement exister et avoir besoin d'etre completee.
    """
    aujourdhui = datetime.date.today()
    m1, a1 = aujourdhui.month, aujourdhui.year
    if m1 == 1:
        m0, a0 = 12, a1 - 1
    else:
        m0, a0 = m1 - 1, a1
    return [(m1, a1), (m0, a0)]


def _traiter_mois(mois: int, annee: int, log_lignes: list[str]) -> None:
    nom_mois = contrat.MOIS_FR[mois - 1]
    chemin = archive_mensuelle.chemin_archive_mois(
        annee, mois, str(DOSSIER_ARCHIVES))

    if chemin is None:
        msg = f"{nom_mois} {annee} : aucune archive trouvée, ignoré."
        print(f"  {msg}")
        log_lignes.append(msg)
        return

    infos = archive_mensuelle.remplir_lld_cmp(chemin, annee, mois)
    msg = (f"{nom_mois} {annee} ({chemin.name}) : "
           f"LLD = {infos.get('lld', 'non traité')} | "
           f"CMP = {infos.get('cmp', 'non traité')} | "
           f"CONTRÔLE = {infos.get('controle', 'non effectué')}")
    print(f"  {msg}")
    log_lignes.append(msg)


def _ecrire_log(log_lignes: list[str]) -> None:
    """Ajoute les resultats du jour au fichier de journal (append)."""
    try:
        DOSSIER_LOGS.mkdir(parents=True, exist_ok=True)
        horodatage = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        with open(FICHIER_LOG, "a", encoding="utf-8") as f:
            f.write(f"\n[{horodatage}]\n")
            for ligne in log_lignes:
                f.write(f"  {ligne}\n")
    except Exception as erreur:
        # Un journal qui ne s'ecrit pas ne doit jamais faire echouer le
        # rattrapage lui-meme -- juste le signaler sur la sortie standard.
        print(f"  (avertissement : écriture du journal impossible : {erreur})")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(
        description="Complète les feuilles LLD/CMP d'archives déjà générées.")
    parser.add_argument("--mois", type=int, default=None,
                        help="Force un mois précis (1-12). Sans cet argument : "
                             "traite automatiquement mois courant + précédent.")
    parser.add_argument("--annee", type=int, default=None,
                        help="Année associée à --mois (obligatoire si --mois fourni).")
    args = parser.parse_args()

    print("=" * 60)
    print("RATTRAPAGE -- Remplissage LLD / CMP Ressources")
    print("=" * 60)

    log_lignes: list[str] = []

    if args.mois is not None:
        if args.annee is None:
            print("Erreur : --annee est obligatoire quand --mois est fourni.")
            sys.exit(1)
        if not (1 <= args.mois <= 12):
            print("Erreur : --mois doit être entre 1 et 12.")
            sys.exit(1)
        print(f"Mode manuel : {contrat.MOIS_FR[args.mois - 1]} {args.annee}\n")
        _traiter_mois(args.mois, args.annee, log_lignes)
    else:
        cibles = _mois_courant_et_precedent()
        print("Mode automatique : mois courant + mois précédent\n")
        for mois, annee in cibles:
            _traiter_mois(mois, annee, log_lignes)

    _ecrire_log(log_lignes)
    print(f"\nJournal mis à jour : {FICHIER_LOG}")
