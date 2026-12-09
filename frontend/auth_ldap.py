"""
================================================================================
 auth_ldap.py  --  CONNEXION A L'APPLICATION (Active Directory + comptes locaux)
================================================================================

 C'est le seul point d'entree de la connexion : l'ecran de connexion appelle
 authentifier(), le reste de l'application lit st.session_state["utilisateur"]
 et ne sait pas d'ou il vient.

 DEUX FONCTIONNEMENTS, CHOISIS PAR LE .env
 -----------------------------------------
 1. Active Directory INACTIF (LDAP_SERVEUR ou LDAP_DOMAINE vide) :
    les comptes locaux d'auth_config.py (admin, dfc, drc, lld, consultation)
    fonctionnent comme avant.

 2. Active Directory ACTIF (LDAP_SERVEUR et LDAP_DOMAINE renseignes) :
    - l'AD AUTHENTIFIE : il verifie le mot de passe Windows (annuaire.py) ;
    - l'application AUTORISE : la personne doit figurer dans la liste des
      acces (acces.py, geree dans l'onglet Alimentation), etre « Active »,
      et c'est cette liste qui donne ses roles.
      Une personne absente ou suspendue est refusee SANS interroger l'AD :
      on n'use pas son compteur de verrouillage Windows pour rien.
    - seul le compte local « admin » reste utilisable, en secours, si l'AD
      est en panne. Il est verifie AVANT l'AD. Les 4 autres comptes locaux
      sont refuses.

 REGLES DE SECURITE APPLIQUEES (reprises de LeaseCo Atlas)
 ----------------------------------------------------
 - Identifiant normalise : « ENTREPRISE\\K.Benali », « k.benali@entreprise.local » et
   « K.Benali » sont la meme personne (k.benali).
 - 5 echecs pour un meme identifiant = 5 minutes de blocage, avec une pause
   d'une seconde a chaque echec. Le compteur est commun a toutes les
   sessions ouvertes (il vit dans le programme Python, pas dans le
   navigateur).
 - Le mot de passe n'est jamais stocke ni ecrit dans un journal.
 - Les messages affiches ne citent jamais un serveur ni une erreur
   technique ; le detail part dans le journal technique
   (data/logs/connexion_technique.log).
================================================================================
"""

from __future__ import annotations

import csv
import importlib.util
import logging
import os
import socket
import threading
import time
from datetime import datetime
from pathlib import Path

import acces
import annuaire
import auth_config

# ==============================================================================
# 1. REGLAGES
# ==============================================================================

MAX_TENTATIVES = int(os.environ.get("LEASECO_LDAP_MAX_TENTATIVES", "5"))
DUREE_BLOCAGE = int(os.environ.get("LEASECO_LDAP_BLOCAGE_SECONDES", "300"))
PAUSE_ECHEC = 1.0          # secondes d'attente apres chaque echec

# Le compte local qui reste utilisable quand l'AD est actif.
COMPTE_SECOURS = "admin"

MESSAGE_INCORRECT = "Identifiant ou mot de passe incorrect."
MESSAGE_INDISPONIBLE = ("La connexion est momentanément indisponible. Réessayez "
                        "dans quelques minutes ; si le problème persiste, "
                        "prévenez l'équipe informatique.")
MESSAGE_BLOQUE = "Trop d'essais. Réessayez dans quelques minutes."

# --- Journal technique ----------------------------------------------------------
# Les details (serveur injoignable, bibliotheque manquante...) vont ici, jamais
# a l'ecran. Le module annuaire.py ecrit dans le journal "reporting.annuaire",
# qui herite de ce reglage.
_RACINE_PROJET = Path(__file__).resolve().parent.parent
_journal = logging.getLogger("reporting")
if not _journal.handlers:
    try:
        _dossier_logs = _RACINE_PROJET / "data" / "logs"
        _dossier_logs.mkdir(parents=True, exist_ok=True)
        _gestionnaire = logging.FileHandler(_dossier_logs / "connexion_technique.log",
                                            encoding="utf-8")
        _gestionnaire.setFormatter(logging.Formatter(
            "%(asctime)s %(levelname)s %(name)s : %(message)s"))
        _journal.addHandler(_gestionnaire)
        _journal.setLevel(logging.INFO)
    except Exception:
        pass


def ldap3_installe() -> bool:
    return importlib.util.find_spec("ldap3") is not None


def est_configure() -> bool:
    """Vrai si l'Active Directory est actif (reglages LDAP_ presents)."""
    return annuaire.actif()


def mode_courant() -> str:
    """'ad' si l'Active Directory est actif, 'local' sinon."""
    return "ad" if est_configure() else "local"


def diagnostic() -> dict:
    """Etat de la connexion, pour l'ecran d'administration (sans nom de serveur)."""
    return {
        "mode": mode_courant(),
        "methode": annuaire.mode() if est_configure() else "",
        "ldap3_installe": ldap3_installe(),
        "pycryptodome_installe": importlib.util.find_spec("Crypto") is not None,
        "personnes_autorisees": len(acces.lire_acces()),
    }


# ==============================================================================
# 2. JOURNAL DES CONNEXIONS (inchange : meme fichier, memes colonnes)
# ==============================================================================
# Une ligne par tentative, reussie ou non. Jamais le mot de passe, ni aucun
# indice permettant de le deviner.

DOSSIER_JOURNAL = Path(os.environ.get("LEASECO_DONNEES", "donnees_metier")) / "historique"
FICHIER_CONNEXIONS = DOSSIER_JOURNAL / "connexions.csv"

COLONNES_CONNEXION = ["horodatage", "login", "resultat", "motif", "roles",
                      "source", "poste"]


def journaliser_connexion(login: str, reussite: bool, motif: str = "",
                          roles: list[str] | None = None,
                          source: str = "") -> None:
    """Enregistre une tentative de connexion. Ne fait jamais echouer la connexion."""
    try:
        DOSSIER_JOURNAL.mkdir(parents=True, exist_ok=True)
        nouveau = not FICHIER_CONNEXIONS.exists()
        with open(FICHIER_CONNEXIONS, "a", newline="", encoding="utf-8-sig") as f:
            redacteur = csv.writer(f, delimiter=";")
            if nouveau:
                redacteur.writerow(COLONNES_CONNEXION)
            redacteur.writerow([
                datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                (login or "").strip(),
                "succes" if reussite else "echec",
                motif,
                " ".join(roles or []),
                source,
                socket.gethostname(),
            ])
    except Exception:
        pass


def lire_journal_connexions(limite: int = 200) -> list[dict]:
    """Relit le journal, du plus recent au plus ancien."""
    if not FICHIER_CONNEXIONS.exists():
        return []
    try:
        with open(FICHIER_CONNEXIONS, "r", newline="", encoding="utf-8-sig") as f:
            lignes = list(csv.DictReader(f, delimiter=";"))
        return list(reversed(lignes))[:limite]
    except Exception:
        return []


# ==============================================================================
# 3. PROTECTION CONTRE LES ESSAIS REPETES
# ==============================================================================
# Un dictionnaire au niveau du module est partage par toutes les sessions
# Streamlit (elles tournent dans le meme programme). Le verrou evite que deux
# connexions simultanees modifient le meme compteur en meme temps.

_tentatives: dict[str, dict] = {}
_verrou_tentatives = threading.Lock()


def _est_bloque(ident: str) -> bool:
    with _verrou_tentatives:
        essais = _tentatives.get(ident)
        return bool(essais and time.time() < essais["jusqua"])


def _compter_echec(ident: str) -> None:
    with _verrou_tentatives:
        essais = _tentatives.setdefault(ident, {"n": 0, "jusqua": 0.0})
        essais["n"] += 1
        if essais["n"] >= MAX_TENTATIVES:
            essais.update(n=0, jusqua=time.time() + DUREE_BLOCAGE)


def _effacer_echecs(ident: str) -> None:
    with _verrou_tentatives:
        _tentatives.pop(ident, None)


# ==============================================================================
# 3 bis. SESSIONS FERMEES PAR L'ADMINISTRATEUR
# ==============================================================================
# Quand l'administrateur ferme une session (onglet Administration), son jeton
# est ajoute ici. Au clic suivant de la personne, l'application voit que le
# jeton est ferme et la renvoie a l'ecran de connexion. Comme le compteur
# d'essais, cet ensemble est partage par toutes les sessions ouvertes.

_sessions_fermees: set[str] = set()


def fermer_session(jeton: str) -> None:
    with _verrou_tentatives:
        _sessions_fermees.add(jeton)


def session_fermee(jeton: str | None) -> bool:
    return bool(jeton) and jeton in _sessions_fermees


# ==============================================================================
# 4. CONNEXION
# ==============================================================================

def _composer(login: str, nom: str, roles: list[str], source: str,
              mail: str = "") -> dict:
    """L'objet utilisateur lu par le reste de l'application (forme inchangee)."""
    return {
        "login": login,
        "nom": nom,
        "mail": mail,
        "groupes": [],
        "roles": roles,
        "droits": auth_config.droits_de(roles),
        "source": source,
    }


def _verifier(ident: str, mot_de_passe: str) -> tuple[dict | None, str, str]:
    """
    Verifie l'identite. Renvoie (utilisateur ou None, motif d'echec, source).
    Peut lever annuaire.AnnuaireInjoignable.
    """
    # 1) Compte admin local de secours : toujours verifie en premier.
    # (nom, roles et activation en vigueur : modifiables dans l'onglet
    # Administration ; le mot de passe, lui, reste dans auth_config.py)
    compte = auth_config.compte_local(ident)
    if (ident == COMPTE_SECOURS and compte
            and auth_config.verifier_mot_de_passe(ident, mot_de_passe)):
        return _composer(ident, compte["nom"], compte["roles"], "local"), "", "local"

    # 2) Active Directory inactif : les comptes locaux, comme avant.
    if not est_configure():
        if compte and auth_config.verifier_mot_de_passe(ident, mot_de_passe):
            if not compte["actif"]:
                return None, "compte local desactive", "local"
            roles = acces.roles_valides(compte["roles"])
            if not roles:
                return None, "aucun role attribue", "local"
            return _composer(ident, compte["nom"], roles, "local"), "", "local"
        return None, "identifiants invalides", "local"

    # 3) Active Directory actif : la liste des acces d'abord, l'AD ensuite.
    personne = acces.fiche(ident)
    if personne is None:
        return None, "absent de la liste des acces", "ad"
    if not personne.get("actif", True):
        return None, "acces suspendu", "ad"
    roles = acces.roles_valides(personne.get("roles"))
    if not roles:
        return None, "aucun role attribue", "ad"
    if not annuaire.verifier(ident, mot_de_passe):
        return None, "mot de passe refuse par l'annuaire", "ad"
    return (_composer(ident, personne.get("nom") or ident, roles, "ad",
                      mail=personne.get("email", "")), "", "ad")


def authentifier(login: str, mot_de_passe: str) -> dict:
    """
    Point d'entree unique. Renvoie :

        {"ok": True,  "utilisateur": {...}}
        {"ok": False, "message": "..."}     (message sans detail technique)
    """
    ident = acces.normaliser(login)
    if not ident or not mot_de_passe:
        return {"ok": False, "message": "Saisissez votre identifiant et votre mot de passe."}

    if _est_bloque(ident):
        journaliser_connexion(ident, False, "bloque apres trop de tentatives",
                              source=mode_courant())
        return {"ok": False, "message": MESSAGE_BLOQUE}

    try:
        utilisateur, motif, source = _verifier(ident, mot_de_passe)
    except annuaire.AnnuaireInjoignable as exc:
        _journal.warning("Connexion de %s impossible : annuaire injoignable (%s)", ident, exc)
        journaliser_connexion(ident, False, "annuaire injoignable", source="ad")
        return {"ok": False, "message": MESSAGE_INDISPONIBLE}
    except Exception:
        _journal.exception("Erreur technique pendant la connexion de %s", ident)
        journaliser_connexion(ident, False, "erreur technique", source=mode_courant())
        return {"ok": False, "message": MESSAGE_INDISPONIBLE}

    if utilisateur:
        _effacer_echecs(ident)
        journaliser_connexion(ident, True, "", utilisateur["roles"], source)
        return {"ok": True, "utilisateur": utilisateur}

    time.sleep(PAUSE_ECHEC)
    _compter_echec(ident)
    journaliser_connexion(ident, False, motif, None, source)
    return {"ok": False, "message": MESSAGE_INCORRECT}


def relire_droits(utilisateur: dict) -> dict | None:
    """
    Relit les droits d'une personne deja connectee (appele a chaque clic).

    Renvoie l'utilisateur a jour, ou None si son acces a ete retire : un
    acces supprime ou suspendu par l'administrateur s'applique donc
    immediatement, sans attendre la fin de la session.
    """
    source = utilisateur.get("source")
    login = acces.normaliser(utilisateur.get("login"))

    if source == "desactivee":                  # LEASECO_AUTH=0 : rien a relire
        return utilisateur

    if source in ("ad", "ldap"):
        if not est_configure():
            return None                         # l'AD a ete desactive
        personne = acces.fiche(login)
        if not personne or not personne.get("actif", True):
            return None
        roles = acces.roles_valides(personne.get("roles"))
        if not roles:
            return None
        return _composer(login, personne.get("nom") or login, roles, "ad",
                         mail=personne.get("email", ""))

    # Compte local
    compte = auth_config.compte_local(login)
    if compte is None or not compte["actif"]:
        return None
    if est_configure() and login != COMPTE_SECOURS:
        return None                             # AD actif : seul admin reste
    roles = acces.roles_valides(compte["roles"])
    if not roles:
        return None
    return _composer(login, compte["nom"], roles, "local")


# ==============================================================================
# 5. AUTO-TEST EN LIGNE DE COMMANDE
# ==============================================================================
#   python frontend\auth_ldap.py            -> etat de la configuration
# Pour tester le reseau jusqu'a l'AD : python frontend\diagnostic_ad.py

if __name__ == "__main__":
    try:
        from dotenv import load_dotenv
        load_dotenv(_RACINE_PROJET / ".env")
    except ImportError:
        pass
    print("Connexion au Reporting LeaseCo")
    for cle, valeur in diagnostic().items():
        print(f"  {cle:24s} : {valeur}")
    if est_configure():
        print("\nActive Directory ACTIF : seules les personnes de la liste des "
              "accès entrent,\nplus le compte local « admin » en secours.")
    else:
        print("\nActive Directory INACTIF : les comptes locaux d'auth_config.py "
              "sont utilisés.")
