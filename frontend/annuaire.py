"""
annuaire.py -- verification du mot de passe WINDOWS aupres de l'Active Directory
================================================================================
Module repris TEL QUEL de l'application LeaseCo Atlas, ou il fonctionne en
production. Seul le nom du journal technique (logger) a change.

INACTIF tant que LDAP_SERVEUR et LDAP_DOMAINE ne sont pas renseignes dans le
.env : le Reporting garde alors ses comptes locaux (auth_config.py).

Deux modes, choisis par le debut de LDAP_SERVEUR :

  ldap://serveur    port 389, authentification Windows NTLM : le mot de passe
                    ne circule pas sur le reseau (seule une preuve calculee a
                    partir de lui). Mode retenu chez LeaseCo, le controleur de
                    domaine n'ayant pas de certificat LDAPS.
                    Necessite : pip install ldap3 pycryptodome
  ldaps://serveur   port 636, connexion chiffree par certificat.

Reglages du .env (memes valeurs que LeaseCo Atlas) :

    LDAP_SERVEUR=ldap://<controleur de domaine>
    LDAP_DOMAINE=entreprise.local
    LDAP_DOMAINE_NETBIOS=          # facultatif : nom court du domaine (LeaseCo par defaut)
    LDAP_BASE=                     # facultatif : dossier AD des comptes (deduit du domaine)
    LDAP_CERTIFICAT_CA=            # facultatif (ldaps://) : certificat de l'autorite (.pem)

L'annuaire ne sert QU'A verifier le mot de passe et a lister les profils.
Les roles de chaque personne sont ceux de la liste des acces (acces.py,
geree dans l'onglet Alimentation) : une personne absente de cette liste ne
peut pas entrer, meme avec un bon mot de passe Windows.
"""

from __future__ import annotations

import logging
import os
import ssl

journal = logging.getLogger("reporting.annuaire")


class AnnuaireInjoignable(Exception):
    """L'Active Directory ne répond pas (réseau, certificat, serveur arrêté)."""


def _reglages() -> tuple[str, str]:
    return os.getenv("LDAP_SERVEUR", "").strip(), os.getenv("LDAP_DOMAINE", "").strip()


def actif() -> bool:
    serveur, domaine = _reglages()
    return bool(serveur and domaine)


def _base_de_recherche(domaine: str) -> str:
    """LDAP_BASE si renseigné, sinon déduit du domaine : entreprise.local -> DC=entreprise,DC=local."""
    return os.getenv("LDAP_BASE", "").strip() or ",".join(f"DC={morceau}" for morceau in domaine.split(".") if morceau)


def mode() -> str:
    """« ldaps » (certificat, SIMPLE) ou « ntlm » (port 389, NTLM). Jamais de mot de passe en clair."""
    return "ldaps" if _reglages()[0].lower().startswith("ldaps://") else "ntlm"


def _parametres_connexion(identifiant: str) -> tuple[str, str]:
    """(utilisateur, méthode) pour ldap3 : « k.benali@entreprise.local » en LDAPS, « ENTREPRISE\\k.benali » en NTLM."""
    domaine = _reglages()[1]
    if mode() == "ldaps":
        return f"{identifiant}@{domaine}", "SIMPLE"
    netbios = os.getenv("LDAP_DOMAINE_NETBIOS", "").strip() or domaine.split(".")[0].upper()
    return f"{netbios}\\{identifiant}", "NTLM"


def _ouvrir(identifiant: str, mot_de_passe: str):
    """
    Connexion à l'AD au nom de cette personne. Renvoie (connexion, accepte).
    Lève AnnuaireInjoignable si l'AD ne répond pas.
    """
    serveur_url = _reglages()[0]
    from ldap3 import NONE, NTLM, SIMPLE, Connection, Server, Tls
    from ldap3.core.exceptions import LDAPException

    utilisateur, methode = _parametres_connexion(identifiant)
    if methode == "SIMPLE":
        tls = Tls(validate=ssl.CERT_REQUIRED, ca_certs_file=os.getenv("LDAP_CERTIFICAT_CA") or None)
        serveur = Server(serveur_url, use_ssl=True, tls=tls, get_info=NONE, connect_timeout=5)
    else:
        serveur = Server(serveur_url, use_ssl=False, get_info=NONE, connect_timeout=5)
    connexion = Connection(serveur, user=utilisateur, password=mot_de_passe,
                           authentication=SIMPLE if methode == "SIMPLE" else NTLM,
                           receive_timeout=30, raise_exceptions=False)
    try:
        accepte = connexion.bind()
    except LDAPException as exc:
        journal.exception("Annuaire injoignable")
        raise AnnuaireInjoignable(str(exc)) from exc
    except (ValueError, ImportError) as exc:  # MD4 indisponible : pycryptodome manquant
        journal.error("Authentification NTLM impossible : installez pycryptodome (pip install pycryptodome) — %s", exc)
        raise AnnuaireInjoignable(str(exc)) from exc
    if not accepte:
        # 49 = identifiants refusés (mauvais mot de passe, compte désactivé ou verrouillé).
        # 8 = le contrôleur exige la signature LDAP (à voir avec l'informatique).
        resultat = connexion.result or {}
        if resultat.get("result") == 8:
            journal.error("Annuaire : le contrôleur exige une connexion signée/chiffrée (strongerAuthRequired)")
            raise AnnuaireInjoignable("strongerAuthRequired")
        if resultat.get("result") not in (49, None):
            journal.warning("Annuaire : réponse inattendue %s", resultat.get("description"))
    return connexion, bool(accepte)


def _fermer(connexion) -> None:
    try:
        connexion.unbind()
    except Exception:  # pragma: no cover - fermeture best effort
        pass


def verifier(identifiant: str, mot_de_passe: str) -> bool:
    """True si l'AD accepte ce mot de passe pour ce compte (actif, non verrouillé)."""
    # Indispensable : beaucoup d'AD acceptent une connexion « anonyme » avec
    # un mot de passe VIDE ; sans ce contrôle, n'importe qui entrerait.
    if not identifiant or not mot_de_passe:
        return False
    connexion, accepte = _ouvrir(identifiant, mot_de_passe)
    _fermer(connexion)
    return accepte


class IdentifiantsRefuses(Exception):
    """L'AD a refusé l'identifiant ou le mot de passe de l'administrateur."""


def _valeur(entree, attribut: str) -> str:
    valeur = entree.get("attributes", {}).get(attribut)
    if isinstance(valeur, list):
        valeur = valeur[0] if valeur else ""
    return str(valeur or "").strip()


def lister_profils(identifiant: str, mot_de_passe: str) -> list[dict]:
    """
    Tous les comptes PERSONNES ACTIFS de l'AD : [{identifiant, nom, service, email}].
    Lecture seule, avec les droits Windows de la personne qui clique (un
    utilisateur du domaine peut lire l'annuaire) : aucun compte de service à
    stocker. Comptes désactivés et comptes machines écartés.
    """
    if not identifiant or not mot_de_passe:
        raise IdentifiantsRefuses()
    from ldap3.core.exceptions import LDAPException

    connexion, accepte = _ouvrir(identifiant, mot_de_passe)
    try:
        if not accepte:
            raise IdentifiantsRefuses()
        base = _base_de_recherche(_reglages()[1])
        try:
            reponses = connexion.extend.standard.paged_search(
                base, "(&(objectCategory=person)(objectClass=user))",
                attributes=["sAMAccountName", "displayName", "department", "mail", "userAccountControl"],
                paged_size=500, generator=True,
            )
            profils, vus = [], set()
            for entree in reponses:
                if entree.get("type") != "searchResEntry":
                    continue
                compte = _valeur(entree, "sAMAccountName").lower()
                try:
                    desactive = int(_valeur(entree, "userAccountControl") or 0) & 2
                except ValueError:
                    desactive = 0
                if not compte or compte.endswith("$") or desactive or compte in vus:
                    continue
                vus.add(compte)
                profils.append({
                    "identifiant": compte,
                    "nom": _valeur(entree, "displayName") or compte,
                    "service": _valeur(entree, "department"),
                    "email": _valeur(entree, "mail"),
                })
        except LDAPException as exc:
            journal.exception("Lecture de l'annuaire impossible")
            raise AnnuaireInjoignable(str(exc)) from exc
    finally:
        _fermer(connexion)
    journal.info("Annuaire lu par %s : %d profils actifs", identifiant, len(profils))
    return sorted(profils, key=lambda p: p["nom"].lower())
