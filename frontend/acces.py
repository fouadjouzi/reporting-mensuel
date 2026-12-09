"""
================================================================================
 acces.py  --  LISTE DES PERSONNES AUTORISEES (connexion Active Directory)
================================================================================

 LE PRINCIPE, EN UNE PHRASE
 --------------------------
 L'Active Directory dit « c'est bien cette personne » (mot de passe Windows) ;
 CE fichier dit « elle a le droit d'entrer, avec tel role ».
 Un bon mot de passe Windows ne suffit donc pas : il faut figurer dans la
 liste, et y etre « Actif ».

 LES FICHIERS (dossier data/acces/ a la racine du projet)
 ---------------------------------------------------------
   acces.json         les personnes autorisees et leurs roles
   profils_ad.json    le dernier import de l'annuaire (noms, services,
                      e-mails). Importer ne donne AUCUN acces.
   journal_acces.csv  qui a modifie quoi, et quand (une ligne par action)

 Ces trois fichiers contiennent des donnees nominatives : ils restent sur le
 serveur, comme le reste du dossier data/, et ne vont ni dans git ni dans un
 zip partage.

 SECURITE DES ECRITURES
 ----------------------
 - Ecriture « atomique » : on ecrit d'abord un fichier temporaire, puis on
   le met a la place de l'ancien en une seule operation (os.replace). Une
   coupure en plein milieu laisse donc l'ancien fichier intact, jamais un
   fichier a moitie ecrit.
 - Un verrou (threading.Lock) evite que deux administrateurs qui
   enregistrent en meme temps s'ecrasent l'un l'autre : Streamlit fait
   tourner toutes les sessions dans le meme programme Python.
 - Un administrateur ne peut pas retirer son propre acces administrateur
   (ni se supprimer, ni se desactiver) : il ne peut pas s'enfermer dehors.

 Ce module ne depend ni de Streamlit ni de pandas : il se teste seul.
================================================================================
"""

from __future__ import annotations

import csv
import json
import os
import tempfile
import threading
from datetime import datetime
from pathlib import Path

import auth_config

# --- Emplacement des fichiers -------------------------------------------------
# Par defaut : <racine du projet>/data/acces. Modifiable par le .env
# (LEASECO_DOSSIER_ACCES) si l'IT prefere un autre disque.
_RACINE_PROJET = Path(__file__).resolve().parent.parent
DOSSIER = Path(os.environ.get("LEASECO_DOSSIER_ACCES", "").strip()
               or _RACINE_PROJET / "data" / "acces")
FICHIER_ACCES = DOSSIER / "acces.json"
FICHIER_PROFILS = DOSSIER / "profils_ad.json"
FICHIER_JOURNAL = DOSSIER / "journal_acces.csv"

COLONNES_JOURNAL = ["horodatage", "auteur", "action", "identifiant", "detail"]

_VERROU = threading.Lock()


# ==============================================================================
# 1. OUTILS
# ==============================================================================

def normaliser(identifiant: str | None) -> str:
    """
    Ramene toutes les facons de saisir un identifiant a une seule forme.

        "ENTREPRISE\\K.Benali"        -> "k.benali"
        "k.benali@entreprise.local"   -> "k.benali"
        "  K.Benali "          -> "k.benali"
    """
    return (identifiant or "").strip().lower().rsplit("\\", 1)[-1].split("@", 1)[0]


def _maintenant() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def _lire_json(chemin: Path, defaut):
    """Lit un fichier JSON ; renvoie 'defaut' s'il n'existe pas ou est illisible."""
    try:
        return json.loads(chemin.read_text(encoding="utf-8"))
    except FileNotFoundError:
        return defaut
    except Exception:
        # Fichier abime : on ne plante pas l'application, mais on ne donne
        # aucun acces (liste vide). Le compte admin local reste utilisable.
        return defaut


def _ecrire_json_atomique(chemin: Path, contenu) -> None:
    """Ecrit 'contenu' dans 'chemin' sans jamais laisser un fichier a moitie ecrit."""
    chemin.parent.mkdir(parents=True, exist_ok=True)
    descripteur, temporaire = tempfile.mkstemp(
        dir=chemin.parent, prefix=chemin.stem + "_", suffix=".tmp")
    try:
        with os.fdopen(descripteur, "w", encoding="utf-8") as f:
            json.dump(contenu, f, ensure_ascii=False, indent=2)
            f.flush()
            os.fsync(f.fileno())
        os.replace(temporaire, chemin)          # l'echange se fait d'un coup
    finally:
        if os.path.exists(temporaire):
            os.remove(temporaire)


def _tracer(auteur: str, action: str, identifiant: str = "", detail: str = "") -> None:
    """Ajoute une ligne au journal des modifications d'acces."""
    try:
        DOSSIER.mkdir(parents=True, exist_ok=True)
        nouveau = not FICHIER_JOURNAL.exists()
        with open(FICHIER_JOURNAL, "a", newline="", encoding="utf-8-sig") as f:
            ecrivain = csv.writer(f, delimiter=";")
            if nouveau:
                ecrivain.writerow(COLONNES_JOURNAL)
            ecrivain.writerow([_maintenant(), auteur, action, identifiant, detail])
    except Exception:
        pass   # un journal impossible a ecrire ne doit pas bloquer l'administration


def tracer(auteur: str, action: str, identifiant: str = "", detail: str = "") -> None:
    """Version publique de _tracer : sert aussi a l'onglet Administration
    (fermeture de session, export du dossier d'audit)."""
    _tracer(normaliser(auteur), action, normaliser(identifiant), detail)


def roles_valides(roles) -> list[str]:
    """Ne garde que les roles qui existent (roles en vigueur), sans doublon."""
    existants = auth_config.liste_roles()
    return [r for r in dict.fromkeys(roles or []) if r in existants]


# ==============================================================================
# 2. LECTURE
# ==============================================================================

def lire_acces() -> dict[str, dict]:
    """
    Toutes les personnes autorisees : {identifiant: fiche}.

    Une fiche contient : nom, service, email, roles (liste), actif (vrai/faux),
    ajoute_le, ajoute_par, modifie_le, modifie_par.
    """
    contenu = _lire_json(FICHIER_ACCES, {})
    personnes = contenu.get("personnes", {}) if isinstance(contenu, dict) else {}
    return {normaliser(k): v for k, v in personnes.items() if isinstance(v, dict)}


def fiche(identifiant: str) -> dict | None:
    """La fiche d'une personne, ou None si elle n'est pas dans la liste."""
    return lire_acces().get(normaliser(identifiant))


def lire_profils() -> tuple[list[dict], dict]:
    """Dernier import de l'annuaire : (liste des profils, {importe_le, importe_par})."""
    contenu = _lire_json(FICHIER_PROFILS, {})
    if not isinstance(contenu, dict):
        return [], {}
    meta = {k: contenu.get(k, "") for k in ("importe_le", "importe_par")}
    return list(contenu.get("profils", [])), (meta if meta["importe_le"] else {})


def lire_journal(limite: int = 300) -> list[dict]:
    """Journal des modifications, du plus recent au plus ancien."""
    if not FICHIER_JOURNAL.exists():
        return []
    try:
        with open(FICHIER_JOURNAL, newline="", encoding="utf-8-sig") as f:
            lignes = list(csv.DictReader(f, delimiter=";"))
        return list(reversed(lignes))[:limite]
    except Exception:
        return []


# ==============================================================================
# 3. ECRITURE
# ==============================================================================

def _sauver(personnes: dict[str, dict]) -> None:
    _ecrire_json_atomique(FICHIER_ACCES, {"version": 1, "personnes": personnes})


def enregistrer_profils(profils: list[dict], auteur: str) -> int:
    """Memorise le resultat d'un import de l'annuaire. Ne donne aucun acces."""
    with _VERROU:
        _ecrire_json_atomique(FICHIER_PROFILS, {
            "importe_le": _maintenant(), "importe_par": normaliser(auteur),
            "profils": profils,
        })
    _tracer(normaliser(auteur), "import annuaire", "", f"{len(profils)} profils")
    return len(profils)


def donner_acces(personnes_choisies: list[dict], roles: list[str],
                 auteur: str) -> int:
    """
    Donne l'acces (ou remplace les roles) aux personnes choisies.

    'personnes_choisies' : [{identifiant, nom, service, email}], tels que
    renvoyes par l'import de l'annuaire ou saisis a la main.
    Renvoie le nombre de personnes ajoutees ou mises a jour.
    """
    roles = roles_valides(roles)
    if not roles:
        raise ValueError("Choisissez au moins un rôle.")
    auteur = normaliser(auteur)
    n = 0
    with _VERROU:
        personnes = lire_acces()
        for p in personnes_choisies:
            ident = normaliser(p.get("identifiant"))
            if not ident:
                continue
            existante = personnes.get(ident)
            if existante:
                existante.update(roles=roles, actif=True,
                                 modifie_le=_maintenant(), modifie_par=auteur)
                for cle in ("nom", "service", "email"):
                    if p.get(cle):
                        existante[cle] = p[cle]
                action = "acces modifie"
            else:
                personnes[ident] = {
                    "nom": p.get("nom") or ident, "service": p.get("service", ""),
                    "email": p.get("email", ""), "roles": roles, "actif": True,
                    "ajoute_le": _maintenant(), "ajoute_par": auteur,
                    "modifie_le": _maintenant(), "modifie_par": auteur,
                }
                action = "acces donne"
            _tracer(auteur, action, ident, " ".join(roles))
            n += 1
        if n:
            _sauver(personnes)
    return n


def enregistrer_tableau(lignes: list[dict], auteur: str) -> tuple[bool, str]:
    """
    Enregistre le tableau des personnes autorisees tel que l'admin l'a modifie.

    'lignes' : [{identifiant, roles, actif}] -- une ligne absente du tableau
    est une personne supprimee.
    Renvoie (reussi, message a afficher).
    """
    auteur = normaliser(auteur)
    with _VERROU:
        avant = lire_acces()
        apres_lignes = {}
        for ligne in lignes:
            ident = normaliser(ligne.get("identifiant"))
            if ident and ident in avant:
                apres_lignes[ident] = ligne

        # --- Garde-fou : l'admin connecte ne peut pas s'enfermer dehors ------
        moi = avant.get(auteur)
        if moi and "ADMIN" in moi.get("roles", []) and moi.get("actif", True):
            ma_ligne = apres_lignes.get(auteur)
            if (ma_ligne is None or not ma_ligne.get("actif", True)
                    or "ADMIN" not in roles_valides(ma_ligne.get("roles"))):
                return False, ("Vous ne pouvez pas retirer, suspendre ou supprimer "
                               "votre propre accès administrateur. Demandez-le à "
                               "un autre administrateur.")

        # --- Une personne sans role n'aurait acces a rien : on refuse --------
        sans_role = [i for i, l in apres_lignes.items()
                     if not roles_valides(l.get("roles"))]
        if sans_role:
            return False, ("Chaque personne doit garder au moins un rôle "
                           f"({', '.join(sans_role)}). Pour retirer l'accès, "
                           "décochez « Actif » ou supprimez la ligne.")

        modifications = 0
        apres = {}
        for ident, ancienne in avant.items():
            if ident not in apres_lignes:
                _tracer(auteur, "acces supprime", ident,
                        " ".join(ancienne.get("roles", [])))
                modifications += 1
                continue
            ligne = apres_lignes[ident]
            nouvelle = dict(ancienne)
            roles = roles_valides(ligne.get("roles"))
            actif = bool(ligne.get("actif", True))
            changements = []
            if roles != ancienne.get("roles", []):
                changements.append("roles " + " ".join(roles))
            if actif != bool(ancienne.get("actif", True)):
                changements.append("reactive" if actif else "suspendu")
            if changements:
                nouvelle.update(roles=roles, actif=actif,
                                modifie_le=_maintenant(), modifie_par=auteur)
                _tracer(auteur, "acces modifie", ident, ", ".join(changements))
                modifications += 1
            apres[ident] = nouvelle

        if not modifications:
            return True, "Aucune modification à enregistrer."
        _sauver(apres)
    return True, f"{modifications} modification(s) enregistrée(s)."


# ==============================================================================
# 4. ROLES : CREATION, MODIFICATION, SUPPRESSION  (ajoute le 18/10/2026)
# ==============================================================================
# Les roles en vigueur sont lus par auth_config.roles_effectifs() ; ici on les
# ECRIT dans data/acces/roles.json, avec les memes protections que la liste
# des acces (verrou, ecriture atomique, trace de chaque changement).

def _sauver_roles(roles: dict) -> None:
    _ecrire_json_atomique(auth_config.FICHIER_ROLES, {"version": 1, "roles": roles})


def _code_depuis_libelle(libelle: str, existants) -> str:
    """'Contrôle de gestion' -> 'CONTROLE_DE_GESTION' (unique)."""
    import re
    import unicodedata
    sans_accent = unicodedata.normalize("NFKD", libelle).encode("ascii", "ignore").decode()
    code = re.sub(r"[^A-Z0-9]+", "_", sans_accent.upper()).strip("_") or "ROLE"
    base, n = code, 2
    while code in existants:
        code, n = f"{base}_{n}", n + 1
    return code


def _resume(definition: dict) -> str:
    """Description courte d'un role, pour le journal."""
    onglets = ("tous les onglets" if definition["onglets"] == "*"
               else f"{len(definition['onglets'])} onglet(s)")
    actions = [a for a in auth_config.ACTIONS if definition.get(a)]
    return f"{onglets} ; actions : {', '.join(actions) or 'aucune'}"


def creer_role(libelle: str, modele: str | None, auteur: str) -> tuple[bool, str]:
    """Cree un role (vide, ou copie des droits d'un role existant)."""
    libelle = (libelle or "").strip()
    if not libelle:
        return False, "Donnez un nom au rôle."
    with _VERROU:
        roles = auth_config.roles_effectifs()
        # Comparaison sans accents ni majuscules : « Controle » = « Contrôle »
        if _code_depuis_libelle(libelle, {}) in (_code_depuis_libelle(d["libelle"], {})
                                                 for d in roles.values()):
            return False, f"Un rôle s'appelle déjà « {libelle} »."
        code = _code_depuis_libelle(libelle, roles)
        if modele and modele in roles:
            nouveau = dict(roles[modele])
        else:
            nouveau = {"onglets": [], **{a: False for a in auth_config.ACTIONS}}
        nouveau["libelle"] = libelle
        roles[code] = auth_config._nettoyer(nouveau)
        _sauver_roles(roles)
    _tracer(normaliser(auteur), "role cree", code,
            f"{libelle} ({_resume(roles[code])})"
            + (f", copie de {modele}" if modele else ""))
    return True, f"Rôle « {libelle} » créé. Réglez maintenant ses droits ci-dessous."


def modifier_role(code: str, definition: dict, auteur: str) -> tuple[bool, str]:
    """Remplace le nom et les droits d'un role existant (sauf ADMIN, verrouille)."""
    if code == auth_config.ROLE_VERROUILLE:
        return False, "Le rôle Administration est verrouillé : il garde tous les droits."
    with _VERROU:
        roles = auth_config.roles_effectifs()
        if code not in roles:
            return False, "Ce rôle n'existe plus."
        avant = roles[code]
        apres = auth_config._nettoyer(definition)
        if apres == avant:
            return True, "Aucune modification à enregistrer."
        roles[code] = apres
        _sauver_roles(roles)
    # Detail lisible des changements, pour l'audit
    changements = []
    if apres["libelle"] != avant["libelle"]:
        changements.append(f"nom « {avant['libelle']} » → « {apres['libelle']} »")
    if apres["onglets"] != avant["onglets"]:
        def _o(x):
            return "tous" if x == "*" else ", ".join(x) or "aucun"
        changements.append(f"onglets : {_o(avant['onglets'])} → {_o(apres['onglets'])}")
    for action in auth_config.ACTIONS:
        if apres[action] != avant[action]:
            changements.append(f"{action} : {'oui' if apres[action] else 'non'}")
    _tracer(normaliser(auteur), "role modifie", code, " ; ".join(changements))
    return True, (f"Rôle « {apres['libelle']} » enregistré. Les personnes concernées "
                  f"ont leurs nouveaux droits dès leur prochain clic.")


def supprimer_role(code: str, auteur: str) -> tuple[bool, str]:
    """Supprime un role, seulement si plus personne ne l'utilise."""
    if code == auth_config.ROLE_VERROUILLE:
        return False, "Le rôle Administration ne peut pas être supprimé."
    with _VERROU:
        roles = auth_config.roles_effectifs()
        if code not in roles:
            return False, "Ce rôle n'existe plus."
        personnes = [i for i, f in lire_acces().items() if code in f.get("roles", [])]
        comptes = [k for k, c in auth_config.comptes_locaux_effectifs().items()
                   if code in c.get("roles", [])]
        if personnes or comptes:
            return False, ("Ce rôle est encore utilisé ("
                           + ", ".join(personnes + [f"compte local {c}" for c in comptes])
                           + "). Retirez-le d'abord à ces personnes.")
        libelle = roles.pop(code)["libelle"]
        _sauver_roles(roles)
    _tracer(normaliser(auteur), "role supprime", code, libelle)
    return True, f"Rôle « {libelle} » supprimé."


# ==============================================================================
# 5. COMPTES LOCAUX : NOM, ROLES, ACTIVATION  (ajoute le 18/10/2026)
# ==============================================================================

def enregistrer_comptes_locaux(lignes: list[dict], auteur: str) -> tuple[bool, str]:
    """
    Enregistre les modifications du tableau des comptes locaux.
    'lignes' : [{identifiant, nom, roles, actif}]. Les mots de passe ne sont
    pas concernes (ils restent dans auth_config.py).
    """
    auteur = normaliser(auteur)
    with _VERROU:
        avant = auth_config.comptes_locaux_effectifs()
        apres = {}
        changements = []
        for ligne in lignes:
            login = normaliser(ligne.get("identifiant"))
            if login not in avant:
                continue
            if login == auth_config.COMPTE_SECOURS:
                # Verrouille : on refuse clairement toute modification.
                if (roles_valides(ligne.get("roles")) != avant[login]["roles"]
                        or not bool(ligne.get("actif", True))):
                    return False, ("Le compte « admin » est le compte de secours : il "
                                   "garde le rôle Administration et reste actif.")
                continue
            roles = roles_valides(ligne.get("roles"))
            if not roles:
                return False, (f"Le compte « {login} » doit garder au moins un rôle. "
                               f"Pour l'empêcher d'entrer, décochez « Actif ».")
            nouveau = {"nom": str(ligne.get("nom") or avant[login]["nom"]).strip(),
                       "roles": roles, "actif": bool(ligne.get("actif", True))}
            apres[login] = nouveau
            ancien = avant[login]
            detail = []
            if nouveau["nom"] != ancien["nom"]:
                detail.append(f"nom « {ancien['nom']} » → « {nouveau['nom']} »")
            if nouveau["roles"] != ancien["roles"]:
                detail.append("roles " + " ".join(nouveau["roles"]))
            if nouveau["actif"] != ancien["actif"]:
                detail.append("reactive" if nouveau["actif"] else "desactive")
            if detail:
                changements.append((login, ", ".join(detail)))
        if not changements:
            return True, "Aucune modification à enregistrer."
        _ecrire_json_atomique(auth_config.FICHIER_COMPTES_LOCAUX,
                              {"version": 1, "comptes": apres})
    for login, detail in changements:
        _tracer(auteur, "compte local modifie", login, detail)
    return True, (f"{len(changements)} compte(s) local(aux) modifié(s). Les droits "
                  f"s'appliquent dès le clic suivant des personnes connectées.")
