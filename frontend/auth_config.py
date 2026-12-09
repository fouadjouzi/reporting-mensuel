"""
================================================================================
 auth_config.py  --  ROLES ET DROITS D'ACCES
================================================================================

 C'est LE fichier a modifier pour changer ce que chaque ROLE permet (onglets,
 depots, derogations, journal). Aucun droit n'est ecrit en dur ailleurs.

 v2 (17/10/2026) -- QUI A QUEL ROLE
 ----------------------------------
 - Active Directory actif (reglages LDAP_ du .env) : le role de chaque
   personne vient de la LISTE DES ACCES geree dans l'onglet Alimentation
   (acces.py). Les sections "groupes" et "logins" de ROLES ci-dessous ne
   servent plus ; seuls "libelle" (nom affiche) et DROITS comptent.
 - Active Directory inactif : les comptes locaux (section 3) gardent leur
   role, comme avant. Quand l'AD est actif, seul le compte « admin » local
   reste utilisable, en secours.

 PRINCIPE
 --------
 Un role est porte soit par un GROUPE Active Directory, soit par un LOGIN
 individuel. Les deux fonctionnent, et on peut melanger.

 Pourquoi accepter des logins individuels : dans plusieurs directions de LeaseCo,
 une seule personne fait le travail. Creer un groupe AD pour une personne
 unique demande une intervention de l'IT a chaque mouvement de personnel.
 La liste de logins permet de demarrer immediatement.

 RESERVE IMPORTANTE : un login individuel est fragile. Le jour ou la personne
 part ou change de poste, l'acces meurt avec elle et personne ne s'en apercoit
 avant la premiere derogation bloquee. Mettez toujours DEUX logins par role,
 et basculez sur un groupe AD des qu'il y a plus d'une personne.

 GROUPES AD REELS DU DOMAINE entreprise.local
 --------------------------------------
 Releves le 19/08/2026 via `net group /domain` sur dc01.entreprise.local.
 Les groupes cites ci-dessous existent bien ; ceux commentes "A CONFIRMER"
 sont des hypotheses de correspondance metier a valider avant production.
================================================================================
"""

from __future__ import annotations

import os

# ==============================================================================
# 1. LES ROLES
# ==============================================================================
# Chaque role liste les groupes AD qui le portent et/ou les logins individuels.
# La comparaison des groupes est insensible a la casse et aux espaces.

ROLES = {

    # --- Administration technique -------------------------------------------
    # Tous droits. Ce sont les comptes de la DSI qui exploitent l'application.
    "ADMIN": {
        "libelle": "Administration",
        "groupes": [
            "GRP_DSI-ADMIN",     # compte admin DSI
            "GRP_SI",            # equipe SI
        ],
        "logins": [
            # Ajoutez ici vos logins nominatifs (pas les comptes -admin),
            # car c'est avec le compte nominatif que l'on se connectera.
        ],
    },

    # --- Direction Financiere : depose le CMP Ressources ---------------------
    "DIRECTION_FINANCIERE": {
        "libelle": "Direction Financière",
        "groupes": [
            "GRP_DFC",           # Direction Financiere et Comptable
            "GRP_Finance",
            "GRP_Comptabilité",
        ],
        "logins": [],
    },

    # --- Service LLD : depose le fichier LLD ---------------------------------
    "LLD": {
        "libelle": "Service LLD",
        "groupes": [
            "GRP_LLD",
        ],
        "logins": [],
    },

    # --- DRC : saisit les derogations sur les categories de risque -----------
    #
    # GROUPE NON IDENTIFIE A CE JOUR.
    #
    # Aucun groupe de l'annuaire ne s'appelle explicitement "DRC", et
    # GRP_Engagement a ete ecarte. Plutot que de laisser une hypothese fausse
    # dans le code, la liste reste VIDE : c'est le role qui ecrit en base,
    # une erreur de rattachement y coute plus cher qu'ailleurs.
    #
    # Deux facons de le renseigner, sans modifier ce fichier :
    #   set LEASECO_ROLE_DRC_GROUPES=GRP_Recouvrement
    #   set LEASECO_ROLE_DRC_LOGINS=k.benali,votre.login
    #
    # Pour trouver le bon groupe, voir la commande `net user <login> /domain`
    # decrite dans le README.
    "DRC": {
        "libelle": "Recouvrement et Contentieux",
        "groupes": [],
        "logins": [],
    },

    # --- Direction generale et comite executif -------------------------------
    # Consultation integrale, aucune ecriture.
    "DIRECTION": {
        "libelle": "Direction générale",
        "groupes": [
            "GRP_DG",
            "COMEX",
            "GRP_Managers",
        ],
        "logins": [],
    },

    # --- Audit ---------------------------------------------------------------
    # Consultation integrale, y compris le journal des depots.
    "AUDIT": {
        "libelle": "Audit et contrôle",
        "groupes": [
            "GRP_AuditRSSI",
            "GRP_ADAuditAdmin",
        ],
        "logins": [],
    },

    # --- Back Office reporting ------------------------------------------------
    "BACK_OFFICE": {
        "libelle": "Back Office",
        "groupes": [
            "GRP_BO_Reporting",
            "GRP_BO",
            "GRP_BO_Central",
        ],
        "logins": [],
    },

    # --- Consultation de base -------------------------------------------------
    # Filet de securite : tout utilisateur authentifie du domaine tombe ici
    # s'il n'appartient a aucun des groupes ci-dessus.
    "CONSULTATION": {
        "libelle": "Consultation",
        "groupes": [
            "LEASECO_USERS",
            "GRP_UTILISATEURS",
            "Utilisa. du domaine",  # groupe par defaut du domaine
            "GRP_Commerciale",
        ],
        "logins": [],
    },
}


# ==============================================================================
# 2. LES DROITS ATTACHES A CHAQUE ROLE
# ==============================================================================
# onglets       : liste des onglets visibles, ou "*" pour tous
# importer_cmp  : peut deposer le classeur CMP Ressources
# importer_lld  : peut deposer le classeur LLD
# deroger       : peut saisir des derogations sur les categories de risque
# voir_journal  : (historique, plus utilise depuis la v2)
# administrer   : voit l'onglet Administration en entier (acces des
#                 utilisateurs, sessions en cours, journaux d'audit, etat)
# voir_audit    : voit l'onglet Administration en LECTURE SEULE (journaux
#                 d'audit et tableau des droits), sans pouvoir rien modifier.
#                 Exemple : passer "voir_audit" a True pour le role AUDIT
#                 permet a l'audit interne de consulter les journaux seul.

# Noms exacts des onglets, tels qu'ils apparaissent dans app.py.
TOUS_ONGLETS = [
    "Vue d'ensemble", "Approbations", "Mises en force", "Stock & Encours",
    "Recouvrement", "Qualité d'acceptation", "CMP Ressources", "LLD",
    "Budget & Écarts", "Données", "Alimentation",
]

DROITS = {
    "ADMIN": {
        "onglets": "*",
        "importer_cmp": True, "importer_lld": True,
        "deroger": True, "voir_journal": True,
        "administrer": True, "voir_audit": True,
    },
    "DIRECTION_FINANCIERE": {
        "onglets": "*",
        "importer_cmp": True, "importer_lld": False,
        "deroger": False, "voir_journal": True,
        "administrer": False, "voir_audit": False,
    },
    "LLD": {
        "onglets": ["Vue d'ensemble", "Approbations", "Mises en force",
                    "Stock & Encours", "Recouvrement", "Qualité d'acceptation",
                    "CMP Ressources", "LLD", "Budget & Écarts", "Données", "Alimentation"],
        "importer_cmp": False, "importer_lld": True,
        "deroger": False, "voir_journal": True,
        "administrer": False, "voir_audit": False,
    },
    "DRC": {
        "onglets": "*",
        "importer_cmp": False, "importer_lld": False,
        "deroger": True, "voir_journal": True,
        "administrer": False, "voir_audit": False,
    },
    "DIRECTION": {
        "onglets": "*",
        "importer_cmp": False, "importer_lld": False,
        "deroger": False, "voir_journal": True,
        "administrer": False, "voir_audit": False,
    },
    "AUDIT": {
        "onglets": "*",
        "importer_cmp": False, "importer_lld": False,
        "deroger": False, "voir_journal": True,
        "administrer": False, "voir_audit": False,
    },
    "BACK_OFFICE": {
        "onglets": ["Vue d'ensemble", "Approbations", "Mises en force",
                    "Stock & Encours", "Recouvrement", "Qualité d'acceptation",
                    "CMP Ressources", "LLD", "Budget & Écarts", "Données"],
        "importer_cmp": False, "importer_lld": False,
        "deroger": False, "voir_journal": False,
        "administrer": False, "voir_audit": False,
    },
    "CONSULTATION": {
        "onglets": ["Vue d'ensemble", "Approbations", "Mises en force",
                    "Stock & Encours", "Recouvrement", "Qualité d'acceptation",
                    "CMP Ressources", "LLD", "Budget & Écarts", "Données"],
        "importer_cmp": False, "importer_lld": False,
        "deroger": False, "voir_journal": False,
        "administrer": False, "voir_audit": False,
    },
}

# Role attribue a un utilisateur authentifie qui n'appartient a aucun groupe
# reconnu. Le mettre a None interdirait l'acces ; on prefere la consultation,
# quitte a restreindre plus tard une fois les groupes stabilises.
ROLE_PAR_DEFAUT = "CONSULTATION"


# ==============================================================================
# 2 bis. SURCHARGE PAR VARIABLES D'ENVIRONNEMENT
# ==============================================================================
# Chaque role peut etre complete sans editer ce fichier :
#
#   set LEASECO_ROLE_DRC_GROUPES=GRP_Recouvrement
#   set LEASECO_ROLE_DRC_LOGINS=k.benali,votre.login
#   set LEASECO_ROLE_ADMIN_LOGINS=votre.login
#
# Interet : le meme code tourne en test et en production, seule la
# configuration change. C'est le meme principe que le .env du backend pour
# les identifiants de bases.
#
# Les valeurs fournies s'AJOUTENT a celles declarees ci-dessus, elles ne les
# remplacent pas : on ne perd jamais un rattachement en ajoutant une variable.

def _liste_env(nom: str) -> list[str]:
    """Lit une variable d'environnement sous forme de liste separee par des virgules."""
    brut = os.environ.get(nom, "")
    return [element.strip() for element in brut.split(",") if element.strip()]


for _nom_role in ROLES:
    for _cle in ("groupes", "logins"):
        _ajouts = _liste_env(f"LEASECO_ROLE_{_nom_role}_{_cle.upper()}")
        for _valeur in _ajouts:
            if _valeur not in ROLES[_nom_role][_cle]:
                ROLES[_nom_role][_cle].append(_valeur)


def roles_non_configures() -> list[str]:
    """
    Roles qui n'ont ni groupe ni login : personne ne peut les obtenir.

    L'application le signale dans la barre laterale des administrateurs,
    pour qu'un role oublie ne passe pas inapercu jusqu'au jour ou quelqu'un
    en a besoin.
    """
    return [nom for nom, definition in ROLES.items()
            if not definition["groupes"] and not definition["logins"]]


# ==============================================================================
# 3. MODE BAC A SABLE (developpement sans annuaire)
# ==============================================================================
# Tant que le mot de passe du compte technique n'est pas fourni, on ne peut
# pas interroger l'AD. Ce mode permet de developper et de faire une demo.
#
# Il s'active TOUT SEUL quand la configuration LDAP est absente, et
# l'application l'annonce en rouge sur l'ecran de connexion : impossible de
# le laisser actif en production sans s'en apercevoir.
#
# ATTENTION : ces mots de passe sont en clair. Ils ne servent qu'a la
# demonstration et ne donnent acces a aucune donnee reelle tant que la
# connexion aux bases n'est pas branchee.

# ==============================================================================
# 3. COMPTES LOCAUX (en attendant l'Active Directory -- v2)
# ==============================================================================
# Tant que l'annuaire AD n'est pas branche (configuration LDAP absente), on
# utilise des COMPTES PARTAGES NON NOMINATIFS, un par role -- methode
# intentionnelle et temporaire, pas un simple mode de demonstration : c'est
# la vraie facon de se connecter tant que le AD n'est pas raccorde en v2.
#
# SECURITE (26/08/2026) -- ce qui a change et pourquoi :
#   Avant, les mots de passe vivaient EN CLAIR dans ce fichier ("mdp": "admin"),
#   compares texte contre texte a la connexion. Deux problemes : (1) n'importe
#   qui pouvant lire ce fichier source (ou son historique de versions) lit
#   aussi tous les mots de passe, (2) les mots de passe eux-memes etaient
#   triviaux (identiques au login).
#
#   Desormais, seule une EMPREINTE (hash sale, PBKDF2-HMAC-SHA256, 200 000
#   iterations) est stockee -- jamais le mot de passe. Meme quelqu'un qui lit
#   ce fichier en entier ne peut pas retrouver le mot de passe original : le
#   hash n'est pas reversible. La verification se fait en recalculant
#   l'empreinte du mot de passe saisi et en la comparant a celle stockee ici
#   (voir verifier_mot_de_passe() plus bas) -- jamais de comparaison directe
#   de texte.
#
# POUR CHANGER UN MOT DE PASSE : relancez la fonction hacher_mot_de_passe()
# (definie plus bas) avec le nouveau mot de passe, et remplacez le sel et le
# hash correspondants ci-dessous. Rien d'autre a toucher.

import hashlib
import secrets as _secrets

ITERATIONS_PBKDF2 = 200_000


def hacher_mot_de_passe(mot_de_passe: str, sel: str | None = None) -> tuple[str, str]:
    """
    Calcule (sel, empreinte) pour un mot de passe -- a utiliser UNE FOIS,
    a la main, pour creer ou changer un compte local. Le sel est genere
    aleatoirement si non fourni (toujours le cas pour un nouveau mot de
    passe ; ne le fournir que pour retrouver la meme empreinte a des fins
    de verification/tests).
    """
    sel = sel or _secrets.token_hex(16)
    empreinte = hashlib.pbkdf2_hmac(
        "sha256", mot_de_passe.encode("utf-8"), bytes.fromhex(sel), ITERATIONS_PBKDF2)
    return sel, empreinte.hex()


def verifier_mot_de_passe(login: str, mot_de_passe: str) -> bool:
    """
    Verifie un mot de passe saisi contre l'empreinte stockee, SANS jamais
    comparer de texte en clair. secrets.compare_digest() est une
    comparaison a "temps constant" : une comparaison texte normale
    (mot_de_passe == autre) s'arrete des la premiere difference trouvee,
    ce qui fuit une information infime mais mesurable (le temps de reponse
    varie selon combien de caracteres corrects ont ete devines) --
    negligeable ici vu le contexte, mais une bonne habitude a prendre des
    qu'on touche a de l'authentification.
    """
    compte = COMPTES_LOCAUX.get((login or "").strip().lower())
    if not compte:
        return False
    _, empreinte_saisie = hacher_mot_de_passe(mot_de_passe, sel=compte["sel"])
    return _secrets.compare_digest(empreinte_saisie, compte["hash"])


COMPTES_LOCAUX = {
    "admin": {"sel": "0a1430a49a5f57cc47be525a9d452e24",
              "hash": "491175be801b127d501591e5910a8fcf63041abf4addfe84a8cf28b273bbb96b",
              "nom": "Compte administrateur", "roles": ["ADMIN"]},
    "dfc": {"sel": "40c7194ffadd3d5968fd8fcaf9c9156c",
            "hash": "fb43f54313fba1b89c9c69690011a3ae3347c81f75792701343b9dc770719fe7",
            "nom": "Direction Financière", "roles": ["DIRECTION_FINANCIERE"]},
    "drc": {"sel": "914f5b2768541641b7c49ab79f5a3ceb",
            "hash": "baf95ddb59d9e1eb08389bf2f1a05368e474166d2c0d2ff1a8849b72e130982e",
            "nom": "Utilisateur DRC", "roles": ["DRC"]},
    "lld": {"sel": "33ae29e817ffed5383108f18011208dd",
            "hash": "3c9a586d233c5886bbdcba845563538a8695c5bd080fb2c8f598b1397e492550",
            "nom": "Service LLD", "roles": ["LLD"]},
    "consultation": {"sel": "8eb4923236e3295684976604f85a6e95",
                     "hash": "9c4f97416ad20e6c287481611bb13b6b280e7f8168a72fd7243bede047c2c01c",
                     "nom": "Consultation", "roles": ["CONSULTATION"]},
}

# Alias conserve pour compatibilite : tout code qui referencerait encore
# l'ancien nom continue de fonctionner, pointe vers la meme structure.
COMPTES_DEMO = COMPTES_LOCAUX


# ==============================================================================
# 4. RESOLUTION DES ROLES
# ==============================================================================

def _normaliser(texte: str) -> str:
    """Met en minuscules et retire les espaces superflus, pour comparer."""
    return str(texte or "").strip().lower()


def roles_de(login: str, groupes: list[str]) -> list[str]:
    """
    Determine les roles d'un utilisateur a partir de son login et de ses
    groupes AD.

    Un utilisateur peut cumuler plusieurs roles : ses droits sont alors
    l'UNION des droits de chacun. C'est ce qui vous permet de vous attribuer
    a la fois DRC, Direction Financiere et LLD pour tester, en inscrivant
    simplement votre login dans les trois.
    """
    login_norm = _normaliser(login)
    groupes_norm = {_normaliser(g) for g in (groupes or [])}
    # Un groupe AD peut arriver sous la forme "ENTREPRISE\\GRP_SI" : on garde la
    # partie apres l'antislash pour comparer.
    groupes_norm |= {g.split("\\")[-1] for g in groupes_norm}

    trouves = []
    for nom_role, definition in ROLES.items():
        par_groupe = any(_normaliser(g) in groupes_norm
                         for g in definition.get("groupes", []))
        par_login = any(_normaliser(l) == login_norm
                        for l in definition.get("logins", []))
        if par_groupe or par_login:
            trouves.append(nom_role)

    if not trouves and ROLE_PAR_DEFAUT:
        trouves = [ROLE_PAR_DEFAUT]
    return trouves


# ==============================================================================
# 5. ROLES MODIFIABLES DEPUIS L'INTERFACE  (ajoute le 18/10/2026)
# ==============================================================================
# Les dictionnaires ROLES et DROITS ci-dessus ne sont plus que le MODELE DE
# DEPART. Des qu'un administrateur cree ou modifie un role dans l'onglet
# Administration, l'ensemble des roles est enregistre dans le fichier
# data/acces/roles.json, et c'est CE FICHIER qui fait foi.
#
#   - Pas de fichier (premiere installation) -> on utilise ROLES + DROITS.
#   - Fichier abime ou illisible             -> idem, par prudence : on ne
#                                               bloque pas l'application.
#   - Le role ADMIN est VERROUILLE : il garde toujours tous les droits, quel
#     que soit le contenu du fichier. Sinon une fausse manipulation pourrait
#     retirer a tout le monde l'acces a l'administration.

import json
from pathlib import Path

DOSSIER_ACCES = Path(os.environ.get("LEASECO_DOSSIER_ACCES", "").strip()
                     or Path(__file__).resolve().parent.parent / "data" / "acces")
FICHIER_ROLES = DOSSIER_ACCES / "roles.json"

ROLE_VERROUILLE = "ADMIN"

# Les actions qu'un role peut autoriser, avec leur libelle a l'ecran.
ACTIONS = {
    "importer_cmp": "Déposer le classeur CMP Ressources",
    "importer_lld": "Déposer le classeur LLD",
    "deroger": "Saisir des dérogations sur les catégories de risque",
    "voir_audit": "Consulter l'onglet Administration en lecture (journaux d'audit)",
    "administrer": "Administrer l'application (accès, rôles, sessions)",
}

_cache_roles = {"date_fichier": None, "roles": None}


def _roles_par_defaut() -> dict:
    """Les roles tels que definis dans ce fichier (modele de depart)."""
    roles = {}
    for code, role in ROLES.items():
        droits = DROITS.get(code, {})
        roles[code] = {"libelle": role.get("libelle", code),
                       "onglets": droits.get("onglets", [])}
        for action in ACTIONS:
            roles[code][action] = bool(droits.get(action, False))
    return roles


def _nettoyer(definition: dict) -> dict:
    """Garde uniquement des valeurs valides (texte, onglets existants, oui/non)."""
    onglets = definition.get("onglets", [])
    if onglets != "*":
        onglets = [o for o in TOUS_ONGLETS if o in (onglets or [])]
    propre = {"libelle": str(definition.get("libelle", "")).strip() or "Sans nom",
              "onglets": onglets}
    for action in ACTIONS:
        propre[action] = bool(definition.get(action, False))
    return propre


def roles_effectifs() -> dict:
    """
    Tous les roles en vigueur : {code: {libelle, onglets, importer_cmp, ...}}.

    Le fichier n'est relu que s'il a change (on compare sa date de
    modification) : cette fonction est appelee a chaque clic.
    """
    try:
        date_fichier = FICHIER_ROLES.stat().st_mtime
    except OSError:
        return _roles_par_defaut()
    if _cache_roles["date_fichier"] == date_fichier:
        return {k: dict(v) for k, v in _cache_roles["roles"].items()}
    try:
        contenu = json.loads(FICHIER_ROLES.read_text(encoding="utf-8"))
        roles = {str(code): _nettoyer(d) for code, d in contenu["roles"].items()}
    except Exception:
        return _roles_par_defaut()
    roles[ROLE_VERROUILLE] = _roles_par_defaut()[ROLE_VERROUILLE]   # verrou
    _cache_roles.update(date_fichier=date_fichier, roles=roles)
    return {k: dict(v) for k, v in roles.items()}


def liste_roles() -> dict:
    """{code: libelle} de tous les roles en vigueur, dans l'ordre."""
    return {code: d["libelle"] for code, d in roles_effectifs().items()}


def libelle_role(code: str) -> str:
    return roles_effectifs().get(code, {}).get("libelle", code)


# --- Comptes locaux : nom, roles et activation modifiables (18/10/2026) -------
# Les mots de passe (empreintes) restent dans COMPTES_LOCAUX ci-dessus. Le NOM,
# les ROLES et l'ACTIVATION de chaque compte peuvent etre changes depuis
# l'onglet Administration : ils sont alors enregistres dans
# data/acces/comptes_locaux.json, qui prime sur les valeurs ci-dessus.
# Le compte « admin » est verrouille (role Administration, toujours actif) :
# c'est l'entree de secours.

FICHIER_COMPTES_LOCAUX = DOSSIER_ACCES / "comptes_locaux.json"
COMPTE_SECOURS = "admin"
_cache_comptes = {"date_fichier": None, "comptes": None}


def comptes_locaux_effectifs() -> dict:
    """{login: {nom, roles, actif}} -- sans les empreintes de mot de passe."""
    base = {login: {"nom": c["nom"], "roles": list(c["roles"]), "actif": True}
            for login, c in COMPTES_LOCAUX.items()}
    try:
        date_fichier = FICHIER_COMPTES_LOCAUX.stat().st_mtime
    except OSError:
        return base
    if _cache_comptes["date_fichier"] != date_fichier:
        try:
            contenu = json.loads(FICHIER_COMPTES_LOCAUX.read_text(encoding="utf-8"))
            _cache_comptes.update(date_fichier=date_fichier,
                                  comptes=dict(contenu.get("comptes", {})))
        except Exception:
            return base
    for login, modif in (_cache_comptes["comptes"] or {}).items():
        if login in base and login != COMPTE_SECOURS and isinstance(modif, dict):
            if str(modif.get("nom", "")).strip():
                base[login]["nom"] = str(modif["nom"]).strip()
            if isinstance(modif.get("roles"), list):
                base[login]["roles"] = [str(r) for r in modif["roles"]]
            base[login]["actif"] = bool(modif.get("actif", True))
    return base


def compte_local(login: str) -> dict | None:
    """Le compte local en vigueur (nom, roles, actif), ou None s'il n'existe pas."""
    return comptes_locaux_effectifs().get((login or "").strip().lower())


def droits_de(roles: list[str]) -> dict:
    """
    Fusionne les droits de plusieurs roles.

    Regle de fusion : le droit le plus permissif l'emporte. Quelqu'un qui est
    a la fois consultant et DRC est DRC. C'est la regle attendue : on ne
    retire pas a une personne un droit que l'un de ses rattachements lui
    accorde.
    """
    resultat = {
        "onglets": set(), "importer_cmp": False, "importer_lld": False,
        "deroger": False, "voir_journal": False,
        "administrer": False, "voir_audit": False,
    }
    tous = False

    en_vigueur = roles_effectifs()
    for role in roles or []:
        d = en_vigueur.get(role)
        if not d:
            continue
        if d["onglets"] == "*":
            tous = True
        else:
            resultat["onglets"] |= set(d["onglets"])
        for cle in ("importer_cmp", "importer_lld", "deroger", "voir_journal",
                    "administrer", "voir_audit"):
            resultat[cle] = resultat[cle] or d.get(cle, False)

    # On restitue les onglets dans l'ordre de TOUS_ONGLETS, pas dans l'ordre
    # aleatoire d'un ensemble : la barre d'onglets doit rester stable d'un
    # utilisateur a l'autre.
    if tous:
        resultat["onglets"] = list(TOUS_ONGLETS)
    else:
        resultat["onglets"] = [o for o in TOUS_ONGLETS if o in resultat["onglets"]]
    return resultat


def libelle_roles(roles: list[str]) -> str:
    """Libelles lisibles des roles, pour affichage dans la barre laterale."""
    en_vigueur = roles_effectifs()
    noms = [en_vigueur.get(r, {}).get("libelle", r) for r in roles or []]
    return " · ".join(noms) if noms else "Aucun rôle"
