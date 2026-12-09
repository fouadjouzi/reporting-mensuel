"""
gerer_comptes_locaux.py
-------------------------
Outil reserve a la DSI pour CREER ou RENOUVELER le mot de passe d'un
compte local (voir auth_config.py, section "COMPTES LOCAUX").

POURQUOI CE SCRIPT EXISTE
----------------------------
Les mots de passe ne doivent jamais transiter par un canal qui les
memorise durablement (email, chat, ticket...). Ce script tourne EN LOCAL,
sur le poste de la DSI : le mot de passe n'apparait que sur cet ecran,
le temps de le noter, puis nulle part ailleurs. Seule son EMPREINTE
(non reversible) est destinee a etre collee dans auth_config.py -- jamais
le mot de passe lui-meme.

CE QUE FAIT CE SCRIPT
-------------------------
1. Demande un identifiant de compte (existant ou nouveau).
2. Propose soit de GENERER un mot de passe fort automatiquement, soit
   d'en SAISIR un a la main (saisie masquee, comme un vrai formulaire de
   mot de passe -- rien ne s'affiche pendant la frappe).
3. Calcule le sel et l'empreinte PBKDF2 correspondants (memes parametres
   que auth_config.py -- reutilise directement ses fonctions, aucune
   logique de hachage dupliquee).
4. Affiche :
     - le mot de passe en clair, UNE SEULE FOIS, a noter immediatement
       dans un gestionnaire de mots de passe
     - le bloc de code exact a coller dans auth_config.py (COMPTES_LOCAUX)

CE QUE CE SCRIPT NE FAIT JAMAIS
-----------------------------------
- Il n'ecrit rien dans auth_config.py automatiquement -- vous copiez
  vous-meme le bloc affiche. Une modification manuelle, deliberee, reste
  plus sure qu'un script qui reecrirait seul un fichier source.
- Il n'enregistre rien sur le disque, ni le mot de passe ni l'empreinte.
- Il n'envoie rien sur le reseau.

LANCEMENT
---------
Depuis le dossier frontend/, venv actif :
    python gerer_comptes_locaux.py
"""

from __future__ import annotations

import getpass
import secrets

import auth_config

# Alphabet sans caracteres ambigus (pas de 0/O, 1/l/I) : ce mot de passe
# sera tape a la main par des gens non-techniques, mieux vaut eviter la
# confusion a la lecture ou a la saisie.
_ALPHABET = "ABCDEFGHJKMNPQRSTUVWXYZabcdefghjkmnpqrstuvwxyz23456789"
_SYMBOLES = "!@#%*+-="


def _generer_mot_de_passe(longueur: int = 14) -> str:
    """
    Genere un mot de passe aleatoire fort : au moins une majuscule, une
    minuscule, un chiffre et un symbole -- garanti par construction, pas
    laisse au hasard (un tirage purement aleatoire pourrait par malchance
    n'avoir aucun chiffre).
    """
    while True:
        base = [secrets.choice(_ALPHABET) for _ in range(longueur - 1)]
        base.append(secrets.choice(_SYMBOLES))
        secrets.SystemRandom().shuffle(base)
        mdp = "".join(base)
        if (any(c.islower() for c in mdp) and any(c.isupper() for c in mdp)
                and any(c.isdigit() for c in mdp)):
            return mdp


def _saisir_mot_de_passe() -> str:
    """Saisie masquee (comme un vrai formulaire) avec confirmation."""
    while True:
        mdp1 = getpass.getpass("  Nouveau mot de passe (rien ne s'affiche) : ")
        if len(mdp1) < 10:
            print("  Trop court (minimum 10 caractères). Réessayez.")
            continue
        mdp2 = getpass.getpass("  Confirmez : ")
        if mdp1 != mdp2:
            print("  Les deux saisies ne correspondent pas. Réessayez.")
            continue
        return mdp1


if __name__ == "__main__":
    print("=" * 66)
    print("GESTION DES COMPTES LOCAUX -- réservé à la DSI")
    print("=" * 66)

    print("\nComptes existants :")
    for login, compte in auth_config.COMPTES_LOCAUX.items():
        print(f"  {login:14s} → {compte['nom']} "
              f"({auth_config.libelle_roles(compte['roles'])})")

    print()
    login = input("Identifiant à créer ou renouveler : ").strip().lower()
    if not login:
        print("Identifiant vide, arrêt.")
        raise SystemExit(1)

    deja_present = login in auth_config.COMPTES_LOCAUX
    if deja_present:
        print(f"\nCompte existant : {auth_config.COMPTES_LOCAUX[login]['nom']}")
        nom = input(f"Nom affiché (Entrée pour garder "
                    f"« {auth_config.COMPTES_LOCAUX[login]['nom']} ») : ").strip()
        nom = nom or auth_config.COMPTES_LOCAUX[login]["nom"]
        roles_defaut = ", ".join(auth_config.COMPTES_LOCAUX[login]["roles"])
        roles_saisis = input(f"Rôles séparés par une virgule "
                             f"(Entrée pour garder « {roles_defaut} ») : ").strip()
        roles = ([r.strip().upper() for r in roles_saisis.split(",")]
                 if roles_saisis else auth_config.COMPTES_LOCAUX[login]["roles"])
    else:
        print("\nNouveau compte.")
        nom = input("Nom affiché (ex. « Direction Financière ») : ").strip()
        print(f"Rôles disponibles : {', '.join(auth_config.liste_roles())}")
        roles_saisis = input("Rôle(s) séparés par une virgule : ").strip()
        roles = [r.strip().upper() for r in roles_saisis.split(",") if r.strip()]

    print()
    mode = input("Générer un mot de passe automatiquement, ou le saisir "
                 "vous-même ? [g/s] (défaut g) : ").strip().lower()

    if mode == "s":
        mot_de_passe = _saisir_mot_de_passe()
    else:
        mot_de_passe = _generer_mot_de_passe()

    sel, empreinte = auth_config.hacher_mot_de_passe(mot_de_passe)

    print("\n" + "=" * 66)
    print("MOT DE PASSE -- à noter MAINTENANT dans un gestionnaire de mots")
    print("de passe. Il ne sera plus jamais affiché après cet écran.")
    print("=" * 66)
    print(f"\n  Identifiant   : {login}")
    print(f"  Mot de passe  : {mot_de_passe}")
    print()
    print("=" * 66)
    print("BLOC À COLLER dans auth_config.py, dans COMPTES_LOCAUX")
    print("(remplacez la ligne existante si le compte existait déjà)")
    print("=" * 66)
    print(f'''
    "{login}": {{"sel": "{sel}", "hash": "{empreinte}",
              "nom": "{nom}", "roles": {roles}}},
''')
    print("Une fois collé et le fichier enregistré, redémarrez Streamlit "
          "pour que le changement prenne effet.")
