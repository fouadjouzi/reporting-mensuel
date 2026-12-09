"""
================================================================================
 ecran_acces.py  --  ECRAN « ACCES DES UTILISATEURS » (onglet Alimentation)
================================================================================

 Reserve au role Administration. Meme fonctionnement que dans LeaseCo Atlas :

   1. IMPORTER les profils de l'Active Directory. L'administrateur saisit
      SON mot de passe Windows, qui sert uniquement a cette lecture et n'est
      pas enregistre. Importer ne donne aucun acces.
   2. DONNER L'ACCES : rechercher, filtrer par service, cocher des personnes,
      choisir le ou les roles, puis « Donner l'accès ».
   3. MODIFIER la liste des personnes autorisees : changer les roles,
      decocher « Actif » pour suspendre, supprimer une ligne, puis
      « Enregistrer ».

 La logique (lecture, ecriture, garde-fous) est dans acces.py ; ce fichier
 ne fait que l'affichage. Les deux applications (app_mois.py et app.py)
 appellent la meme fonction afficher().
================================================================================
"""

from __future__ import annotations

import pandas as pd
import streamlit as st

import acces
import annuaire
import auth_config

_SANS_SERVICE = "(sans service)"


def _libelle_role(code: str) -> str:
    return auth_config.libelle_role(code)


def _message_flash() -> None:
    """Affiche (une seule fois) le resultat de la derniere action."""
    message = st.session_state.pop("acces_message", None)
    if message:
        niveau, texte = message
        getattr(st, niveau)(texte)


# ------------------------------------------------------------------------------
# 1. Import des profils
# ------------------------------------------------------------------------------

def _importer(auteur: str) -> None:
    """
    Fonction appelee au clic sur « Importer » (avant le reaffichage).
    Le mot de passe est RETIRE de la memoire de la session des sa lecture.
    """
    identifiant = acces.normaliser(st.session_state.get("import_ad_identifiant", ""))
    mot_de_passe = st.session_state.get("import_ad_mdp", "")
    st.session_state["import_ad_mdp"] = ""      # champ vide aussitot lu
    try:
        profils = annuaire.lister_profils(identifiant, mot_de_passe)
    except annuaire.IdentifiantsRefuses:
        st.session_state["acces_message"] = (
            "error", "Identifiant ou mot de passe Windows incorrect.")
        return
    except annuaire.AnnuaireInjoignable:
        st.session_state["acces_message"] = (
            "error", "L'annuaire ne répond pas pour le moment. Réessayez dans "
                     "quelques minutes ; si le problème persiste, prévenez "
                     "l'équipe informatique.")
        return
    finally:
        mot_de_passe = ""
    n = acces.enregistrer_profils(profils, auteur)
    st.session_state["acces_message"] = (
        "success", f"{n} profils importés. Aucun accès n'a été donné : "
                   f"choisissez maintenant les personnes à autoriser.")


def _bloc_import(utilisateur: dict, profils: list[dict], meta: dict) -> None:
    with st.expander("1. Importer les profils de l'Active Directory",
                     expanded=not profils):
        st.markdown(
            "Lit la liste des personnes **actives** de l'annuaire, avec **votre** "
            "compte Windows. Votre mot de passe sert uniquement à cette lecture : "
            "il n'est pas enregistré. **Importer ne donne aucun accès.**")
        if meta:
            st.caption(f"Dernier import : {meta['importe_le']} par "
                       f"{meta['importe_par']} — {len(profils)} profils.")
        if not annuaire.actif():
            st.info("Disponible quand l'Active Directory est activé "
                    "(réglages LDAP_ du fichier .env).")
            return
        with st.form("import_ad", border=False):
            c1, c2 = st.columns(2)
            c1.text_input(
                "Votre identifiant Windows", key="import_ad_identifiant",
                value=utilisateur["login"] if utilisateur.get("source") == "ad" else "",
                placeholder="ex. prenom.nom")
            c2.text_input("Votre mot de passe Windows", type="password",
                          key="import_ad_mdp")
            st.form_submit_button(
                "Importer tous les profils de l'Active Directory",
                on_click=_importer, args=(utilisateur["login"],),
                icon=":material/download:")


# ------------------------------------------------------------------------------
# 2. Affectation des acces
# ------------------------------------------------------------------------------

def _bloc_affectation(utilisateur: dict, profils: list[dict]) -> None:
    autorises = acces.lire_acces()
    with st.expander("2. Donner l'accès à des personnes", expanded=bool(profils)):
        if not profils:
            st.info("Importez d'abord les profils (étape 1), ou ajoutez une "
                    "personne à la main ci-dessous.")
        else:
            c1, c2 = st.columns([2, 1])
            recherche = c1.text_input(
                "Rechercher", key="acces_recherche",
                placeholder="nom, identifiant ou e-mail").strip().lower()
            services = sorted({p.get("service") or _SANS_SERVICE for p in profils})
            service = c2.selectbox("Service", ["Tous les services"] + services,
                                   key="acces_service")

            affiches = [
                p for p in profils
                if (service == "Tous les services"
                    or (p.get("service") or _SANS_SERVICE) == service)
                and (not recherche or recherche in
                     f"{p.get('nom', '')} {p['identifiant']} {p.get('email', '')}".lower())
            ]
            # « tour » : voir la remise a zero apres « Donner l'accès ».
            tour = st.session_state.get("acces_tour", 0)
            tout = st.checkbox("Cocher toutes les personnes affichées",
                               key=f"acces_tout_{tour}")
            st.caption(f"{len(affiches)} personne(s) affichée(s) sur {len(profils)}.")

            tableau = pd.DataFrame([{
                "Choisir": tout,
                "Nom": p.get("nom", ""),
                "Identifiant": p["identifiant"],
                "Service": p.get("service", ""),
                "E-mail": p.get("email", ""),
                "Déjà autorisé": ("oui" if p["identifiant"] in autorises else ""),
            } for p in affiches],
                columns=["Choisir", "Nom", "Identifiant", "Service", "E-mail",
                         "Déjà autorisé"])
            # La cle change avec le filtre : la selection repart a zero quand
            # on change de recherche, ce qui evite de donner un acces a une
            # personne cochee puis masquee par le filtre.
            # CHANGE le 09/11/2026 : + un numero de « tour », augmente apres
            # chaque « Donner l'accès ». Avant, apres le clic, le tableau
            # gardait les personnes cochees (meme cle) et le bouton affichait
            # encore « Donner l'accès (n) » : on repart maintenant d'un
            # tableau vierge.
            cle = f"acces_choix_{hash((recherche, service, tout, tour))}"
            choix = st.data_editor(
                tableau, key=cle, hide_index=True, width="stretch",
                disabled=["Nom", "Identifiant", "Service", "E-mail", "Déjà autorisé"],
                column_config={"Choisir": st.column_config.CheckboxColumn(width="small")},
                height=min(38 + 35 * max(len(tableau), 1), 420))

            roles = st.multiselect(
                "Rôle(s) à donner", options=list(auth_config.liste_roles()),
                placeholder="Choisir un ou plusieurs rôles",
                default=[r for r in [auth_config.ROLE_PAR_DEFAUT] if r in auth_config.liste_roles()], format_func=_libelle_role,
                key=f"acces_roles_{tour}",
                help="Les droits de chaque rôle sont définis dans auth_config.py. "
                     "Pour une personne déjà autorisée, ses rôles sont remplacés.")
            choisis_id = set(choix.loc[choix["Choisir"], "Identifiant"])
            if st.button(f"Donner l'accès ({len(choisis_id)})", type="primary",
                         disabled=not choisis_id or not roles,
                         key="acces_donner"):
                choisis = [p for p in affiches if p["identifiant"] in choisis_id]
                n = acces.donner_acces(choisis, roles, utilisateur["login"])
                st.session_state["acces_message"] = (
                    "success", f"Accès donné à {n} personne(s) : "
                               f"{', '.join(_libelle_role(r) for r in roles)}.")
                # Remise a zero du formulaire (voir « tour » plus haut) :
                # tableau decoche, case « Cocher toutes » decochee, roles
                # revenus au choix par defaut.
                st.session_state["acces_tour"] = tour + 1
                st.session_state.pop(cle, None)
                st.session_state.pop(f"acces_tout_{tour}", None)
                st.session_state.pop(f"acces_roles_{tour}", None)
                st.rerun()

        # Secours : ajouter une personne sans passer par l'import (annuaire
        # inaccessible, ou liste preparee avant l'activation de l'AD).
        st.markdown("**Ajouter une personne à la main**")
        with st.form("acces_manuel", border=False, clear_on_submit=True):
            c1, c2, c3 = st.columns([1, 1.3, 1.3])
            ident = c1.text_input("Identifiant Windows", placeholder="prenom.nom")
            nom = c2.text_input("Nom affiché", placeholder="Prénom Nom")
            roles_m = c3.multiselect("Rôle(s)", options=list(auth_config.liste_roles()),
                                     placeholder="Choisir un ou plusieurs rôles",
                                     format_func=_libelle_role)
            if st.form_submit_button("Ajouter"):
                if not acces.normaliser(ident) or not roles_m:
                    st.session_state["acces_message"] = (
                        "warning", "Indiquez un identifiant et au moins un rôle.")
                else:
                    acces.donner_acces([{"identifiant": ident, "nom": nom.strip()}],
                                       roles_m, utilisateur["login"])
                    st.session_state["acces_message"] = (
                        "success", f"Accès donné à {acces.normaliser(ident)}.")
                st.rerun()


# ------------------------------------------------------------------------------
# 3. Personnes autorisees
# ------------------------------------------------------------------------------

def _bloc_autorises(utilisateur: dict) -> None:
    st.markdown("**Personnes autorisées**")
    personnes = acces.lire_acces()
    if not personnes:
        st.info("Personne n'est encore autorisé. Tant que la liste est vide et "
                "l'Active Directory actif, seul le compte « admin » local peut "
                "entrer.")
        return

    tableau = pd.DataFrame([{
        "Identifiant": ident,
        "Nom": f.get("nom", ""),
        "Service": f.get("service", ""),
        "Rôles": list(f.get("roles", [])),
        "Actif": bool(f.get("actif", True)),
        "Modifié le": f.get("modifie_le", ""),
        "Par": f.get("modifie_par", ""),
    } for ident, f in sorted(personnes.items(), key=lambda x: x[1].get("nom", x[0]).lower())])

    st.caption("Modifiez les rôles, décochez « Actif » pour suspendre un accès, "
               "ou sélectionnez une ligne puis la corbeille pour le supprimer. "
               "Rien n'est appliqué avant « Enregistrer ».")
    edite = st.data_editor(
        tableau, key="acces_table", hide_index=True, width="stretch",
        num_rows="delete",
        disabled=["Identifiant", "Nom", "Service", "Modifié le", "Par"],
        column_config={
            "Rôles": st.column_config.MultiselectColumn(
                options=list(auth_config.liste_roles()), format_func=_libelle_role,
                width="large"),
            "Actif": st.column_config.CheckboxColumn(width="small"),
        })

    if st.button("Enregistrer", type="primary", key="acces_enregistrer",
                 icon=":material/save:"):
        lignes = [{"identifiant": l["Identifiant"],
                   "roles": list(l["Rôles"] or []),
                   "actif": bool(l["Actif"])}
                  for l in edite.to_dict("records")]
        ok, message = acces.enregistrer_tableau(lignes, utilisateur["login"])
        st.session_state["acces_message"] = ("success" if ok else "error", message)
        st.session_state.pop("acces_table", None)
        st.rerun()


# ------------------------------------------------------------------------------
# Point d'entree
# ------------------------------------------------------------------------------

def _bloc_comptes_locaux(utilisateur: dict) -> None:
    """Nom, roles et activation des comptes locaux (pas les mots de passe)."""
    st.markdown("**Comptes locaux**")
    actif_ad = annuaire.actif()
    st.caption(
        ("Active Directory actif : seul le compte « admin » peut entrer ; les "
         "réglages ci-dessous s'appliqueront si l'Active Directory est désactivé. "
         if actif_ad else
         "Ce sont les comptes utilisés aujourd'hui pour se connecter. ")
        + "Le compte « admin » (secours) est verrouillé sur le rôle Administration. "
          "Les mots de passe se changent avec gerer_comptes_locaux.py.")
    comptes = auth_config.comptes_locaux_effectifs()
    tableau = pd.DataFrame([{
        "Identifiant": login, "Nom": c["nom"], "Rôles": list(c["roles"]),
        "Actif": c["actif"],
    } for login, c in comptes.items()])
    edite = st.data_editor(
        tableau, key="comptes_locaux_table", hide_index=True,
        width="stretch", disabled=["Identifiant"],
        column_config={
            "Rôles": st.column_config.MultiselectColumn(
                options=list(auth_config.liste_roles()), format_func=_libelle_role,
                width="large"),
            "Actif": st.column_config.CheckboxColumn(width="small"),
        })
    if st.button("Enregistrer les comptes locaux", type="primary",
                 key="comptes_locaux_enregistrer", icon=":material/save:"):
        lignes = [{"identifiant": l["Identifiant"], "nom": l["Nom"],
                   "roles": list(l["Rôles"] or []), "actif": bool(l["Actif"])}
                  for l in edite.to_dict("records")]
        ok, message = acces.enregistrer_comptes_locaux(lignes, utilisateur["login"])
        st.session_state["acces_message"] = ("success" if ok else "error", message)
        st.session_state.pop("comptes_locaux_table", None)
        st.rerun()


def afficher(utilisateur: dict) -> None:
    """Affiche l'ecran complet. A appeler uniquement pour un administrateur."""
    if annuaire.actif():
        st.caption("Active Directory **actif** : seules les personnes de la liste "
                   "ci-dessous peuvent entrer, avec leur mot de passe Windows. Le "
                   "compte « admin » local reste utilisable en secours.")
    else:
        st.info("**Active Directory non activé.** L'application utilise les comptes "
                "locaux. La liste ci-dessous peut déjà être préparée : elle "
                "s'appliquera dès que les réglages LDAP_ seront renseignés dans le "
                "fichier .env et l'application redémarrée.")
    _message_flash()
    profils, meta = acces.lire_profils()
    if not annuaire.actif():
        # Sans AD, ce sont les comptes locaux qui servent : on les montre d'abord.
        _bloc_comptes_locaux(utilisateur)
        st.markdown("---")
    _bloc_import(utilisateur, profils, meta)
    _bloc_affectation(utilisateur, profils)
    _bloc_autorises(utilisateur)
    if annuaire.actif():
        st.markdown("---")
        _bloc_comptes_locaux(utilisateur)