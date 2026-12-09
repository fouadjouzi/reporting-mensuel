"""
================================================================================
 ecran_admin.py  --  ONGLET « ADMINISTRATION »
================================================================================

 Tout ce qui sert a GERER l'application et a en RENDRE COMPTE (audit) est
 rassemble ici, au lieu d'etre disperse dans l'onglet Alimentation :

   1. Accès des utilisateurs   qui peut entrer, avec quel role (ecran_acces.py)
   2. Rôles et droits          ce que chaque role permet + qui a quel role
   3. Sessions en cours        qui est connecte maintenant ; fermer une session
   4. Journaux d'audit         connexions, modifications d'acces, depots
                               LLD/CMP, categories de risque, generations
                               quotidiennes, journaux des scripts ; export
                               d'un dossier d'audit complet (Excel)
   5. État de l'application    mode de connexion, MODE_TEST, dernieres
                               generations, etc.

 QUI LE VOIT (droits definis dans auth_config.py)
 ------------------------------------------------
   administrer = True  -> tout l'onglet (role ADMIN)
   voir_audit  = True  -> seulement « Journaux d'audit » et « Rôles et
                          droits », en lecture (aucun role par defaut ; a
                          activer pour AUDIT si l'audit interne doit
                          consulter seul)

 Ce module ne fait que de l'AFFICHAGE : il relit des fichiers et des
 journaux deja tenus par le reste de l'application. Les seules actions qu'il
 declenche (fermer une session, exporter le dossier d'audit, gerer les
 acces) sont elles-memes tracees dans le journal des acces.
================================================================================
"""

from __future__ import annotations

import io
import json
import os
import time
from datetime import datetime, timedelta
from pathlib import Path

import pandas as pd
import streamlit as st

import acces
import annuaire
import auth_config
import auth_ldap
import ecran_acces
import magasin

_RACINE_PROJET = Path(__file__).resolve().parent.parent
DOSSIER_LOGS = _RACINE_PROJET / "data" / "logs"
DOSSIER_INSTANTANES = Path(os.environ.get(
    "LEASECO_INSTANTANES", _RACINE_PROJET / "data" / "instantanes_quotidiens"))
DOSSIER_ARCHIVES = Path(os.environ.get(
    "LEASECO_ARCHIVES", _RACINE_PROJET / "data" / "archives_mensuelles"))

PERIODES = ["7 derniers jours", "30 derniers jours", "Mois en cours",
            "Année en cours", "Tout l'historique"]


# ==============================================================================
# 1. OUTILS COMMUNS
# ==============================================================================

def _libelle_role(code: str) -> str:
    return auth_config.libelle_role(code)


def _debut_periode(periode: str) -> datetime | None:
    """Date de debut correspondant au choix de periode (None = tout)."""
    maintenant = datetime.now()
    if periode == "7 derniers jours":
        return maintenant - timedelta(days=7)
    if periode == "30 derniers jours":
        return maintenant - timedelta(days=30)
    if periode == "Mois en cours":
        return maintenant.replace(day=1, hour=0, minute=0, second=0, microsecond=0)
    if periode == "Année en cours":
        return maintenant.replace(month=1, day=1, hour=0, minute=0, second=0,
                                  microsecond=0)
    return None


def _filtrer(df: pd.DataFrame, colonne_date: str, periode: str,
             recherche: str) -> pd.DataFrame:
    """
    Applique les deux filtres communs a tous les journaux :
      - la periode, sur la colonne de date indiquee ;
      - un texte libre, cherche dans toutes les colonnes (identifiant,
        fichier, motif...).
    """
    if df.empty:
        return df
    resultat = df.copy()
    debut = _debut_periode(periode)
    if debut is not None and colonne_date in resultat.columns:
        dates = pd.to_datetime(resultat[colonne_date], errors="coerce")
        resultat = resultat[dates >= debut]
    texte = (recherche or "").strip().lower()
    if texte:
        # On colle toutes les colonnes d'une ligne en un seul texte, puis on
        # cherche dedans : simple et suffisant pour quelques milliers de lignes.
        tout = resultat.astype(str).apply(lambda ligne: " ".join(ligne).lower(), axis=1)
        resultat = resultat[tout.str.contains(texte, regex=False)]
    return resultat


def _telecharger_csv(df: pd.DataFrame, nom: str, cle: str) -> None:
    st.download_button(
        "Télécharger (CSV)", df.to_csv(index=False, sep=";").encode("utf-8-sig"),
        file_name=nom, mime="text/csv", key=cle, icon=":material/download:")


# ==============================================================================
# 2. LECTURE DES JOURNAUX (une fonction par journal)
# ==============================================================================
# Chaque fonction renvoie un tableau aux colonnes deja renommees en francais,
# et le nom de la colonne de date (pour le filtre de periode).

def journal_connexions() -> tuple[pd.DataFrame, str]:
    df = pd.DataFrame(auth_ldap.lire_journal_connexions(limite=100_000))
    if df.empty:
        return df, "Date et heure"
    df = df.rename(columns={
        "horodatage": "Date et heure", "login": "Identifiant",
        "resultat": "Résultat", "motif": "Motif", "roles": "Rôles",
        "source": "Source", "poste": "Serveur"})
    df["Résultat"] = df["Résultat"].replace({"succes": "succès", "echec": "échec"})
    return df, "Date et heure"


def journal_acces() -> tuple[pd.DataFrame, str]:
    df = pd.DataFrame(acces.lire_journal(limite=100_000))
    if df.empty:
        return df, "Date et heure"
    return df.rename(columns={
        "horodatage": "Date et heure", "auteur": "Par", "action": "Action",
        "identifiant": "Personne", "detail": "Détail"}), "Date et heure"


def journal_depots() -> tuple[pd.DataFrame, str]:
    df = magasin.journal()
    if df.empty:
        return df, "Déposé le"
    df = df.sort_values("date_depot", ascending=False).copy()
    return df.rename(columns={
        "domaine": "Domaine", "date_depot": "Déposé le",
        "date_arrete": "Arrêté au", "fichier": "Fichier",
        "utilisateur": "Par", "lignes": "Lignes"}), "Déposé le"


def journal_categories_risque() -> tuple[pd.DataFrame | None, str, str]:
    """
    Historique des categories de risque. Il est stocke en BASE (pas dans un
    fichier) : si la base est injoignable, on renvoie None et un message.
    """
    try:
        from backend.logic.cr_logic import get_historique_cr
        df = get_historique_cr()
    except Exception:
        return None, "Date", ("Historique momentanément indisponible : la base "
                              "ne répond pas.")
    df = df.rename(columns={
        "Date_MAJ": "Date", "Base_Source": "Base", "Third_Party_ID": "Client",
        "CR_Avant": "Avant", "CR_Apres": "Après", "Utilisateur": "Par"})
    return df, "Date", ""


def journal_generations() -> tuple[pd.DataFrame, str]:
    """
    Une ligne par jour genere : chaque instantane quotidien est accompagne
    d'un petit compte rendu (.json) qui dit quelles tables ont reussi.
    """
    lignes = []
    for fichier in sorted(DOSSIER_INSTANTANES.glob("*/*/reporting_*.json"), reverse=True):
        try:
            cr = json.loads(fichier.read_text(encoding="utf-8"))
        except Exception:
            continue
        tables = cr.get("tables", {})
        echecs = [nom for nom, t in tables.items() if not t.get("succes", False)]
        lignes.append({
            "Jour": cr.get("date", ""),
            "Généré le": str(cr.get("genere_le", "")).replace("T", " "),
            "Tables réussies": f"{len(tables) - len(echecs)} / {len(tables)}",
            "Tables en échec": ", ".join(echecs) or "—",
            "Source": cr.get("source", ""),
        })
    return pd.DataFrame(lignes), "Généré le"


# ==============================================================================
# 3. SOUS-ONGLET « RÔLES ET DROITS »
# ==============================================================================

def _oui(v: bool) -> str:
    return "oui" if v else "—"


def tableau_droits() -> pd.DataFrame:
    """Ce que permet chaque role en vigueur, et combien de personnes l'ont."""
    personnes = acces.lire_acces()
    lignes = []
    for code, role in auth_config.roles_effectifs().items():
        d = auth_config.droits_de([code])
        nb_onglets = len(d["onglets"])
        lignes.append({
            "Rôle": role["libelle"],
            "Code": code,
            "Onglets": ("tous" if role["onglets"] == "*"
                        else f"{nb_onglets} sur {len(auth_config.TOUS_ONGLETS)}"),
            "Déposer CMP": _oui(d["importer_cmp"]),
            "Déposer LLD": _oui(d["importer_lld"]),
            "Dérogations CR": _oui(d["deroger"]),
            "Administration": ("complète" if d["administrer"]
                               else "lecture" if d["voir_audit"] else "—"),
            "Personnes (liste AD)": sum(1 for f in personnes.values()
                                        if code in f.get("roles", []) and f.get("actif", True)),
            "Comptes locaux": ", ".join(k for k, c in auth_config.comptes_locaux_effectifs().items()
                                        if code in c.get("roles", []) and c["actif"]) or "—",
        })
    return pd.DataFrame(lignes)


def _flash_roles() -> None:
    message = st.session_state.pop("roles_message", None)
    if message:
        getattr(st, message[0])(message[1])


def _bloc_modifier_role(utilisateur: dict) -> None:
    """Formulaire de modification du nom et des droits d'un role."""
    roles = auth_config.roles_effectifs()
    # Un role qui vient d'etre cree est selectionne d'office (la valeur doit
    # etre posee AVANT la creation de la liste deroulante).
    if suivant := st.session_state.pop("role_a_modifier_suivant", None):
        st.session_state["role_a_modifier"] = suivant
    if st.session_state.get("role_a_modifier") not in roles:
        st.session_state.pop("role_a_modifier", None)       # role supprime
    code = st.selectbox("Rôle à modifier", list(roles), key="role_a_modifier",
                        format_func=lambda c: roles[c]["libelle"])
    role = roles[code]
    if code == auth_config.ROLE_VERROUILLE:
        st.info("Le rôle **Administration** est verrouillé : il garde toujours tous "
                "les droits, pour qu'une fausse manipulation ne puisse jamais "
                "retirer à tout le monde l'accès à cet onglet.")
        return

    # Une cle de formulaire par role : en changeant de role dans la liste,
    # le formulaire se remplit avec les valeurs du nouveau role.
    with st.form(f"form_role_{code}", border=True):
        libelle = st.text_input("Nom affiché", value=role["libelle"])
        tous = st.checkbox("Tous les onglets (y compris ceux qui seront ajoutés plus tard)",
                           value=role["onglets"] == "*")
        onglets = st.multiselect(
            "Onglets visibles (pris en compte seulement si la case ci-dessus est décochée)",
            auth_config.TOUS_ONGLETS, placeholder="Choisir des onglets",
            default=(auth_config.TOUS_ONGLETS if role["onglets"] == "*"
                     else role["onglets"]))
        st.markdown("**Actions autorisées**")
        actions = {a: st.checkbox(libelle_action, value=role[a], key=f"{code}_{a}")
                   for a, libelle_action in auth_config.ACTIONS.items()}
        st.caption("« Administrer » donne les mêmes pouvoirs que vous : gestion des "
                   "accès, des rôles et des sessions. À réserver à la DSI.")
        if st.form_submit_button("Enregistrer le rôle", type="primary",
                                 icon=":material/save:"):
            ok, message = acces.modifier_role(
                code, {"libelle": libelle, "onglets": "*" if tous else onglets, **actions},
                utilisateur["login"])
            st.session_state["roles_message"] = ("success" if ok else "error", message)
            st.rerun()


def _bloc_creer_role(utilisateur: dict) -> None:
    roles = auth_config.roles_effectifs()
    with st.form("form_creer_role", border=False, clear_on_submit=True):
        c1, c2 = st.columns(2)
        libelle = c1.text_input("Nom du nouveau rôle", placeholder="ex. Contrôle de gestion")
        modele = c2.selectbox("Partir des droits de", ["—"] + list(roles),
                              format_func=lambda c: "aucun droit" if c == "—"
                              else roles[c]["libelle"])
        if st.form_submit_button("Créer le rôle", icon=":material/add:"):
            ok, message = acces.creer_role(libelle, None if modele == "—" else modele,
                                           utilisateur["login"])
            st.session_state["roles_message"] = ("success" if ok else "error", message)
            if ok:
                # On selectionne directement le nouveau role dans « Modifier »
                nouveaux = [c for c in auth_config.roles_effectifs() if c not in roles]
                if nouveaux:
                    st.session_state["role_a_modifier_suivant"] = nouveaux[0]
            st.rerun()


def _bloc_supprimer_role(utilisateur: dict) -> None:
    roles = {c: d for c, d in auth_config.roles_effectifs().items()
             if c != auth_config.ROLE_VERROUILLE}
    if not roles:
        return
    c1, c2 = st.columns([2, 1])
    code = c1.selectbox("Rôle à supprimer", list(roles), key="role_a_supprimer",
                        format_func=lambda c: roles[c]["libelle"])
    confirme = c2.checkbox("Je confirme la suppression", key="role_supprimer_ok")
    st.caption("Un rôle encore attribué à une personne ou à un compte local ne peut "
               "pas être supprimé.")
    if st.button("Supprimer ce rôle", disabled=not confirme, key="role_supprimer"):
        ok, message = acces.supprimer_role(code, utilisateur["login"])
        st.session_state["roles_message"] = ("success" if ok else "error", message)
        st.session_state.pop("role_supprimer_ok", None)
        st.rerun()


def _sous_onglet_droits(utilisateur: dict, outils, peut_modifier: bool) -> None:
    st.markdown(
        "Un **privilège** s'obtient en deux temps : chaque **rôle** donne des "
        "droits (tableau ci-dessous), et chaque **personne** reçoit un ou "
        "plusieurs rôles (sous-onglet « Accès des utilisateurs »). Une personne "
        "qui cumule plusieurs rôles a l'ensemble de leurs droits.")
    _flash_roles()
    outils.afficher_table(tableau_droits())
    with st.expander("Onglets visibles par rôle"):
        detail = []
        for code, role in auth_config.roles_effectifs().items():
            visibles = auth_config.droits_de([code])["onglets"]
            detail.append({"Rôle": role["libelle"],
                           "Onglets non visibles": ", ".join(
                               o for o in auth_config.TOUS_ONGLETS if o not in visibles) or "aucun"})
        outils.afficher_table(pd.DataFrame(detail))

    if not peut_modifier:
        return
    st.write("")
    st.markdown("**Modifier un rôle**")
    st.caption("Les changements s'appliquent immédiatement, dès le clic suivant des "
               "personnes concernées, et sont tracés dans le journal « Modifications "
               "des accès ».")
    _bloc_modifier_role(utilisateur)
    with st.expander("Créer un rôle"):
        _bloc_creer_role(utilisateur)
    with st.expander("Supprimer un rôle"):
        _bloc_supprimer_role(utilisateur)


# ==============================================================================
# 4. SOUS-ONGLET « SESSIONS EN COURS »
# ==============================================================================

def _lire_sessions(fichier: Path) -> dict:
    try:
        return json.loads(fichier.read_text(encoding="utf-8"))
    except Exception:
        return {}


def _sous_onglet_sessions(utilisateur: dict, outils) -> None:
    duree = outils.duree_session_minutes
    sessions = _lire_sessions(outils.fichier_sessions)
    maintenant = time.time()
    lignes = []
    for jeton, s in sessions.items():
        inactif_min = (maintenant - s.get("derniere_activite", 0)) / 60
        if inactif_min > duree or auth_ldap.session_fermee(jeton):
            continue                            # session deja expiree ou fermee
        u = s.get("utilisateur", {})
        lignes.append({
            "Fermer": False,
            "Identifiant": u.get("login", ""),
            "Nom": u.get("nom", ""),
            "Rôles": auth_config.libelle_roles(u.get("roles", [])),
            "Connexion": "Windows" if u.get("source") == "ad" else "compte local",
            "Inactif depuis": f"{int(inactif_min)} min",
            "Vous": "← vous" if jeton == outils.jeton_courant else "",
            "_jeton": jeton,
            "_inactif": inactif_min,
        })
    # Les plus recentes en premier ; une meme personne peut apparaitre
    # plusieurs fois (plusieurs onglets, ou navigateur ferme sans se
    # deconnecter : la session expire alors d'elle-meme).
    lignes.sort(key=lambda l: l["_inactif"])

    st.caption(f"Sessions actives (fermées automatiquement après {duree} minutes "
               f"d'inactivité). Une session fermée ici renvoie la personne à "
               f"l'écran de connexion à son clic suivant.")
    if not lignes:
        st.info("Aucune autre session active.")
        return
    tableau = pd.DataFrame(lignes)
    edite = st.data_editor(
        tableau.drop(columns=["_jeton", "_inactif"]), key="admin_sessions", hide_index=True,
        width="stretch",
        disabled=[c for c in tableau.columns if c not in ("Fermer", "_jeton", "_inactif")],
        column_config={"Fermer": st.column_config.CheckboxColumn(width="small")})
    a_fermer = [lignes[i] for i in edite.index[edite["Fermer"]]]
    a_fermer = [l for l in a_fermer if l["_jeton"] != outils.jeton_courant]
    if st.button(f"Fermer les sessions cochées ({len(a_fermer)})",
                 disabled=not a_fermer, key="admin_fermer_sessions"):
        for l in a_fermer:
            auth_ldap.fermer_session(l["_jeton"])
            auth_ldap.journaliser_connexion(
                l["Identifiant"], False, f"session fermee par {utilisateur['login']}",
                None, "admin")
            acces.tracer(utilisateur["login"], "session fermee", l["Identifiant"])
        st.session_state.pop("admin_sessions", None)
        st.success(f"{len(a_fermer)} session(s) fermée(s).")
        st.rerun()


# ==============================================================================
# 5. SOUS-ONGLET « JOURNAUX D'AUDIT »
# ==============================================================================

JOURNAUX = ["Connexions", "Modifications des accès", "Dépôts LLD / CMP",
            "Catégories de risque", "Générations quotidiennes",
            "Journaux techniques des scripts"]

_DESCRIPTIONS = {
    "Connexions": "Chaque tentative de connexion, réussie ou non, avec son motif "
                  "(mot de passe refusé, accès suspendu, blocage, déconnexion, "
                  "session fermée…). Aucun mot de passe n'y figure.",
    "Modifications des accès": "Qui a donné, modifié, suspendu ou retiré un accès, "
                               "créé, modifié ou supprimé un rôle, importé les "
                               "profils de l'annuaire, fermé une session ou "
                               "exporté le dossier d'audit.",
    "Dépôts LLD / CMP": "Chaque classeur déposé par les métiers : domaine, mois "
                        "d'arrêté, fichier, auteur, nombre de lignes.",
    "Catégories de risque": "Tous les changements de catégorie de risque des "
                            "clients, du recalcul automatique ou d'une dérogation "
                            "manuelle (lu dans la base).",
    "Générations quotidiennes": "Le compte rendu de chaque génération des données "
                                "du dashboard : tables réussies ou en échec.",
    "Journaux techniques des scripts": "Les fichiers journaux des scripts "
                                       "(contrôle des archives, LLD/CMP, catégories "
                                       "de risque, connexion, fin de mois automatique…).",
}


def _cartes_connexions(df: pd.DataFrame, outils) -> None:
    """Les 4 cartes de synthese, sur la periode filtree."""
    if df.empty:
        return
    echecs = int((df["Résultat"] == "échec").sum())
    outils.ligne_kpi([
        outils.carte_kpi("Tentatives", f"{len(df):,}".replace(",", " "),
                         f"{df['Identifiant'].nunique()} identifiant(s) distinct(s)",
                         icone_nom="contrat", accent=outils.BLEU),
        outils.carte_kpi("Échecs", f"{echecs:,}".replace(",", " "),
                         f"{round(100 * echecs / len(df), 1)} % des tentatives",
                         sens="negatif", icone_nom="alerte",
                         accent=outils.ROUGE if echecs else outils.ARDOISE),
        outils.carte_kpi("Blocages", str(int(df["Motif"].str.contains("bloque", na=False).sum())),
                         "après 5 échecs successifs", icone_nom="risque",
                         accent=outils.JAUNE),
        outils.carte_kpi("Dernière tentative", str(df["Date et heure"].iloc[0])[:16],
                         str(df["Identifiant"].iloc[0]), icone_nom="attente",
                         accent=outils.TEAL),
    ])
    st.write("")


def _journal_technique() -> None:
    # CHANGE (22/10/2026) : on lit aussi les sous-dossiers, pour les journaux
    # de la fin de mois automatique (data/logs/fin_de_mois/AAAA-MM.log).
    fichiers = (sorted(DOSSIER_LOGS.rglob("*.log"),
                       key=lambda f: f.stat().st_mtime, reverse=True)
                if DOSSIER_LOGS.exists() else [])
    if not fichiers:
        st.info("Aucun journal technique pour le moment.")
        return
    noms = [f.relative_to(DOSSIER_LOGS).as_posix() for f in fichiers]
    choix = st.selectbox("Fichier", noms, key="admin_log_fichier",
                         help="Les plus récents en premier. « fin_de_mois/… » : "
                              "journaux de la fin de mois automatique.")
    chemin = DOSSIER_LOGS / choix
    try:
        lignes = chemin.read_text(encoding="utf-8", errors="replace").splitlines()
    except OSError:
        st.warning("Fichier illisible pour le moment.")
        return
    st.caption(f"{len(lignes)} lignes — les 300 plus récentes ci-dessous "
               f"(dernière modification : "
               f"{datetime.fromtimestamp(chemin.stat().st_mtime):%d/%m/%Y %H:%M}).")
    st.code("\n".join(lignes[-300:]) or "(vide)", language=None)
    st.download_button("Télécharger le fichier complet", "\n".join(lignes).encode("utf-8"),
                       file_name=chemin.name, mime="text/plain", key="admin_log_dl",
                       icon=":material/download:")


def _sous_onglet_journaux(utilisateur: dict, outils) -> None:
    c1, c2, c3 = st.columns([1.4, 1, 1.2])
    choix = c1.selectbox("Journal", JOURNAUX, key="admin_journal")
    periode = c2.selectbox("Période", PERIODES, index=1, key="admin_periode")
    recherche = c3.text_input("Rechercher", key="admin_recherche",
                              placeholder="identifiant, fichier, motif…")
    st.caption(_DESCRIPTIONS[choix])

    if choix == "Journaux techniques des scripts":
        _journal_technique()
    else:
        message = ""
        if choix == "Connexions":
            df, col = journal_connexions()
        elif choix == "Modifications des accès":
            df, col = journal_acces()
        elif choix == "Dépôts LLD / CMP":
            df, col = journal_depots()
        elif choix == "Catégories de risque":
            df, col, message = journal_categories_risque()
        else:
            df, col = journal_generations()

        if df is None:
            st.info(message)
        elif df.empty:
            st.info("Ce journal est vide pour le moment.")
        else:
            vue = _filtrer(df, col, periode, recherche)
            if choix == "Connexions":
                _cartes_connexions(vue, outils)
            st.caption(f"{len(vue)} ligne(s) sur {len(df)} au total.")
            outils.afficher_table(vue)
            nom = choix.lower().replace(" / ", "_").replace(" ", "_")
            _telecharger_csv(vue, f"journal_{nom}_{datetime.now():%Y-%m-%d}.csv",
                             f"admin_csv_{nom}")

    st.markdown("---")
    _bloc_dossier_audit(utilisateur)


# --- Dossier d'audit complet ----------------------------------------------------

def construire_dossier_audit(utilisateur: dict) -> bytes:
    """
    Un seul classeur Excel avec tous les journaux, sans filtre : c'est ce
    qu'on remet a un auditeur. La premiere feuille dit quand et par qui il a
    ete produit, et dans quel etat etait l'application.
    """
    connexions, _ = journal_connexions()
    modifs, _ = journal_acces()
    depots, _ = journal_depots()
    generations, _ = journal_generations()
    cr, _, message_cr = journal_categories_risque()
    personnes = pd.DataFrame([{
        "Identifiant": i, "Nom": f.get("nom", ""), "Service": f.get("service", ""),
        "Rôles": auth_config.libelle_roles(f.get("roles", [])),
        "Actif": "oui" if f.get("actif", True) else "non (suspendu)",
        "Ajouté le": f.get("ajoute_le", ""), "Ajouté par": f.get("ajoute_par", ""),
        "Modifié le": f.get("modifie_le", ""), "Modifié par": f.get("modifie_par", ""),
    } for i, f in sorted(acces.lire_acces().items())])

    infos = pd.DataFrame([
        ("Produit le", f"{datetime.now():%d/%m/%Y %H:%M}"),
        ("Produit par", f"{utilisateur.get('nom', '')} ({utilisateur.get('login', '')})"),
        ("Mode de connexion", "Active Directory" if annuaire.actif() else "comptes locaux"),
        ("Durée de session (min)", os.environ.get("LEASECO_SESSION_MINUTES", "30")),
        ("Blocage", f"{auth_ldap.MAX_TENTATIVES} échecs → {auth_ldap.DUREE_BLOCAGE // 60} min"),
        ("Écritures en base (MODE_TEST)",
         "désactivées (MODE_TEST=true)" if _mode_test() else "ACTIVÉES (MODE_TEST=false)"),
        ("Catégories de risque", message_cr or "incluses"),
    ], columns=["Élément", "Valeur"])

    feuilles = {
        "Informations": infos,
        "Personnes autorisées": personnes,
        "Droits par rôle": tableau_droits(),
        "Connexions": connexions,
        "Modifications des accès": modifs,
        "Dépôts LLD-CMP": depots,
        "Générations quotidiennes": generations,
    }
    if cr is not None:
        feuilles["Catégories de risque"] = cr

    tampon = io.BytesIO()
    with pd.ExcelWriter(tampon, engine="openpyxl") as classeur:
        for nom, table in feuilles.items():
            table.to_excel(classeur, sheet_name=nom[:31], index=False)
    return tampon.getvalue()


def _bloc_dossier_audit(utilisateur: dict) -> None:
    st.markdown("**Dossier d'audit complet**")
    st.caption("Un classeur Excel avec tous les journaux (sans filtre), la liste "
               "des personnes autorisées et les droits de chaque rôle. "
               "L'export lui-même est tracé.")
    if st.button("Préparer le dossier d'audit", key="admin_preparer_audit",
                 icon=":material/inventory_2:"):
        with st.spinner("Préparation du dossier…"):
            st.session_state["admin_dossier_audit"] = construire_dossier_audit(utilisateur)
        acces.tracer(utilisateur["login"], "export dossier audit")
    if contenu := st.session_state.get("admin_dossier_audit"):
        st.download_button(
            "Télécharger le dossier d'audit (Excel)", contenu,
            file_name=f"dossier_audit_reporting_LEASECO_{datetime.now():%Y-%m-%d}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key="admin_dl_audit", icon=":material/download:")


# ==============================================================================
# 6. SOUS-ONGLET « ÉTAT DE L'APPLICATION »
# ==============================================================================

def _mode_test() -> bool:
    try:
        from backend.config import get_mode_test
        return bool(get_mode_test())
    except Exception:
        return True


def _sous_onglet_etat(outils) -> None:
    diag = auth_ldap.diagnostic()
    generations, _ = journal_generations()
    archives = sorted(DOSSIER_ARCHIVES.glob("Reporting_Mensuel_LEASECO_*.xlsx"),
                      key=lambda f: f.stat().st_mtime, reverse=True) \
        if DOSSIER_ARCHIVES.exists() else []
    archives = [a for a in archives if not a.name.startswith("~$")]
    mode_test = _mode_test()

    outils.ligne_kpi([
        outils.carte_kpi(
            "Connexion", "Windows (AD)" if diag["mode"] == "ad" else "Comptes locaux",
            (f"méthode {diag['methode'].upper()} · {diag['personnes_autorisees']} "
             f"personne(s) autorisée(s)") if diag["mode"] == "ad"
            else "lignes LDAP_ du .env vides", icone_nom="risque", accent=outils.BLEU),
        outils.carte_kpi(
            "Écritures en base", "Désactivées" if mode_test else "ACTIVÉES",
            "MODE_TEST=true (simulation)" if mode_test else "MODE_TEST=false",
            icone_nom="alerte", accent=outils.VERT if mode_test else outils.ROUGE),
        outils.carte_kpi(
            "Dernière génération quotidienne",
            generations["Jour"].iloc[0] if not generations.empty else "—",
            (f"tables : {generations['Tables réussies'].iloc[0]}"
             if not generations.empty else "aucune trouvée"),
            icone_nom="attente", accent=outils.TEAL),
        outils.carte_kpi(
            "Dernière archive mensuelle",
            archives[0].stem.replace("Reporting_Mensuel_LEASECO_", "").replace("_", " ")
            if archives else "—",
            f"{len(archives)} archive(s) disponible(s)", icone_nom="contrat",
            accent=outils.JAUNE),
    ])
    st.write("")
    details = pd.DataFrame([
        ("Durée de session", f"{outils.duree_session_minutes} minutes d'inactivité"),
        ("Blocage après échecs", f"{auth_ldap.MAX_TENTATIVES} échecs → "
                                 f"{auth_ldap.DUREE_BLOCAGE // 60} minutes"),
        ("Compte de secours", "admin (local), toujours utilisable"),
        ("Bibliothèque ldap3", "installée" if diag["ldap3_installe"] else "absente"),
        ("Bibliothèque pycryptodome", "installée" if diag["pycryptodome_installe"] else "absente"),
        ("Liste des accès", str(acces.FICHIER_ACCES)),
        ("Journaux techniques", str(DOSSIER_LOGS)),
    ], columns=["Élément", "Valeur"])
    outils.afficher_table(details)


# ==============================================================================
# 7. POINT D'ENTREE
# ==============================================================================

def afficher(utilisateur: dict, droits: dict, outils) -> None:
    """
    Affiche l'onglet Administration.

    'outils' regroupe les fonctions d'affichage du dashboard (titre_section,
    carte_kpi, ligne_kpi, afficher_table), ses couleurs (BLEU, ROUGE...) et
    quelques reglages (duree de session, fichier des sessions, jeton de la
    session en cours) : l'onglet a ainsi exactement le meme aspect que le
    reste de l'application, sans dupliquer ce code.
    """
    complet = droits.get("administrer", False)
    outils.titre_section("Administration", "banque",
                         "Accès, sessions, journaux d'audit et état de l'application."
                         if complet else
                         "Consultation des journaux d'audit (lecture seule).")

    if complet:
        sous_onglets = st.tabs(["Accès des utilisateurs", "Rôles et droits",
                                "Sessions en cours", "Journaux d'audit",
                                "État de l'application"])
        with sous_onglets[0]:
            ecran_acces.afficher(utilisateur)
        with sous_onglets[1]:
            _sous_onglet_droits(utilisateur, outils, peut_modifier=True)
        with sous_onglets[2]:
            _sous_onglet_sessions(utilisateur, outils)
        with sous_onglets[3]:
            _sous_onglet_journaux(utilisateur, outils)
        with sous_onglets[4]:
            _sous_onglet_etat(outils)
    else:
        sous_onglets = st.tabs(["Journaux d'audit", "Rôles et droits"])
        with sous_onglets[0]:
            _sous_onglet_journaux(utilisateur, outils)
        with sous_onglets[1]:
            _sous_onglet_droits(utilisateur, outils, peut_modifier=False)