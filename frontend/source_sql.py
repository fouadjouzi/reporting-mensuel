"""
================================================================================
 source_sql.py  --  ASSEMBLEUR BACKEND -> FRONT
================================================================================

 CE QUE FAIT CE FICHIER
 ----------------------
 Il appelle vos modules `_logic.py`, valide ce qu'ils renvoient, et assemble
 les 11 tables attendues par le dashboard. C'est le seul point de contact
 entre le backend et le front.

 CE QU'IL NE FAIT PAS
 --------------------
 Aucune requete SQL. Elles restent toutes dans les `_logic.py`, conformement
 a la regle du projet.

 ARCHITECTURE
 ------------
     backend/logic/approbation_logic.py   ─┐
     backend/logic/mef_logic.py            │
     backend/logic/stock_logic.py          ├──►  source_sql.py  ──►  app.py
     backend/logic/recouvrement_logic.py   │      (assemble)          app_v2.py
     ...                                  ─┘      (valide)

 CE QUE CHAQUE MODULE _logic.py DOIT EXPOSER
 --------------------------------------------
 Une fonction, et une seule, par table du contrat :

     def table_commercial(cnx, annee: int, mois: int) -> pd.DataFrame:
         ...

 Regles :
   * le nom de la fonction est `table_<nom de la table du contrat>`
   * elle recoit la connexion en premier argument (pas d'ouverture interne :
     une seule connexion sert a toutes les requetes)
   * elle renvoie un DataFrame conforme au contrat (voir contrat.py)
   * elle ne calcule NI cumul, NI variation, NI ratio : le front s'en charge

 BASCULE PROGRESSIVE
 -------------------
 Toutes les tables ne seront pas pretes le meme jour. Le mode MIXTE part de
 l'Excel complet et remplace table par table, au fur et a mesure. A aucun
 moment le tableau de bord n'est casse.
================================================================================
"""

from __future__ import annotations

import importlib
import os
import sys
import traceback

import numpy as np
import pandas as pd

import contrat
import data_source as ds

# ==============================================================================
# 1. OU TROUVER LES MODULES DU BACKEND
# ==============================================================================
# L'architecture reelle du projet est celle-ci (fixee par le backend) :
#
#     reporting_test/              <- LA RACINE DU PROJET
#     ├── backend/
#     │   ├── config.py
#     │   ├── connexion_sqlserver.py
#     │   └── logic/
#     │       ├── stock_logic.py
#     │       ├── reporting_logic.py   <- a y placer, voir SYNTHESE_LIAISON.md
#     │       └── contrat.py            <- a y placer aussi (copie)
#     └── frontend/
#         └── ce fichier (source_sql.py), app.py, app_v2.py, ...
#
# Les modules backend font des imports ABSOLUS ancres sur la racine :
#     from backend.config import get_bases
#     from backend.connexion_sqlserver import get_connection
# Pour que ces lignes fonctionnent, c'est la RACINE DU PROJET qui doit
# etre sur sys.path -- pas backend/ lui-meme.
#
# Les fichiers _logic.py, eux, sont importes par leur nom court
# ("stock_logic", pas "backend.logic.stock_logic") : c'est donc EN PLUS
# backend/logic/ qui doit etre sur sys.path, pour l'import bare.
#
# ENFIN, backend/ lui-meme est ajoute en troisieme : certains modules du
# backend (observe sur connexion_sqlserver.py) importent config.py en style
# BARE ("from config import ..."), et non "from backend.config import
# ...". Sans backend/ sur le chemin, cette forme d'import echoue avec
# "No module named 'config'" -- erreur rencontree en test reel le
# 21/08/2026, corrigee ici.
#
# D'ou les TROIS dossiers ajoutes ci-dessous.
#
# Reglable sans toucher au code :  set LEASECO_PROJET=C:\projets\reporting-mensuel

_ICI = os.path.dirname(os.path.abspath(__file__))              # .../frontend
DOSSIER_PROJET = os.environ.get(
    "LEASECO_PROJET", os.path.dirname(_ICI))                        # .../reporting_test
DOSSIER_BACKEND = os.path.join(DOSSIER_PROJET, "backend")
DOSSIER_LOGIC = os.path.join(DOSSIER_BACKEND, "logic")

for _chemin in (DOSSIER_PROJET, DOSSIER_BACKEND, DOSSIER_LOGIC):
    if os.path.isdir(_chemin) and _chemin not in sys.path:
        sys.path.insert(0, _chemin)


# ==============================================================================
# 2. QUI FOURNIT QUOI
# ==============================================================================
# Table du contrat  ->  (module a importer, nom de la fonction)
#
# C'est LA table de correspondance a tenir a jour. Ajouter une source revient
# a ajouter une ligne ici : rien d'autre a modifier, ni dans ce fichier, ni
# dans le front.
#
# Plusieurs tables peuvent venir du meme module (le LLD en fournit trois).
# Une table peut aussi etre assemblee a partir de deux modules : voir
# 'commercial' plus bas, alimente par les approbations ET les mises en force.

SOURCES = {
    # 'commercial' vit dans reporting_logic.py (nouveau fichier), car elle
    # rassemble approbation_logic.py ET mef_logic.py -- voir l'en-tete de
    # reporting_logic.py pour la justification de ce fichier separe.
    "commercial":      ("reporting_logic", "table_commercial"),
    "budget":          ("budget_logic", "table_budget"),          # pas encore ecrit
    "stock":           ("stock_logic", "table_stock"),
    # L'encours vit dans mef_logic.py (pas de encours_logic.py distinct
    # dans l'architecture reelle du backend) : calculer_encours_par_agence()
    # et calculer_taux_productif_par_agence() y sont deja definies.
    "encours":         ("mef_logic", "table_encours"),
    "portefeuille":    ("portefeuille_logic", "table_portefeuille"),
    "recouvrement":    ("recouvrement_logic", "table_recouvrement"),
    "contentieux":     ("contentieux_logic", "table_contentieux"),
    "qualite":         ("qualite_acceptation_logic", "table_qualite"),
    "lld_flotte":      ("lld_logic", "table_lld_flotte"),
    "lld_clients":     ("lld_logic", "table_lld_clients"),
    "lld_facturation": ("lld_logic", "table_lld_facturation"),
}

# Tables qui ne viennent PAS du SQL : elles sont deposees par le metier et
# gerees par magasin.py. On ne cherche pas a les recuperer en base.
TABLES_METIER = {"lld_flotte", "lld_clients", "lld_facturation"}


# ==============================================================================
# 3. APPEL D'UNE TABLE
# ==============================================================================

def charger_table(nom_table: str, cnx, annee: int, mois: int,
                  strict: bool = True) -> pd.DataFrame | None:
    """
    Appelle le module backend responsable d'une table, et valide le resultat.

    Renvoie None si le module n'existe pas encore ou si la fonction est
    absente : c'est le cas normal pendant la migration, pas une erreur.
    L'appelant retombera alors sur la source Excel.

    Les VRAIES erreurs (requete qui echoue, table non conforme) remontent,
    elles : mieux vaut un message clair qu'un tableau silencieusement faux.
    """
    if nom_table not in SOURCES:
        raise KeyError(f"Table inconnue : {nom_table}")

    nom_module, nom_fonction = SOURCES[nom_table]

    try:
        module = importlib.import_module(nom_module)
    except ImportError:
        return None                    # module pas encore ecrit : normal

    fonction = getattr(module, nom_fonction, None)
    if fonction is None:
        return None                    # fonction pas encore ecrite : normal

    df = fonction(cnx, annee, mois)    # une erreur ici doit remonter
    return contrat.valider(nom_table, df, strict=strict)


def tables_disponibles() -> dict[str, bool]:
    """
    Inventaire de ce qui est deja branche.

    Utile pour piloter la migration : on voit d'un coup d'oeil ce qui reste
    a ecrire, sans ouvrir chaque fichier.
    """
    etat = {}
    for nom_table, (nom_module, nom_fonction) in SOURCES.items():
        try:
            module = importlib.import_module(nom_module)
            etat[nom_table] = hasattr(module, nom_fonction)
        except ImportError:
            etat[nom_table] = False
    return etat


# ==============================================================================
# 4. CHARGEMENT COMPLET
# ==============================================================================

def _ouvrir_connexion():
    """
    Ouvre une connexion au serveur SQL Server, via le module reel du backend.

    Sert de test de joignabilite rapide avant de lancer une serie
    d'appels : mieux vaut echouer tout de suite, une seule fois, que de
    laisser chacune des six tables echouer separement avec le meme
    message.

    NE PAS utiliser 'with _ouvrir_connexion() as cnx:' -- le style du
    backend (voir _executer() dans chaque _logic.py) ferme ses connexions
    manuellement en try/finally, sans compter sur le protocole de
    contexte de pymssql. On reproduit ce style ici pour rester coherent.
    """
    from backend.connexion_sqlserver import get_connection
    return get_connection()


def charger_depuis_sql(annee: int, mois: int,
                       strict: bool = True) -> ds.ReportingData:
    """
    Charge TOUT depuis le SQL. A n'utiliser que lorsque les 11 tables sont
    ecrites ; avant cela, prefere charger_mixte().
    """
    tables = {}
    cnx = _ouvrir_connexion()
    try:
        for nom_table in SOURCES:
            if nom_table in TABLES_METIER:
                continue
            df = charger_table(nom_table, cnx, annee, mois, strict=strict)
            if df is None:
                raise RuntimeError(
                    f"La table '{nom_table}' n'est pas encore fournie par le "
                    f"backend. Utilisez charger_mixte() pendant la migration.")
            tables[nom_table] = df
    finally:
        cnx.close()

    return ds.ReportingData(**tables, meta=_meta(annee, mois))


def charger_mixte(chemin_excel: str, annee: int, mois: int,
                  strict: bool = True, journal: list | None = None
                  ) -> ds.ReportingData:
    """
    LE MODE A UTILISER PENDANT TOUTE LA MIGRATION.

    Part de l'Excel complet, puis remplace chaque table par sa version SQL
    des qu'elle est disponible. Trois consequences :

      * le tableau de bord n'est jamais casse
      * chaque table basculee se teste isolement
      * on peut comparer Excel et SQL sur la meme periode, table par table

    'journal' recoit, si fourni, la liste de ce qui vient d'ou. Le dashboard
    peut alors l'afficher : savoir quel chiffre vient de quelle source evite
    beaucoup de malentendus pendant la transition.
    """
    donnees = charger_depuis_excel_securise(chemin_excel)
    suivi = journal if journal is not None else []

    try:
        connexion = _ouvrir_connexion()
    except Exception as erreur:
        suivi.append(("*", "excel", f"backend injoignable : {erreur}"))
        return donnees

    cnx = connexion
    try:
        for nom_table in SOURCES:
            if nom_table in TABLES_METIER:
                suivi.append((nom_table, "metier", "déposé par le métier"))
                continue
            try:
                df = charger_table(nom_table, cnx, annee, mois, strict=strict)
            except Exception as erreur:
                # Une table SQL defaillante ne doit pas priver l'utilisateur
                # des dix autres : on conserve la version Excel et on le dit.
                suivi.append((nom_table, "excel",
                              f"SQL en erreur : {erreur}"))
                if strict:
                    traceback.print_exc()
                continue

            if df is None:
                suivi.append((nom_table, "excel", "requête non encore écrite"))
            else:
                setattr(donnees, nom_table, df)
                suivi.append((nom_table, "sql", f"{len(df)} lignes"))
    finally:
        cnx.close()

    return donnees


def charger_depuis_excel_securise(chemin: str) -> ds.ReportingData:
    """Lecture Excel, avec un objet vide plutot qu'une exception si absent."""
    if chemin and os.path.exists(chemin):
        return ds.charger_depuis_excel(chemin)
    return ds.ReportingData(meta={})


def _meta(annee: int, mois: int) -> dict:
    """Metadonnees attendues par le front."""
    return {
        "annee_n": annee,
        "annee_n1": annee - 1,
        "mois_reporting": mois,
        "libelle_mois_reporting": contrat.MOIS_FR[mois - 1] if 1 <= mois <= 12 else "",
        "agences": contrat.AGENCES,
        "perimetres": contrat.PERIMETRES,
        "unite": "KDA",
        "source": f"SQL Server - arrêté {mois:02d}/{annee}",
    }


# ==============================================================================
# 5. CONTROLE DE COHERENCE
# ==============================================================================

def controler(donnees: ds.ReportingData) -> list[str]:
    """
    Verifications metier, a lancer apres chaque table branchee.

    Ce ne sont pas des controles de format (contrat.py s'en charge) mais de
    COHERENCE : les chiffres racontent-ils la meme histoire d'une table a
    l'autre ? C'est ce qui attrape les erreurs de perimetre et les doublons
    de jointure, invisibles autrement.
    """
    alertes = []

    # 1. Le consolide doit egaler la somme des agences.
    c = donnees.commercial
    if not c.empty:
        for bloc in ("Approbations", "Mises en force"):
            ref = c[(c.agence == "LeaseCo") & (c.bloc == bloc)
                    & (c.produit == "Global")]["valeur_n"].sum()
            som = c[(c.agence != "LeaseCo") & (c.bloc == bloc)
                    & (c.produit == "Global")]["valeur_n"].sum()
            if ref and abs(ref - som) > max(1.0, abs(ref) * 0.001):
                alertes.append(
                    f"{bloc} : LeaseCo ({ref:,.0f}) ≠ somme des agences "
                    f"({som:,.0f}), écart {ref - som:,.0f} KDA")

    # 2. Global doit egaler la somme des trois familles de produits.
    if not c.empty:
        pivot = c[c.bloc == "Approbations"].pivot_table(
            index=["agence", "mois_num"], columns="produit",
            values="valeur_n", aggfunc="sum")
        if "Global" in pivot.columns:
            familles = [p for p in contrat.PRODUITS[:3] if p in pivot.columns]
            if familles:
                ecart = (pivot["Global"] - pivot[familles].sum(axis=1)).abs()
                n = int((ecart > 1).sum())
                if n:
                    alertes.append(
                        f"Approbations : {n} ligne(s) où Global ≠ somme des "
                        f"trois familles de produits")

    # 3. Le stock global doit egaler engages + non engages.
    s = donnees.stock
    if not s.empty:
        ecart = (s["global_n"] - (s["engages_n"] + s["non_engages_n"])).abs()
        n = int((ecart > 1).sum())
        if n:
            alertes.append(
                f"Stock : {n} ligne(s) où global_n ≠ engagés + non engagés")

    # 4. Toutes les agences doivent etre presentes.
    for nom_table in ("commercial", "stock", "encours", "recouvrement"):
        df = getattr(donnees, nom_table)
        if df.empty or "agence" not in df.columns:
            continue
        manquantes = set(contrat.AGENCES) - set(df["agence"].unique())
        if manquantes:
            alertes.append(
                f"{nom_table} : agence(s) absente(s) {sorted(manquantes)}. "
                f"Une agence sans activité doit rendre 0, pas disparaître "
                f"(pensez au LEFT JOIN depuis _Branch_Parameters).")

    return alertes


# ==============================================================================
# 7. RAFRAICHISSEMENT « TEMPS REEL »
# ==============================================================================
# Architecture retenue avec l'utilisateur :
#
#   ARRETE MENSUEL : lecture d'un classeur Excel genere par une tache
#     planifiee (Windows Task Scheduler) et depose dans le dossier du
#     projet -- c'est ce que fait deja charger_depuis_excel_securise() /
#     CHEMIN_DEFAUT dans app.py. Rien a changer de ce cote.
#
#   TEMPS REEL : execution directe des fonctions _logic.py contre la base
#     NON ARRETEE (la production courante), a la demande, quand
#     l'utilisateur bascule le selecteur. C'est ce que cette section
#     cable.
#
# Le principe : partir TOUJOURS de l'arrete Excel (l'historique, fiable,
# opposable), et ne SUPERPOSER que le mois courant avec une valeur
# fraichement recalculee, pour les seuls blocs ou c'est possible. On ne
# remplace jamais l'historique par une source live : les mois passes
# restent ceux de l'arrete officiel.

import datetime as _datetime

# Table du contrat -> quels titres d'onglet Excel elle alimente. C'est
# l'image miroir de CAPACITE_TEMPS_REEL (cote data_source.py, indexee par
# titre de tableau) : cette table-ci est indexee par nom de table du
# contrat, pour savoir QUOI recalculer quand on rafraichit.
TITRE_VERS_TABLE_CONTRAT = {
    "Approbations": "commercial",
    "Mises en force": "commercial",
    "Stock des contrats en attente de mise en force": "stock",
    "Structure du portefeuille": "portefeuille",
    "Performances du recouvrement sur les loyers courants": "recouvrement",
    "Recouvrement contentieux": "contentieux",
}

# Deduplique : "Approbations" et "Mises en force" pointent tous deux vers
# 'commercial', qui n'a besoin d'etre rafraichie qu'une fois.
TABLES_TEMPS_REEL = sorted(set(TITRE_VERS_TABLE_CONTRAT.values()))

# Cles qui identifient une ligne au sein de chaque table -- utilisees pour
# ne remplacer QUE le mois courant de l'historique, jamais le reste.
CLES_TABLE = {
    "commercial": ["agence", "mois_num", "bloc", "produit"],
    "stock": ["agence", "mois_num"],
    "portefeuille": ["agence", "categorie"],       # pas de mois : photo du jour
    "recouvrement": ["agence", "mois_num"],
    "contentieux": ["agence", "mois_num"],
}


def rafraichir_temps_reel(donnees, annee: int, mois: int,
                          strict: bool = False):
    """
    Recalcule EN DIRECT les tables eligibles au temps reel, et les
    superpose a 'donnees' (deja chargee depuis l'arrete Excel) sans
    toucher a l'historique.

    Cette fonction est un raccourci pratique pour les tests en ligne de
    commande (voir l'auto-test plus bas) : elle enchaine calculer_toutes_
    tables_temps_reel() puis fusionner_temps_reel(). Cote dashboard,
    app.py appelle les deux etapes SEPAREMENT, pour pouvoir mettre en
    cache uniquement l'appel SQL (qui coute cher) sans jamais mettre en
    cache la fusion avec 'donnees' (qui doit refleter la derniere version
    chargee depuis Excel a chaque execution du script -- voir la note
    dans fusionner_temps_reel ci-dessous).
    """
    tables_live, etat = calculer_toutes_tables_temps_reel(annee, mois, strict)
    donnees = fusionner_temps_reel(donnees, tables_live)
    return donnees, etat


def calculer_toutes_tables_temps_reel(annee: int, mois: int,
                                      strict: bool = False):
    """
    Interroge la base non arretee pour toutes les tables eligibles au
    temps reel, SANS toucher a aucun objet ReportingData.

    Separee de fusionner_temps_reel() a dessein : c'est CETTE fonction
    qu'il faut mettre en cache cote dashboard (elle seule coute un aller-
    retour reseau), jamais la fusion qui doit toujours partir de la
    derniere version de l'arrete Excel charge en memoire.

    Renvoie (tables_live, etat) :
        tables_live : dict {nom_table: DataFrame du mois demande}
        etat        : dict {nom_table: (succes: bool, message: str)}
    """
    tables_live: dict[str, pd.DataFrame] = {}
    etat: dict[str, tuple[bool, str]] = {}

    try:
        connexion = _ouvrir_connexion()
    except Exception as erreur:
        message = f"backend injoignable : {erreur}"
        for nom_table in TABLES_TEMPS_REEL:
            etat[nom_table] = (False, message)
        return tables_live, etat

    try:
        for nom_table in TABLES_TEMPS_REEL:
            try:
                df_live = charger_table(nom_table, connexion, annee, mois,
                                        strict=strict)
            except Exception as erreur:
                etat[nom_table] = (False, str(erreur))
                continue

            if df_live is None:
                etat[nom_table] = (False, "fonction backend non encore écrite")
                continue

            # On ne garde du resultat live que le mois demande : certaines
            # fonctions (commercial, recouvrement, contentieux) renvoient
            # tout l'historique 1..mois par construction, mais seul le
            # dernier point nous interesse ici -- les mois precedents
            # restent ceux, deja verifies, de l'arrete Excel.
            if "mois_num" in df_live.columns:
                df_live = df_live[df_live["mois_num"] == mois]

            if df_live.empty:
                etat[nom_table] = (False, "aucune ligne reçue pour ce mois")
                continue

            tables_live[nom_table] = df_live
            etat[nom_table] = (
                True, f"{len(df_live)} lignes · {_datetime.datetime.now():%H:%M}")
    finally:
        connexion.close()

    return tables_live, etat


def fusionner_temps_reel(donnees, tables_live: dict):
    """
    Superpose des tables live (deja calculees par calculer_toutes_tables_
    temps_reel) sur un ReportingData charge depuis l'arrete Excel.

    NE MET JAMAIS RIEN EN CACHE ICI : cette fonction doit s'executer a
    chaque relance du script Streamlit, sur la version de 'donnees' la
    plus recente. La mettre derriere st.cache_data cote dashboard
    reviendrait a figer un merge sur un ancien classeur Excel si le
    fichier d'arrete change entre deux appels a parametres identiques
    (annee, mois) -- un piege classique du cache par fermeture (closure)
    sur une variable mutable.

    Opere sur une COPIE de 'donnees' : l'objet charge depuis Excel (et
    potentiellement partage par le cache de charger()) n'est jamais
    modifie en place.
    """
    import copy
    donnees = copy.deepcopy(donnees)

    for nom_table, df_live in tables_live.items():
        table_actuelle = getattr(donnees, nom_table)
        if "mois_num" in table_actuelle.columns and not df_live.empty:
            mois_du_live = df_live["mois_num"].iloc[0]
            conserve = table_actuelle[table_actuelle["mois_num"] != mois_du_live]
        else:
            # Table 'portefeuille' : photo unique, sans historique a
            # preserver -- la version live remplace entierement.
            conserve = table_actuelle.iloc[0:0]

        fusion = pd.concat([conserve, df_live], ignore_index=True)
        setattr(donnees, nom_table, fusion)

    return donnees


def titre_vers_table(titre_bloc: str) -> str | None:
    """Traduit un titre de tableau (cote app.py) vers son nom de table."""
    return TITRE_VERS_TABLE_CONTRAT.get(titre_bloc)


# ==============================================================================
# 8. AUTO-TEST  --  python source_sql.py [annee] [mois]
# ==============================================================================

if __name__ == "__main__":
    print("=" * 74)
    print("ETAT DE LA MIGRATION BACKEND")
    print("=" * 74)
    print(f"Dossier backend : {DOSSIER_BACKEND}")
    print(f"  existe : {os.path.isdir(DOSSIER_BACKEND)}")
    print()

    etat = tables_disponibles()
    prets = sum(etat.values())
    for nom_table, disponible in etat.items():
        module, fonction = SOURCES[nom_table]
        marque = "SQL " if disponible else "  . "
        origine = "métier" if nom_table in TABLES_METIER else f"{module}.{fonction}()"
        print(f"  [{marque}] {nom_table:18s} {origine}")

    print()
    print(f"  {prets} / {len(SOURCES)} tables branchées")

    if len(sys.argv) >= 3:
        annee, mois = int(sys.argv[1]), int(sys.argv[2])
        chemin = os.environ.get("LEASECO_REPORTING_XLSX",
                                "Reporting_Mensuel_LEASECO_Juillet_2026.xlsx")
        print("\n" + "=" * 74)
        print(f"CHARGEMENT MIXTE - arrêté {mois:02d}/{annee}")
        print("=" * 74)
        suivi = []
        donnees = charger_mixte(chemin, annee, mois, strict=False, journal=suivi)
        for nom_table, origine, detail in suivi:
            print(f"  {nom_table:18s} {origine:8s} {detail}")

        print("\n--- Contrôles de cohérence ---")
        alertes = controler(donnees)
        if alertes:
            for a in alertes:
                print(f"  [!] {a}")
        else:
            print("  Aucune anomalie détectée.")
    else:
        print("\nPour tester un chargement :  python source_sql.py 2026 7")
