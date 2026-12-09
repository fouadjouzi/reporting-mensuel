"""
================================================================================
 generer_instantane_quotidien.py  --  INSTANTANE QUOTIDIEN DU REPORTING
================================================================================

 A LANCER UNE FOIS PAR JOUR, via le Planificateur de taches Windows.
 Exemple de commande a programmer :

     C:\\projets\\reporting-mensuel\\venv\\Scripts\\python.exe ^
         C:\\projets\\reporting-mensuel\\backend\\run\\generer_instantane_quotidien.py

 CE QUE FAIT CE SCRIPT
 ----------------------
 1. Se connecte a la base de PRODUCTION EN DIRECT (jamais une base
    restauree : c'est tout l'interet, on n'attend plus la restauration
    mensuelle pour avoir un chiffre).
 2. Calcule chaque table du contrat pour la periode du 1er du mois
    courant jusqu'a AUJOURD'HUI inclus.
 3. Ecrit un classeur Excel -- une feuille par table, colonnes brutes du
    contrat -- nomme par la date du jour.
 4. Le range dans data/instantanes_quotidiens/AAAA/MM/.

 CE SCRIPT NE CALCULE JAMAIS DE N-1. La comparaison avec l'annee
 precedente vient exclusivement des archives mensuelles existantes (voir
 data_source.py : resoudre_source_pour_date()), sur les seules dates de
 fin de mois clos.

 SECURITE : ce script est un script de LECTURE seule sur les bases
 metier. Il n'ecrit que dans le systeme de fichiers local
 (data/instantanes_quotidiens/), jamais en base.
================================================================================
"""

from __future__ import annotations

import datetime
import json
import os
import sys
import traceback
from pathlib import Path

# --- Reperage des dossiers du projet -----------------------------------------
# Ce fichier vit dans backend/run/. La racine du projet est donc deux
# niveaux au-dessus.
ICI = Path(__file__).resolve().parent
RACINE_PROJET = ICI.parent.parent
DOSSIER_FRONTEND = RACINE_PROJET / "frontend"
DOSSIER_INSTANTANES = Path(os.environ.get(
    "LEASECO_INSTANTANES", RACINE_PROJET / "data" / "instantanes_quotidiens"))

# On a besoin de contrat.py et source_sql.py, qui vivent cote frontend.
for _chemin in (str(DOSSIER_FRONTEND), str(RACINE_PROJET)):
    if _chemin not in sys.path:
        sys.path.insert(0, _chemin)

import contrat
import source_sql
import data_source as ds
import archive_mensuelle
import magasin
import numpy as np
import pandas as pd

DOSSIER_ARCHIVES = Path(os.environ.get(
    "LEASECO_ARCHIVES", RACINE_PROJET / "data" / "archives_mensuelles"))

# Tables du contrat que ce script sait produire depuis le direct.
# 'qualite' AJOUTEE le 26/08/2026 : la fonction table_qualite() existait
# deja et etait deja branchee dans source_sql.py, mais jamais appelee ici
# -- absence non documentee, pas un choix. 'budget' et 'lld_*' restent hors
# de ce perimetre SQL : budget est traite a part plus bas (voir
# _charger_budget_le_plus_recent), lld_* ne vient jamais de SQL (depots
# metier via magasin.py).
TABLES_QUOTIDIENNES = [
    "commercial", "stock", "encours", "portefeuille",
    "recouvrement", "contentieux", "qualite",
]


def chemin_instantane(date_cible: datetime.date) -> Path:
    """
    Chemin du classeur pour une date donnee, cree l'arborescence
    AAAA/MM/ si necessaire.

    Le classement par annee puis par mois evite un dossier a plusieurs
    centaines de fichiers au bout de quelques annees, et permet de
    purger ou archiver un mois entier d'un coup si besoin un jour.
    """
    dossier = DOSSIER_INSTANTANES / f"{date_cible.year:04d}" / f"{date_cible.month:02d}"
    dossier.mkdir(parents=True, exist_ok=True)
    return dossier / f"reporting_{date_cible.isoformat()}.xlsx"


def generer(date_cible: datetime.date | None = None,
           strict: bool = False) -> dict:
    """
    Genere l'instantane du jour (ou d'une date donnee, pour rejouer un
    jour manque).

    Renvoie un compte rendu structure : quelles tables ont reussi,
    lesquelles ont echoue et pourquoi. Ce compte rendu est aussi ecrit a
    cote du classeur (fichier .json de meme nom), pour qu'un humain ou le
    dashboard puisse savoir, sans rouvrir le classeur, si l'instantane du
    jour est complet ou partiel.
    """
    date_cible = date_cible or datetime.date.today()
    annee, mois = date_cible.year, date_cible.month

    resultat = {
        "date": date_cible.isoformat(),
        "genere_le": datetime.datetime.now().isoformat(timespec="seconds"),
        "tables": {},
    }

    # --- Budget : source separee, pas de requete SQL --------------------------
    # Chargee EN PREMIER, avant meme la tentative de connexion : le Budget
    # ne depend pas de la base SQL Server / Oracle, il n'y a donc aucune raison qu'un
    # backend injoignable l'empeche d'etre disponible aujourd'hui.
    tables_calculees: dict[str, "pd.DataFrame"] = {}
    df_budget = _charger_budget_le_plus_recent(date_cible)
    tables_calculees["budget"] = df_budget
    resultat["tables"]["budget"] = {
        "succes": not df_budget.empty, "lignes": int(len(df_budget))}

    tables_lld = _charger_lld(date_cible)
    tables_calculees.update(tables_lld)
    for nom_table, df_lld in tables_lld.items():
        resultat["tables"][nom_table] = {
            "succes": not df_lld.empty, "lignes": int(len(df_lld))}

    try:
        connexion = source_sql._ouvrir_connexion()
    except Exception as erreur:
        # Le backend est injoignable : on consigne l'echec pour TOUTES
        # les tables SQL plutot que de planter sans laisser de trace. Un
        # instantane manquant est visible ; un script qui plante en
        # silence un jour de conge ne l'est pas. Le Budget, deja charge
        # ci-dessus, reste dans le classeur ecrit malgre tout.
        for nom_table in TABLES_QUOTIDIENNES:
            resultat["tables"][nom_table] = {
                "succes": False, "lignes": 0,
                "erreur": f"backend injoignable : {erreur}"}
        tables_calculees = _completer_historique_depuis_archive(
            date_cible, tables_calculees)
        _ecrire_classeur(date_cible, tables_calculees)
        _ecrire_compte_rendu(date_cible, resultat)
        return resultat

    try:
        for nom_table in TABLES_QUOTIDIENNES:
            try:
                df = source_sql.charger_table(
                    nom_table, connexion, annee, mois, strict=strict)
                if df is None:
                    resultat["tables"][nom_table] = {
                        "succes": False, "lignes": 0,
                        "erreur": "fonction backend non encore écrite"}
                    continue
                tables_calculees[nom_table] = df
                resultat["tables"][nom_table] = {
                    "succes": True, "lignes": int(len(df))}
            except Exception as erreur:
                resultat["tables"][nom_table] = {
                    "succes": False, "lignes": 0, "erreur": str(erreur)}
                if strict:
                    traceback.print_exc()
    finally:
        connexion.close()

    # AJOUTE (30/09/2026) : mois passes repris de l'archive mensuelle
    tables_calculees = _completer_historique_depuis_archive(
        date_cible, tables_calculees)
    _ecrire_classeur(date_cible, tables_calculees)
    _ecrire_compte_rendu(date_cible, resultat)
    return resultat


TABLES_A_COMPLETER = ["commercial", "stock", "encours", "recouvrement",
                      "contentieux", "qualite"]


def _completer_historique_depuis_archive(date_cible: datetime.date,
                                         tables: dict) -> dict:
    """
    AJOUTE le 30/09/2026 -- comble les mois PASSES (janvier a mois-1) que
    le direct SQL ne sait pas reconstituer, a partir de la derniere
    archive mensuelle de la meme annee.

    POURQUOI : certaines requetes sont des PHOTOS du jour (stock, encours,
    masse a recouvrer du contentieux) -- elles ne remplissent que le mois
    courant, les mois precedents restent vides dans l'instantane. C'est
    exactement ce qui faisait disparaitre l'historique des graphiques
    (stock, taux de recouvrement contentieux...) le 29/09/2026. Les mois
    passes sont deja dans l'archive mensuelle (clos, verifies) : on les y
    reprend.

    REGLES :
      - on ne remplit QUE des cases vides, jamais une valeur deja
        calculee par le SQL du jour ;
      - on ne touche QU'AUX mois strictement anterieurs au mois courant
        (le mois courant vient toujours du direct) ;
      - si aucune archive n'est trouvee, on ne fait rien (pas d'erreur).
    """
    annee, mois = date_cible.year, date_cible.month
    if mois == 1:
        return tables  # janvier : aucun mois passe dans l'annee

    # Derniere archive disponible de l'annee, en remontant depuis mois-1
    archive = None
    for m in range(mois - 1, 0, -1):
        chemin = archive_mensuelle.chemin_archive_mois(annee, m, str(DOSSIER_ARCHIVES))
        if chemin is None:
            continue
        try:
            archive = ds.charger_depuis_excel(str(chemin))
            break
        except Exception:
            continue
    if archive is None:
        return tables

    for nom_table in TABLES_A_COMPLETER:
        source = getattr(archive, nom_table, None)
        if source is None or source.empty or "mois_num" not in source.columns:
            continue
        schema = contrat.SCHEMAS[nom_table]
        cles = [c for c in schema["cles"] if c in source.columns]
        mesures = [c for c in schema["mesures"] if c in source.columns]
        source = (source[source["mois_num"] < mois][cles + mesures]
                  .drop_duplicates(subset=cles))
        if source.empty:
            continue

        cible = tables.get(nom_table)
        if cible is None or cible.empty:
            # Table du jour absente (SQL en echec) : l'historique vaut
            # mieux que rien -- le mois courant restera vide, visible.
            complet = source.copy()
        else:
            complet = cible.merge(source, on=cles, how="outer",
                                  suffixes=("", "__archive"))
            passe = complet["mois_num"] < mois
            for col in mesures:
                if col + "__archive" not in complet.columns:
                    continue
                if col not in complet.columns:
                    complet[col] = np.nan
                complet.loc[passe, col] = complet.loc[passe, col].fillna(
                    complet.loc[passe, col + "__archive"])
            complet = complet.drop(
                columns=[c for c in complet.columns if c.endswith("__archive")])

        complet["mois"] = complet["mois_num"].map(
            lambda m: contrat.MOIS_FR[int(m) - 1])
        tables[nom_table] = contrat.valider(nom_table, complet, strict=False)
    return tables


def _budget_a_du_contenu(df) -> bool:
    """
    Un DataFrame Budget avec des LIGNES mais des cellules "Cumul"/"Budget"
    pas encore recalculees (donc remplies de NaN) n'est pas ".empty" au
    sens pandas -- mais il n'est pas utilisable pour autant. Verifie ici
    qu'au moins une vraie valeur de budget_annuel existe, pas juste que
    des lignes sont presentes.
    """
    return (not df.empty and "budget_annuel" in df.columns
            and df["budget_annuel"].notna().any())


def _charger_budget_le_plus_recent(date_cible: datetime.date,
                                    mois_recul_max: int = 24):
    """
    Le Budget est une donnee ANNUELLE (fixee une fois par la Direction
    Financiere en debut d'annee, ne change pas d'un jour a l'autre) --
    contrairement aux 7 autres tables, aucune requete SQL ne la produit
    (budget_logic.py n'a jamais ete ecrit, voir source_sql.py).

    Plutot qu'un nouveau mecanisme de depot/cache, on la lit directement
    depuis la DERNIERE archive mensuelle deja generee -- n'importe
    laquelle convient, les chiffres annuels y sont identiques d'un mois a
    l'autre. On remonte mois par mois depuis le mois courant, jusqu'a
    'mois_recul_max' mois en arriere, jusqu'a trouver une archive lisible.

    Renvoie une table vide (pas d'exception) si aucune archive n'est
    trouvee -- un Budget absent doit se voir sur le dashboard, pas faire
    echouer toute la generation du jour.
    """
    annee, mois = date_cible.year, date_cible.month
    for _ in range(mois_recul_max):
        chemin = archive_mensuelle.chemin_archive_mois(
            annee, mois, str(DOSSIER_ARCHIVES))
        if chemin is not None:
            try:
                donnees = ds.charger_depuis_excel(str(chemin))
                # CORRIGE le 29/08/2026 : ".empty" verifie seulement "zero
                # ligne" -- une archive fraichement reconstruite (LLD/CMP
                # ou generer_archive_mensuelle) peut avoir 120 LIGNES mais
                # des cellules "Cumul"/"Budget" pas encore recalculees, donc
                # remplies de NaN. ".empty" valait alors False (les lignes
                # existent bien), le repli vers le mois precedent ne se
                # declenchait JAMAIS, et une archive avec des chiffres
                # inutilisables etait quand meme retournee comme si elle
                # etait bonne. On verifie desormais qu'au moins UNE valeur
                # numerique utile existe reellement, pas juste des lignes.
                if _budget_a_du_contenu(donnees.budget):
                    return donnees.budget
            except Exception:
                pass  # archive illisible : on tente le mois d'avant
        mois -= 1
        if mois == 0:
            mois, annee = 12, annee - 1
    return contrat.dataframe_vide("budget")


def _charger_lld(date_cible: datetime.date) -> dict:
    """
    Recharge LLD (3 tables : flotte, clients, facturation) depuis le CSV
    historique de magasin.py -- pas de requete SQL, LLD ne vient JAMAIS de
    la base (uniquement des depots metier via le dashboard, voir
    l'onglet Alimentation de app.py).

    Contrairement au Budget (annuel, quasi-fixe -- voir
    _charger_budget_le_plus_recent), LLD est remis a jour chaque mois par
    le metier : on relit le CSV en entier a CHAQUE generation, pour que
    l'instantane du jour reflete toujours le dernier depot disponible,
    pas un etat fige.

    Renvoie un dict {"lld_flotte": df, "lld_clients": df,
    "lld_facturation": df}, chacune avec des tables vides (pas
    d'exception) si le CSV est absent ou incomplet.
    """
    annee = date_cible.year
    tables_vides = {
        "lld_flotte": contrat.dataframe_vide("lld_flotte"),
        "lld_clients": contrat.dataframe_vide("lld_clients"),
        "lld_facturation": contrat.dataframe_vide("lld_facturation"),
    }

    try:
        df = magasin.lire_lld()
    except Exception:
        return tables_vides

    if df.empty:
        return tables_vides

    df = df.copy()
    df["annee"] = df["annee"].astype(int)
    df["mois_num"] = df["mois_num"].astype(int)

    # --- Flotte (4 categories, N et N-1) --------------------------------------
    flotte = df[df["bloc"] == "flotte"]
    lignes_flotte = []
    for mois_num in range(1, 13):
        for categorie in ("LLD", "LCD", "LOA", "MOTO"):
            v_n = flotte[(flotte.annee == annee) & (flotte.mois_num == mois_num)
                        & (flotte.categorie == categorie)]["valeur"]
            v_n1 = flotte[(flotte.annee == annee - 1) & (flotte.mois_num == mois_num)
                         & (flotte.categorie == categorie)]["valeur"]
            if v_n.empty and v_n1.empty:
                continue
            lignes_flotte.append({
                "mois_num": mois_num, "mois": contrat.MOIS_FR[mois_num - 1],
                "categorie": categorie,
                "valeur_n": float(v_n.iloc[0]) if not v_n.empty else np.nan,
                "valeur_n1": float(v_n1.iloc[0]) if not v_n1.empty else np.nan,
            })

    # --- Clients (N et N-1) ---------------------------------------------------
    clients = df[df["bloc"] == "clients"]
    lignes_clients = []
    for mois_num in range(1, 13):
        v_n = clients[(clients.annee == annee) & (clients.mois_num == mois_num)]["valeur"]
        v_n1 = clients[(clients.annee == annee - 1) & (clients.mois_num == mois_num)]["valeur"]
        if v_n.empty and v_n1.empty:
            continue
        lignes_clients.append({
            "mois_num": mois_num, "mois": contrat.MOIS_FR[mois_num - 1],
            "valeur_n": float(v_n.iloc[0]) if not v_n.empty else np.nan,
            "valeur_n1": float(v_n1.iloc[0]) if not v_n1.empty else np.nan,
        })

    # --- Facturation (annee N seulement, pas de N-1 dans ce schema) ----------
    factu = df[df["bloc"] == "facturation"]
    lignes_factu = []
    for mois_num in range(1, 13):
        f = factu[(factu.annee == annee) & (factu.mois_num == mois_num)
                 & (factu.categorie == "Facturation")]["valeur"]
        e = factu[(factu.annee == annee) & (factu.mois_num == mois_num)
                 & (factu.categorie == "Encaissements")]["valeur"]
        if f.empty and e.empty:
            continue
        lignes_factu.append({
            "mois_num": mois_num, "mois": contrat.MOIS_FR[mois_num - 1],
            "facturation": float(f.iloc[0]) if not f.empty else np.nan,
            "encaissements": float(e.iloc[0]) if not e.empty else np.nan,
        })

    def _valider_ou_vide(nom_table, lignes):
        if not lignes:
            return contrat.dataframe_vide(nom_table)
        return contrat.valider(nom_table, pd.DataFrame(lignes), strict=False)

    return {
        "lld_flotte": _valider_ou_vide("lld_flotte", lignes_flotte),
        "lld_clients": _valider_ou_vide("lld_clients", lignes_clients),
        "lld_facturation": _valider_ou_vide("lld_facturation", lignes_factu),
    }


def rafraichir_budget(date_cible: datetime.date) -> dict | None:
    """
    Recalcule UNIQUEMENT la feuille Budget d'un instantane deja genere,
    sans toucher aux autres tables -- meme principe que rafraichir_lld().

    POURQUOI CETTE FONCTION EST NECESSAIRE (bug trouve le 27/08/2026) :
    generer() charge le Budget de l'instantane AVANT que l'archive
    mensuelle ne soit (re)generee, le dernier jour du mois -- voir l'ordre
    des appels dans le bloc __main__. Resultat : le Budget de l'instantane
    du jour reflete l'etat de l'archive TEL QU'IL ETAIT AVANT ce lancement,
    jamais la version fraichement reconstruite (avec son recalcul de
    formules) produite par CE MEME lancement.

    Cette fonction est appelee juste apres generer_archive_mensuelle(),
    pour recharger le Budget une fois l'archive a jour -- sans quoi
    "Realisation du budget" et "Budget annuel" restent vides ou perimes
    jusqu'au PROCHAIN instantane genere (le lendemain), voire jusqu'a ce
    qu'une action independante (comme un depot LLD) force un
    rafraichissement complet du fichier.

    Ne fait rien (renvoie None) si aucun instantane n'existe pour cette
    date.
    """
    chemin = chemin_instantane(date_cible)
    if not chemin.exists():
        return None

    import pandas as pd
    import contrat
    classeur_existant = pd.ExcelFile(str(chemin))
    tables = {}
    for nom_table in contrat.SCHEMAS:
        if nom_table in classeur_existant.sheet_names:
            tables[nom_table] = pd.read_excel(classeur_existant, sheet_name=nom_table)
        else:
            tables[nom_table] = contrat.dataframe_vide(nom_table)

    budget_deja_present = tables.get("budget", contrat.dataframe_vide("budget"))
    df_budget = _charger_budget_le_plus_recent(date_cible)

    # CORRIGE le 29/08/2026 : ne JAMAIS ecraser un Budget deja present et
    # UTILISABLE par un rechargement qui revient sans vraies valeurs --
    # garde-fou contre une lecture ratee TRANSITOIRE (par exemple juste
    # apres que l'archive vient d'etre reconstruite + recalculee : le
    # fichier peut ne pas etre encore parfaitement stable au moment
    # precis de cette relecture). Sans ce garde-fou, un Budget qui
    # fonctionnait pouvait se retrouver remplace par du vide (ou des
    # lignes sans valeurs, voir _budget_a_du_contenu) -- pire qu'avant
    # l'appel de cette fonction.
    if not _budget_a_du_contenu(df_budget) and _budget_a_du_contenu(budget_deja_present):
        df_budget = budget_deja_present

    tables["budget"] = df_budget

    _ecrire_classeur(date_cible, tables)
    return {"budget": len(df_budget)}


def rafraichir_lld(date_cible: datetime.date) -> dict:
    """
    Recalcule les 3 feuilles LLD (flotte/clients/facturation) ET la feuille
    Budget d'un instantane DEJA GENERE, sans toucher aux 7 tables SQL deja
    presentes dans ce meme fichier.

    A quoi ca sert : le dashboard lit, pour une date donnee, l'instantane
    de CETTE date -- pas une lecture en direct de magasin.py comme pour
    CMP. Si le metier depose un LLD pour un mois DEJA CLOS (instantane
    deja genere), rien ne se met a jour tout seul sans ca : cette fonction
    est appelee juste apres un depot reussi (voir app.py, onglet
    Alimentation), pour que le dashboard reflete le nouveau depot
    immediatement, sans attendre la prochaine generation quotidienne.

    Budget AUSSI rafraichie ici (CORRIGE le 28/08/2026) : la version
    precedente se contentait de PRESERVER la feuille Budget deja presente
    dans le fichier, sans jamais la reactualiser. Consequence concrete :
    si Budget etait reste casse suite a un recalcul manque plus tot (voir
    le probleme des cellules Cumul/Variation qu'openpyxl efface au moindre
    enregistrement partiel), aucun depot metier ni reinitialisation ne le
    reparait -- seul un vrai passage par generer() (donc la ligne de
    commande complete) le faisait. Desormais, Budget est recharge depuis
    la derniere archive disponible a CHAQUE appel de cette fonction,
    exactement comme le fait generer() -- coherent, plus de decalage
    possible entre "ce qu'un depot dashboard corrige" et "ce qu'une
    regeneration complete corrige".

    Ne fait rien (renvoie None) si aucun instantane n'existe pour cette
    date -- rien a rafraichir, le depot sera de toute facon integre a la
    PROCHAINE generation (voir generer(), qui relit magasin.py a chaque
    execution).
    """
    chemin = chemin_instantane(date_cible)
    if not chemin.exists():
        return None

    # Relit TOUTES les feuilles existantes du fichier (les 7 tables SQL,
    # Budget compris), pour ne perdre aucune table deja presente.
    import pandas as pd
    import contrat
    classeur_existant = pd.ExcelFile(str(chemin))
    tables = {}
    for nom_table in contrat.SCHEMAS:
        if nom_table in classeur_existant.sheet_names:
            tables[nom_table] = pd.read_excel(classeur_existant, sheet_name=nom_table)
        else:
            tables[nom_table] = contrat.dataframe_vide(nom_table)

    # CORRIGE le 29/08/2026, RETOUR EN ARRIERE ASSUME : cette fonction
    # rechargeait AUSSI le Budget depuis l'archive (ajoute le 28/08/2026)
    # -- mauvaise idee, revenue mordre : un depot LLD peut arriver juste
    # apres que remplir_lld_cmp() ait touche a CETTE MEME archive (pour y
    # ecrire les cellules LLD/CMP), ce qui EFFACE au passage les valeurs
    # de formule mises en cache dans TOUT le classeur (limite connue
    # d'openpyxl, voir archive_mensuelle.py) -- y compris celles du
    # Budget, le temps que son propre recalcul se termine. Si CE
    # rechargement de Budget tombait exactement a ce moment-la, il
    # remplacait un Budget qui fonctionnait par une version fraichement
    # (et transitoirement) cassee.
    #
    # LLD et Budget sont deux domaines SANS AUCUN LIEN : un depot LLD n'a
    # aucune raison de toucher au Budget, ni en bien ni en mal. Seules les
    # 3 tables LLD sont donc recalculees ici ; Budget (comme les 7 tables
    # SQL) reste exactement ce qui etait deja dans le fichier. Pour
    # reparer un Budget reellement casse, voir rafraichir_budget() --
    # appelee uniquement apres une VRAIE regeneration d'archive, le seul
    # moment ou ce rechargement a un sens.
    tables_lld = _charger_lld(date_cible)
    tables.update(tables_lld)

    _ecrire_classeur(date_cible, tables)
    resultat = {nom: len(df) for nom, df in tables_lld.items()}
    resultat["budget"] = len(tables.get("budget", contrat.dataframe_vide("budget")))
    return resultat


def _ecrire_classeur(date_cible: datetime.date, tables: dict) -> None:
    """
    Ecrit le classeur de l'instantane : une feuille par table reussie,
    colonnes brutes du contrat, sans mise en forme -- ce fichier n'est
    jamais ouvert directement par un humain, seul le dashboard le relit.
    """
    import pandas as pd

    chemin = chemin_instantane(date_cible)
    with pd.ExcelWriter(chemin, engine="openpyxl") as ecrivain:
        if not tables:
            # Classeur vide mais VALIDE : une feuille sentinelle, pour
            # qu'un classeur "genere mais sans donnees" se distingue
            # clairement d'un classeur absent (openpyxl refuse d'ecrire
            # un classeur sans aucune feuille).
            pd.DataFrame({"info": ["aucune table disponible ce jour"]}).to_excel(
                ecrivain, sheet_name="vide", index=False)
        for nom_table, df in tables.items():
            # Nom de feuille limite a 31 caracteres par Excel : toutes
            # les tables du contrat tiennent largement en dessous.
            df.to_excel(ecrivain, sheet_name=nom_table, index=False)


def _ecrire_compte_rendu(date_cible: datetime.date, resultat: dict) -> None:
    """Depose un .json a cote du classeur, resumant ce qui a reussi."""
    chemin = chemin_instantane(date_cible).with_suffix(".json")
    chemin.write_text(json.dumps(resultat, indent=2, ensure_ascii=False),
                      encoding="utf-8")


def dernier_instantane_disponible(
        avant_le: datetime.date | None = None) -> datetime.date | None:
    """
    Cherche la date la plus recente pour laquelle un instantane existe,
    en remontant depuis 'avant_le' (aujourd'hui par defaut). Utilise par
    le dashboard quand l'utilisateur demande une date dont la tache
    planifiee n'a pas encore genere le fichier (jour meme, avant
    l'execution de la tache).

    Ne remonte jamais avant le 1er janvier de l'annee de 'avant_le' :
    au-dela, ce ne serait plus "le dernier instantane manquant d'un jour
    ou deux", mais un signe que la tache planifiee est cassee depuis
    longtemps -- a signaler explicitement plutot qu'a masquer.
    """
    avant_le = avant_le or datetime.date.today()
    borne = datetime.date(avant_le.year, 1, 1)
    date_essai = avant_le
    while date_essai >= borne:
        if chemin_instantane(date_essai).exists():
            return date_essai
        date_essai -= datetime.timedelta(days=1)
    return None


# ==============================================================================
# AUTO-TEST / EXECUTION DIRECTE
# ==============================================================================
# python generer_instantane_quotidien.py                 -> genere aujourd'hui
# python generer_instantane_quotidien.py 2026-08-15       -> rejoue un jour passe
# python generer_instantane_quotidien.py 2026-08-15 --strict
# python generer_instantane_quotidien.py 2026-07-31 --sans-archive
#     -> genere UNIQUEMENT l'instantane quotidien, MEME si la date tombe
#        un dernier jour de mois -- ne declenche JAMAIS
#        archive_mensuelle.generer_archive_mensuelle(). A utiliser pour
#        tester en toute securite sans risquer d'ecraser une vraie
#        archive mensuelle deja generee et validee.

if __name__ == "__main__":
    mode_strict = "--strict" in sys.argv
    sans_archive = "--sans-archive" in sys.argv
    arguments_date = [a for a in sys.argv[1:]
                      if a not in ("--strict", "--sans-archive")]

    if arguments_date:
        cible = datetime.date.fromisoformat(arguments_date[0])
    else:
        cible = datetime.date.today()

    print(f"Génération de l'instantané du {cible.isoformat()}…")
    compte_rendu = generer(cible, strict=mode_strict)

    reussies = sum(1 for t in compte_rendu["tables"].values() if t["succes"])
    total = len(compte_rendu["tables"])
    print(f"\n{reussies} / {total} tables générées :")
    for nom_table, info in compte_rendu["tables"].items():
        if info["succes"]:
            print(f"  [OK]   {nom_table:14s} {info['lignes']} lignes")
        else:
            # CORRIGE (22/10/2026) : une table simplement VIDE (ex. LLD jamais
            # deposee) n'a pas de message d'erreur ; l'affichage plantait ici,
            # AVANT la generation du classeur du dernier jour.
            print(f"  [ .. ] {nom_table:14s} {info.get('erreur', 'aucune donnée')}")

    print(f"\nClasseur : {chemin_instantane(cible)}")

    # --- Fin de mois : generer aussi l'archive mensuelle classique -----------
    # Se declenche UNIQUEMENT le dernier jour calendaire du mois -- le meme
    # script, execute chaque jour par le Planificateur de taches, produit
    # donc systematiquement les 30 (ou 31) instantanes quotidiens, ET UNE
    # SEULE FOIS par mois, en plus, le classeur d'archive complet.
    #
    # Ne pas confondre avec le mois "clos" (est_fin_de_mois_clos, cote
    # frontend) qui regarde une date PASSEE : ici, on regarde si AUJOURD'HUI
    # (la date effectivement executee) est le dernier jour de SON mois.
    #
    # --sans-archive COURT-CIRCUITE volontairement ce declenchement --
    # utile pour rejouer/tester un 31 du mois SANS toucher a l'archive
    # mensuelle deja generee (cas type : tester le mecanisme d'instantane
    # sur une date de fin de mois, sans vouloir regenerer le vrai fichier
    # de reporting officiel).
    if sans_archive:
        print("\n(--sans-archive : génération de l'archive mensuelle "
              "volontairement sautée, même si c'est un dernier jour du mois.)")
    else:
        import archive_mensuelle
        from backend.config import get_date_reference

        # AJOUTE (22/10/2026, fin de mois automatique) : le classeur d'un mois
        # n'est produit QUE si ce mois est termine (lancement le 1er ou plus
        # tard). Le dernier jour lui-meme, la sauvegarde du soir n'existe pas
        # encore : avec BASE_GESTION=AUTO, le classeur serait construit sur
        # les bases du mois PRECEDENT, sans erreur visible. Le classeur du
        # mois est desormais produit par la fin de mois automatique
        # (backend/run/fin_de_mois.py) ; ce lancement-ci ne fait que la photo.
        mois_non_clos = cible >= get_date_reference()
        # Avec BASE_GESTION=AUTO, les bases suivent le DERNIER mois termine :
        # relancer en decembre la date du 31/10 construirait octobre sur les
        # bases de novembre. On refuse donc si la base calculee n'est pas
        # celle du mois demande (un nom ecrit en clair n'est pas controle :
        # c'est alors un choix explicite de la personne).
        from backend.config import get_bases, get_suffixe_bases
        _bases, _suffixe = get_bases(), get_suffixe_bases()
        _a1, _m1 = (cible.year - 1, 12) if cible.month == 1 else (cible.year, cible.month - 1)
        _attendus = {"BASE_GESTION": ("gestion", f"{cible.month:02d}{cible.year}"),
                     "BASE_GESTION_N1": ("gestion_n1", f"{_m1:02d}{_a1}")}
        bases_hors_mois = [
            f"{var}={_bases[cle]}" for var, (cle, mmaaaa) in _attendus.items()
            if os.getenv(var, "").strip().upper() == "AUTO"
            and not _bases[cle].lower().endswith(f"{mmaaaa}{_suffixe}".lower())]
        base_du_mois = not bases_hors_mois
        if archive_mensuelle.est_dernier_jour_du_mois(cible) and mois_non_clos:
            print(f"\n(Dernier jour du mois, mais le mois n'est pas encore "
                  f"terminé : classeur mensuel NON généré. Il sera produit "
                  f"le 1er par la fin de mois automatique, ou en relançant "
                  f"cette commande avec la date {cible:%Y-%m-%d} à partir "
                  f"du lendemain.)")
        elif archive_mensuelle.est_dernier_jour_du_mois(cible) and not base_du_mois:
            print(f"\nATTENTION : classeur mensuel NON généré. Avec AUTO, les bases "
                  f"désignées aujourd'hui ({', '.join(bases_hors_mois)}) ne sont pas "
                  f"celles de {cible:%m/%Y}. Pour régénérer ce mois, mettre "
                  f"provisoirement dans le .env BASE_GESTION=GESTION"
                  f"{cible.month:02d}{cible.year} et BASE_GESTION_N1=GESTION"
                  f"{_m1:02d}{_a1}, relancer, puis remettre AUTO.")
        elif archive_mensuelle.est_dernier_jour_du_mois(cible):
            print(f"\n{'=' * 60}")
            print(f"Dernier jour du mois : génération de l'archive mensuelle…")
            resultat_archive = archive_mensuelle.generer_archive_mensuelle(
                cible.year, cible.month, strict=mode_strict)
            print(f"  {resultat_archive['message']}")
            if not resultat_archive["succes"]:
                print(f"  ATTENTION : l'archive mensuelle n'a PAS été générée. "
                      f"Le comparatif N-1 restera indisponible pour "
                      f"{cible.strftime('%B %Y')} tant que ce point n'est pas "
                      f"résolu manuellement.")
            else:
                # CORRIGE le 29/08/2026 : rafraichir_budget() existait deja
                # (bug trouve le 27/08/2026 -- Budget charge AVANT que
                # l'archive ne soit reconstruite, donc toujours en retard
                # d'un cran) mais n'etait jamais appelee nulle part -- un
                # correctif ecrit, jamais branche. Sans cet appel, "Budget
                # & Ecarts" restait vide ou perime jusqu'au PROCHAIN
                # instantane, meme avec l'archive fraichement regeneree et
                # recalculee juste au-dessus.
                resultat_budget = rafraichir_budget(cible)
                if resultat_budget is not None:
                    print(f"  Budget rafraîchi après régénération de "
                          f"l'archive : {resultat_budget.get('budget', 0)} lignes.")

    # Code de sortie non nul si AUCUNE table n'a reussi : permet au
    # Planificateur de taches Windows de detecter un echec complet et
    # d'envoyer une alerte, sans pour autant remonter en erreur un jour
    # ou seule une table mineure (contentieux, par exemple) a echoue.
    sys.exit(0 if reussies > 0 else 1)
