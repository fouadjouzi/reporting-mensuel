"""
================================================================================
 magasin.py  --  CONSERVATION DES DONNEES METIER DEPOSEES
================================================================================

POURQUOI CE FICHIER
-------------------
Deux blocs du reporting ne viennent PAS de Cassiopae :

  * CMP Ressources  -> produit par la Direction Financiere
  * LLD             -> produit par le service LLD

Ils arrivent sous forme de classeurs Excel deposes chaque mois. Le probleme :
un classeur ne porte qu'une fenetre glissante (14 mois pour le CMP, l'annee en
cours pour le LLD). Si on se contente de lire le dernier fichier recu, on perd
l'historique des le 15e mois.

Ce module resout ca : chaque depot est archive tel quel, puis verse dans un
historique cumulatif. L'historique grandit indefiniment ; les fichiers, eux,
restent des fenetres glissantes.

PRINCIPE DE RECONSTRUCTION
--------------------------
Quand deux depots parlent du meme mois, c'est le PLUS RECENT qui gagne. Le
metier corrige parfois un mois deja publie : le dernier fichier recu fait foi.
On garde neanmoins tous les depots, donc on peut toujours repondre a la
question d'audit "qu'avions-nous publie en juillet ?".

ARBORESCENCE CREEE
------------------
    donnees_metier/
      depots/          fichiers Excel recus, archives avec leur horodatage
      historique/
        cmp_ressources.csv    table longue cumulative
        lld.csv               table longue cumulative
        journal.csv           qui a depose quoi, quand

FORMAT DE STOCKAGE
------------------
Du CSV simple, volontairement. Pas de base de donnees : rien a installer,
rien a sauvegarder separement, lisible dans un editeur de texte en cas de
probleme, et versionnable. Le volume reste minuscule (quelques milliers de
lignes par an).

Le jour ou ces donnees seront produites par le backend SQL, il suffira de
remplacer les appels a lire_cmp() / lire_lld() : le dashboard ne verra rien.
================================================================================
"""

from __future__ import annotations

import getpass
import os
import re
import shutil
from datetime import datetime
from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl import load_workbook

import data_source as ds

# ==============================================================================
# 1. EMPLACEMENTS
# ==============================================================================
# Le dossier racine est parametrable par variable d'environnement, pour que
# le passage du poste de test au serveur ne demande aucune modification de code.
#   Windows :  set LEASECO_DONNEES=C:\projets\reporting-mensuel\donnees_metier
#
# Par defaut (si LEASECO_DONNEES n'est pas positionnee) : le dossier est resolu
# par rapport a L'EMPLACEMENT DE CE FICHIER sur le disque, PAS par rapport
# au dossier depuis lequel le processus a ete lance (cwd). Un chemin relatif
# au cwd casse silencieusement des qu'un appelant (tache planifiee, script
# lance d'ailleurs que frontend/) a un dossier de depart different -- aucune
# erreur, juste "aucune donnee disponible". Corrige le 26/08/2026.
RACINE = Path(os.environ.get(
    "LEASECO_DONNEES", str(Path(__file__).resolve().parent / "donnees_metier")))
DOSSIER_DEPOTS = RACINE / "depots"
DOSSIER_HISTORIQUE = RACINE / "historique"

FICHIER_CMP = DOSSIER_HISTORIQUE / "cmp_ressources.csv"
FICHIER_LLD = DOSSIER_HISTORIQUE / "lld.csv"
FICHIER_JOURNAL = DOSSIER_HISTORIQUE / "journal.csv"

# Noms des feuilles reconnues dans un classeur depose.
FEUILLE_CMP = "CMP Ressources"
FEUILLE_LLD = "LLD"


def preparer_dossiers() -> None:
    """Cree l'arborescence si elle n'existe pas encore. Sans effet sinon."""
    DOSSIER_DEPOTS.mkdir(parents=True, exist_ok=True)
    DOSSIER_HISTORIQUE.mkdir(parents=True, exist_ok=True)


# ==============================================================================
# 2. IDENTITE ET DROITS  --  point de branchement Active Directory
# ==============================================================================
#
# Aujourd'hui : on lit le compte Windows qui a lance l'application.
# Demain : l'identite viendra de l'AD. Deux montages possibles, tous deux
# compatibles avec ce qui suit :
#
#   (a) Un reverse-proxy (IIS ou nginx) authentifie l'utilisateur et transmet
#       son login et ses groupes dans des en-tetes HTTP. Streamlit les lit via
#       st.context.headers. C'est le montage le plus simple a faire valider
#       par l'IT : Streamlit ne parle jamais a l'AD directement.
#
#   (b) Une interrogation LDAP depuis Python (bibliotheque ldap3) au moment de
#       la connexion. Plus autonome, mais demande un compte de service et une
#       ouverture de flux vers le controleur de domaine.
#
# Dans les deux cas, SEULES les deux fonctions ci-dessous changent. Le reste
# de l'application interroge utilisateur_peut_importer() et rien d'autre.
# ==============================================================================

# Groupes AD autorises a deposer des donnees, separes par des virgules.
#   set LEASECO_GROUPES_IMPORT=LeaseCo-Reporting-Alimentation,LeaseCo-DirectionFinanciere
GROUPES_AUTORISES = [g.strip() for g in
                     os.environ.get("LEASECO_GROUPES_IMPORT", "").split(",") if g.strip()]


def utilisateur_courant() -> dict:
    """
    Identite de la personne connectee.

    Renvoie un dictionnaire : login, nom affiche, groupes.
    Les groupes sont vides tant que l'AD n'est pas branche.
    """
    try:
        login = getpass.getuser()
    except Exception:
        login = "inconnu"
    return {"login": login, "nom": login, "groupes": []}


def controle_acces_actif() -> bool:
    """Le controle d'acces est-il reellement en place ?"""
    return bool(GROUPES_AUTORISES)


def utilisateur_peut_importer(utilisateur: dict | None = None) -> bool:
    """
    La personne a-t-elle le droit de deposer des donnees ?

    Tant que GROUPES_AUTORISES est vide (AD non branche), on autorise, mais
    l'interface affiche un avertissement bien visible. Refuser par defaut
    bloquerait tout le monde, y compris vous, avant meme que l'AD existe.
    """
    if not controle_acces_actif():
        return True
    u = utilisateur or utilisateur_courant()
    return any(g in GROUPES_AUTORISES for g in u.get("groupes", []))


# ==============================================================================
# 3. LECTURE DE L'HISTORIQUE
# ==============================================================================

def _lire_csv(chemin: Path, colonnes_dates: tuple = ()) -> pd.DataFrame:
    """Lit un fichier d'historique, ou renvoie un tableau vide s'il n'existe pas."""
    if not chemin.exists():
        return pd.DataFrame()
    try:
        df = pd.read_csv(chemin)
    except Exception:
        return pd.DataFrame()
    for col in colonnes_dates:
        if col not in df.columns:
            continue
        # format="mixed" : selon la colonne d'origine, pandas ecrit tantot
        # '2026-06-30', tantot '2026-06-30 00:00:00'. Sans cette option, un
        # historique melangeant les deux formes se transforme en NaT.
        try:
            df[col] = pd.to_datetime(df[col], errors="coerce", format="mixed")
        except (TypeError, ValueError):
            df[col] = pd.to_datetime(df[col], errors="coerce")
    return df


def journal() -> pd.DataFrame:
    """Historique des depots : qui, quoi, quand."""
    return _lire_csv(FICHIER_JOURNAL, ("date_depot", "date_arrete"))


def _consolider(df: pd.DataFrame, cles: list[str]) -> pd.DataFrame:
    """
    Reduit un historique multi-depots a une seule valeur par cle metier.

    Regle : le depot le plus recent gagne. On trie par date de depot
    croissante puis on garde la derniere ligne de chaque groupe.
    """
    if df.empty:
        return df
    d = df.sort_values("date_depot")
    return d.drop_duplicates(subset=cles, keep="last").copy()


def lire_cmp() -> pd.DataFrame:
    """
    Table CMP consolidee : une valeur par (famille, indicateur, mois).

    C'est ici que se joue la reconstruction de l'historique long : chaque
    fichier n'apporte que 14 mois, mais leur union en couvre bien davantage.
    """
    df = _lire_csv(FICHIER_CMP, ("date_depot", "date_arrete", "date_colonne"))
    if df.empty:
        return df
    return _consolider(df, ["famille", "indicateur", "date_colonne"]) \
        .sort_values("date_colonne")


def lire_lld() -> pd.DataFrame:
    """Table LLD consolidee : une valeur par (annee, mois, bloc, categorie)."""
    df = _lire_csv(FICHIER_LLD, ("date_depot", "date_arrete"))
    if df.empty:
        return df
    return _consolider(df, ["annee", "mois_num", "bloc", "categorie"]) \
        .sort_values(["annee", "mois_num"])


def date_arrete(domaine: str):
    """
    Mois d'arrete du domaine ('cmp' ou 'lld'), ou None si aucun depot.

    C'est cette date que le bandeau affiche : le CMP et le LLD ne sont pas
    forcement arretes au meme mois que le reporting Cassiopae, et le lecteur
    doit le savoir avant de comparer des chiffres entre onglets.
    """
    df = lire_cmp() if domaine == "cmp" else lire_lld()
    if df.empty or "date_arrete" not in df.columns:
        return None
    valeurs = pd.to_datetime(df["date_arrete"], errors="coerce").dropna()
    return valeurs.max() if not valeurs.empty else None


def versions(domaine: str) -> pd.DataFrame:
    """Liste des depots successifs d'un domaine, du plus recent au plus ancien."""
    j = journal()
    if j.empty:
        return j
    sel = j[j["domaine"] == domaine].copy()
    return sel.sort_values("date_depot", ascending=False)


def tables_lld(annee_n: int):
    """Tables LLD au format attendu par le dashboard (valeur_n / valeur_n1)."""
    return ds.lld_vers_tables(lire_lld(), annee_n)


# ==============================================================================
# 4. ECRITURE
# ==============================================================================

def _empiler(chemin: Path, nouveau: pd.DataFrame) -> None:
    """
    Ajoute les lignes d'un depot a la fin du fichier d'historique.

    On n'ecrase jamais : on empile. La consolidation se fait a la LECTURE.
    Cette separation est volontaire — elle rend toute erreur reversible,
    puisque rien n'est jamais supprime.
    """
    ancien = _lire_csv(chemin)
    total = pd.concat([ancien, nouveau], ignore_index=True) if not ancien.empty else nouveau
    chemin.parent.mkdir(parents=True, exist_ok=True)
    total.to_csv(chemin, index=False)


def _journaliser(domaine: str, date_depot, date_arrete_, fichier: str,
                 utilisateur: str, nb_lignes: int) -> None:
    ligne = pd.DataFrame([{
        "domaine": domaine, "date_depot": date_depot,
        "date_arrete": date_arrete_, "fichier": fichier,
        "utilisateur": utilisateur, "lignes": nb_lignes,
    }])
    _empiler(FICHIER_JOURNAL, ligne)


def _nom_archive(domaine: str, date_arrete_, nom_origine: str, horodatage: str) -> str:
    """Nom de fichier d'archive lisible et triable : CMP_2026-06-30__20260818-2231.xlsx"""
    arrete = (pd.Timestamp(date_arrete_).strftime("%Y-%m-%d")
              if date_arrete_ is not None else "sans-date")
    extension = Path(nom_origine).suffix or ".xlsx"
    return f"{domaine.upper()}_{arrete}__{horodatage}{extension}"


def inspecter_classeur(source, nom_fichier: str) -> dict:
    """
    Lit un classeur SANS RIEN ECRIRE et decrit ce qu'il contient.

    Sert a l'apercu affiche avant validation dans l'onglet Alimentation :
    la personne voit quel domaine, quel mois d'arrete et combien de lignes
    seront versees, et si ce depot en remplace un existant.

    Un depot errone se propage instantanement a toutes les directions.
    La seconde de relecture coute infiniment moins cher que le rattrapage.
    """
    compte_rendu = {"fichier": nom_fichier, "domaines": [], "erreurs": []}

    if hasattr(source, "seek"):
        source.seek(0)
    try:
        classeur = load_workbook(source, data_only=True)
    except Exception as erreur:
        compte_rendu["erreurs"].append(
            f"Le fichier n'a pas pu être ouvert ({erreur}). "
            f"Vérifiez qu'il s'agit bien d'un classeur .xlsx.")
        return compte_rendu

    feuilles = {ds._normaliser(f): f for f in classeur.sheetnames}

    # --- CMP Ressources -------------------------------------------------------
    nom_cmp = feuilles.get(ds._normaliser(FEUILLE_CMP))
    if nom_cmp:
        df, arrete = ds.extraire_cmp(classeur[nom_cmp])
        if df.empty:
            compte_rendu["erreurs"].append(
                "La feuille « CMP Ressources » a été trouvée mais aucune donnée "
                "n'a pu en être lue. La ligne des dates est-elle bien présente ?")
        else:
            existant = lire_cmp()
            deja = (not existant.empty
                    and arrete is not None
                    and pd.Timestamp(arrete) in
                    set(pd.to_datetime(existant["date_arrete"], errors="coerce")))
            compte_rendu["domaines"].append({
                "domaine": "CMP Ressources", "date_arrete": arrete,
                "lignes": len(df),
                "mois": len(pd.to_datetime(df["date_colonne"],
                                           errors="coerce").dropna().unique()),
                "deja_present": deja,
            })

    # --- LLD ------------------------------------------------------------------
    nom_lld = feuilles.get(ds._normaliser(FEUILLE_LLD))
    if nom_lld:
        df, arrete = ds.extraire_lld_long(classeur[nom_lld])
        df = df[df["valeur"].notna()]
        if df.empty:
            compte_rendu["erreurs"].append(
                "La feuille « LLD » a été trouvée mais ne contient aucune valeur.")
        else:
            existant = lire_lld()
            deja = (not existant.empty
                    and arrete is not None
                    and pd.Timestamp(arrete) in
                    set(pd.to_datetime(existant["date_arrete"], errors="coerce")))
            compte_rendu["domaines"].append({
                "domaine": "LLD", "date_arrete": arrete, "lignes": len(df),
                "mois": int(df["mois_num"].nunique()) if "mois_num" in df else 0,
                "deja_present": deja,
            })

    classeur.close()

    if not compte_rendu["domaines"] and not compte_rendu["erreurs"]:
        compte_rendu["erreurs"].append(
            f"Aucune feuille exploitable. Le classeur doit contenir une feuille "
            f"nommée « {FEUILLE_CMP} » ou « {FEUILLE_LLD} ». "
            f"Feuilles trouvées : {', '.join(classeur.sheetnames)}.")
    return compte_rendu


def ingerer_classeur(source, nom_fichier: str, utilisateur: str | None = None,
                     archiver: bool = True,
                     domaines_autorises: list[str] | None = None,
                     date_arrete_forcee=None) -> dict:
    """
    Lit un classeur depose et verse ses feuilles reconnues dans l'historique.

    'source' peut etre un chemin sur disque ou un flux en memoire (le fichier
    remis par le navigateur). Renvoie un compte rendu que l'interface affiche.

    'domaines_autorises' limite le versement aux domaines dont l'utilisateur
    a le droit ('cmp', 'lld'). None = aucune restriction, ce qui est le cas
    des appels internes (amorcage, dossier de ramassage). Le controle est
    fait ICI et pas seulement dans l'interface : une regle de droit qui ne
    vit que dans l'affichage n'est pas une regle de droit.

    'date_arrete_forcee' : si fournie (pd.Timestamp ou datetime.date), elle
    remplace la date d'arrete lue dans le classeur. C'est la date declaree
    explicitement par le metier dans l'interface de depot -- elle fait foi.
    Pourquoi : le classeur peut contenir une fenetre glissante et la date
    interne n'est pas toujours fiable ; et le metier peut prendre un vieux
    fichier qu'il a simplement mis a jour.
    """
    autorises = None if domaines_autorises is None else \
        {d.strip().lower() for d in domaines_autorises}
    preparer_dossiers()
    utilisateur = utilisateur or utilisateur_courant()["login"]
    horodatage_dt = datetime.now()
    horodatage = horodatage_dt.strftime("%Y%m%d-%H%M%S")

    compte_rendu = {"fichier": nom_fichier, "domaines": [], "erreurs": []}

    try:
        classeur = load_workbook(source, data_only=True)
    except Exception as erreur:
        compte_rendu["erreurs"].append(
            f"Le fichier n'a pas pu être ouvert ({erreur}). "
            f"Vérifiez qu'il s'agit bien d'un classeur .xlsx.")
        return compte_rendu

    feuilles_reconnues = {ds._normaliser(f): f for f in classeur.sheetnames}

    # --- CMP Ressources -------------------------------------------------------
    nom_cmp = feuilles_reconnues.get(ds._normaliser(FEUILLE_CMP))
    if nom_cmp and (autorises is None or "cmp" in autorises):
        df, arrete = ds.extraire_cmp(classeur[nom_cmp])
        if date_arrete_forcee is not None:
            arrete = pd.Timestamp(date_arrete_forcee)
        # AJOUTE (21/10/2026) : on ne verse que les cases qui ont une valeur,
        # exactement comme pour la LLD plus bas. Sinon une case vide du
        # fichier depose -- typiquement une formule (marges J- a Q-, totaux)
        # dont le resultat n'a pas ete enregistre parce que le fichier n'a
        # jamais ete ouvert puis enregistre dans Excel -- ECRASAIT la bonne
        # valeur d'un depot precedent ("le depot le plus recent gagne").
        if not df.empty:
            df = df[df["valeur"].notna()]
        if df.empty:
            compte_rendu["erreurs"].append(
                "La feuille « CMP Ressources » a été trouvée mais aucune donnée "
                "n'a pu en être lue. La ligne des dates est-elle bien présente ?")
        else:
            df.insert(0, "date_depot", horodatage_dt)
            df.insert(1, "date_arrete", arrete)
            _empiler(FICHIER_CMP, df)
            _journaliser("cmp", horodatage_dt, arrete, nom_fichier,
                         utilisateur, len(df))
            compte_rendu["domaines"].append({
                "domaine": "CMP Ressources", "arrete": arrete,
                "lignes": len(df),
                "mois": sorted(pd.to_datetime(df["date_colonne"]).dt.strftime("%m/%Y")
                               .unique().tolist()),
            })

    # --- LLD ------------------------------------------------------------------
    nom_lld = feuilles_reconnues.get(ds._normaliser(FEUILLE_LLD))
    if nom_lld and (autorises is None or "lld" in autorises):
        df, arrete = ds.extraire_lld_long(classeur[nom_lld])
        if date_arrete_forcee is not None:
            arrete = pd.Timestamp(date_arrete_forcee)
        df = df[df["valeur"].notna()]
        if df.empty:
            compte_rendu["erreurs"].append(
                "La feuille « LLD » a été trouvée mais ne contient aucune valeur.")
        else:
            df.insert(0, "date_depot", horodatage_dt)
            df.insert(1, "date_arrete", arrete)
            _empiler(FICHIER_LLD, df)
            _journaliser("lld", horodatage_dt, arrete, nom_fichier,
                         utilisateur, len(df))
            compte_rendu["domaines"].append({
                "domaine": "LLD", "arrete": arrete, "lignes": len(df),
                "mois": sorted(df["annee"].astype(str).unique().tolist()),
            })

    classeur.close()

    if not compte_rendu["domaines"] and not compte_rendu["erreurs"]:
        compte_rendu["erreurs"].append(
            f"Aucune feuille exploitable. Le classeur doit contenir une feuille "
            f"nommée « {FEUILLE_CMP} » ou « {FEUILLE_LLD} ». "
            f"Feuilles trouvées : {', '.join(classeur.sheetnames)}.")
        return compte_rendu

    # --- Archivage du fichier d'origine --------------------------------------
    if archiver and compte_rendu["domaines"]:
        domaine = compte_rendu["domaines"][0]["domaine"].split()[0].lower()
        arrete = compte_rendu["domaines"][0]["arrete"]
        cible = DOSSIER_DEPOTS / _nom_archive(domaine, arrete, nom_fichier, horodatage)
        try:
            if hasattr(source, "read"):
                source.seek(0)
                cible.write_bytes(source.read())
            else:
                shutil.copy2(source, cible)
            compte_rendu["archive"] = str(cible)
        except Exception as erreur:
            compte_rendu["erreurs"].append(f"Archivage impossible : {erreur}")

    return compte_rendu


# ==============================================================================
# 5. AMORÇAGE ET RAMASSAGE AUTOMATIQUE
# ==============================================================================

def historique_vide(domaine: str) -> bool:
    fichier = FICHIER_CMP if domaine == "cmp" else FICHIER_LLD
    return not fichier.exists()


def amorcer(chemin_classeur_principal: str) -> list[str]:
    """
    Premier remplissage de l'historique a partir du classeur de reporting.

    Utile une seule fois : le classeur mensuel contient deja les feuilles
    CMP Ressources et LLD. On evite ainsi de partir d'un dashboard vide en
    attendant le premier depot du metier.
    """
    messages = []
    if not (historique_vide("cmp") or historique_vide("lld")):
        return messages
    if not os.path.exists(chemin_classeur_principal):
        return messages
    resultat = ingerer_classeur(chemin_classeur_principal,
                                os.path.basename(chemin_classeur_principal),
                                utilisateur="amorçage", archiver=False)
    for d in resultat["domaines"]:
        messages.append(f"{d['domaine']} initialisé depuis le classeur de reporting.")
    return messages


def ramasser_dossier(dossier: str | None = None) -> list[dict]:
    """
    Verse automatiquement tout classeur depose dans un dossier surveille.

    C'est la solution d'attente que vous evoquiez : vous posez les fichiers
    du metier dans un repertoire, l'application les avale au demarrage.
    Un fichier deja traite n'est pas relu deux fois (on compare les noms
    presents dans le journal).

    Quand l'interface de depot sera ouverte au metier, ce ramassage restera
    utile pour les reprises et les rattrapages.
    """
    dossier_chemin = Path(dossier or os.environ.get("LEASECO_DEPOT_AUTO",
                                                    RACINE / "a_traiter"))
    if not dossier_chemin.exists():
        return []

    deja_vus = set(journal()["fichier"].astype(str)) if not journal().empty else set()
    resultats = []
    for fichier in sorted(dossier_chemin.glob("*.xlsx")):
        if fichier.name.startswith("~$") or fichier.name in deja_vus:
            continue
        resultats.append(ingerer_classeur(str(fichier), fichier.name,
                                          utilisateur="ramassage automatique"))
    return resultats


def annuler_dernier_depot(domaine: str) -> str:
    """
    Retire du fichier d'historique toutes les lignes du dernier depot.

    Filet de securite pour un depot manifestement errone. L'archive du
    fichier d'origine, elle, reste en place : rien n'est definitivement perdu.
    """
    fichier = FICHIER_CMP if domaine == "cmp" else FICHIER_LLD
    df = _lire_csv(fichier, ("date_depot",))
    if df.empty:
        return "Aucun dépôt à annuler."
    dernier = df["date_depot"].max()
    restant = df[df["date_depot"] != dernier]
    restant.to_csv(fichier, index=False)

    j = journal()
    if not j.empty:
        j = j[~((j["domaine"] == domaine) & (j["date_depot"] == dernier))]
        j.to_csv(FICHIER_JOURNAL, index=False)

    retirees = len(df) - len(restant)
    return (f"Dépôt du {pd.Timestamp(dernier):%d/%m/%Y %H:%M} annulé : "
            f"{retirees} lignes retirées de l'historique.")


# ==============================================================================
# 6. AUTO-TEST  --  python magasin.py <classeur>
# ==============================================================================

if __name__ == "__main__":
    import sys

    preparer_dossiers()
    chemin = (" ".join(sys.argv[1:]) if len(sys.argv) > 1
              else "Reporting_Mensuel_LEASECO_Juillet_2026.xlsx")

    print("Racine des données :", RACINE.resolve())
    print("Utilisateur :", utilisateur_courant())
    print("Contrôle d'accès actif :", controle_acces_actif())
    print()

    for message in amorcer(chemin):
        print("  ", message)

    cmp_ = lire_cmp()
    lld = lire_lld()
    print(f"\nCMP  : {len(cmp_):5d} lignes | arrêté {date_arrete('cmp')}")
    print(f"LLD  : {len(lld):5d} lignes | arrêté {date_arrete('lld')}")
    print("\nJournal des dépôts :")
    print(journal().to_string(index=False) if not journal().empty else "  (vide)")
