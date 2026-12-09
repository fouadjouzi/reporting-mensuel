"""
================================================================================
 contrat.py  --  LE CONTRAT ENTRE LE BACKEND ET LE FRONT
================================================================================

 A QUOI SERT CE FICHIER
 ----------------------
 Il declare, noir sur blanc, ce que chaque fonction de _logic.py doit
 renvoyer : nom des colonnes, type de chaque colonne, valeurs autorisees.

 Et surtout, il sait VERIFIER qu'un DataFrame respecte le contrat, avec un
 message d'erreur comprehensible.

 POURQUOI C'EST INDISPENSABLE
 -----------------------------
 Sans validation, une requete SQL qui renvoie "Alger" au lieu de "ALGER", ou
 "mois" au lieu de "mois_num", ne provoque AUCUNE erreur. Le dashboard
 affiche simplement des graphiques vides, et on cherche pendant des heures.

 Avec ce fichier, on obtient :

     ERREUR sur la table 'commercial' :
       - colonne manquante : 'valeur_n1'
       - colonne 'agence' : valeurs inconnues ['Alger', 'Setif']
         (attendu par exemple : ALGER, SETIF, ORAN...)

 C'est le genre de detail qui fait gagner une semaine sur un projet de
 migration.

 COMMENT L'UTILISER
 ------------------
 Cote backend, a la fin de chaque fonction :

     from contrat import valider
     return valider("commercial", df)

 Si le DataFrame est conforme, il est renvoye tel quel. Sinon, une exception
 explique precisement ce qui cloche.
================================================================================
"""

from __future__ import annotations

import re
import unicodedata

import numpy as np
import pandas as pd

# ==============================================================================
# 1. VOCABULAIRE IMPOSE
# ==============================================================================
# Ces listes ne sont pas indicatives : le front compare les chaines
# CARACTERE PAR CARACTERE. "Alger" et "ALGER" sont deux valeurs differentes.

AGENCES = [
    "ALGER", "SETIF", "ORAN", "ANNABA", "CONSTANTINE", "TIZI-OUZOU",
    "BEJAIA", "TLEMCEN", "BATNA", "BBA", "BLIDA", "DAR-EL-BEIDA",
    "MOSTAGANEM", "HYDRA",
]

# "LeaseCo" est le consolide national. Il DOIT etre present dans les tables
# ventilees par agence : le front ne le recalcule pas, il le lit.
PERIMETRES = ["LeaseCo"] + AGENCES

PRODUITS = ["Leasing Auto", "Leasing Mobilier", "Leasing Immobilier", "Global"]

BLOCS = ["Approbations", "Mises en force", "Taux MEF"]

MOIS_FR = [
    "Janvier", "Février", "Mars", "Avril", "Mai", "Juin",
    "Juillet", "Août", "Septembre", "Octobre", "Novembre", "Décembre",
]

CATEGORIES_RISQUE = [
    "Clients en règle (0j)",
    "Clients avec retard de 1 à 30 j",
    "Clients avec retard de 31 à 60 j",
    "Clients avec retard de 61 à 90 j",
    "Clients avec retard > 90 J",
    "Contentieux",
    "Write off",
]

PRODUITS_QUALITE = ["Tous Produits"] + PRODUITS[:3]

CATEGORIES_LLD = ["LLD", "LCD", "LOA", "MOTO"]


# ==============================================================================
# 2. LES 11 SCHEMAS
# ==============================================================================
# Pour chaque table :
#   cles      : colonnes d'identification (jamais nulles, jamais dupliquees)
#   mesures   : colonnes numeriques (peuvent valoir NaN si la donnee manque)
#   domaines  : valeurs autorisees pour certaines colonnes
#   logic     : le module backend attendu, a titre indicatif
#
# NaN signifie "donnee absente" et se trace comme un trou dans le graphique.
# ZERO signifie "activite nulle" et se trace comme un point a zero.
# Ne renvoyez JAMAIS 0 pour dire "je n'ai pas la donnee" : le graphique
# montrerait une chute d'activite qui n'a pas eu lieu.

SCHEMAS = {

    "commercial": {
        "logic": "approbation_logic.py / mef_logic.py",
        "cles": ["agence", "mois_num", "bloc", "produit"],
        "mesures": ["valeur_n", "valeur_n1"],
        "texte": ["mois"],
        "domaines": {"agence": PERIMETRES, "bloc": BLOCS, "produit": PRODUITS},
        "note": "Approbations, Mises en force et Taux MEF dans UNE table, "
                "distinguees par la colonne 'bloc'. Montants en KDA ; pour "
                "le bloc 'Taux MEF', la valeur est un taux en POURCENTAGE "
                "(11.6 et non 0.116).",
    },

    "budget": {
        "logic": "budget_logic.py",
        "cles": ["agence", "bloc", "produit"],
        "mesures": ["budget_annuel", "realise_cumul", "realise_cumul_n1"],
        "texte": [],
        "domaines": {"agence": PERIMETRES,
                     "bloc": ["Approbations", "Mises en force"],
                     "produit": PRODUITS},
        "note": "Une seule ligne par combinaison, sans dimension temporelle. "
                "Le budget PRORATE est calcule par le front : ne le fournissez "
                "pas.",
    },

    "stock": {
        "logic": "stock_logic.py",
        "cles": ["agence", "mois_num"],
        "mesures": ["engages_n", "non_engages_n", "global_n", "global_n1"],
        "texte": ["mois"],
        "domaines": {"agence": PERIMETRES},
        "note": "global_n doit valoir engages_n + non_engages_n. Le front ne "
                "le recalcule pas : il l'affiche.",
    },

    "encours": {
        "logic": "encours_logic.py",
        "cles": ["agence", "mois_num"],
        "mesures": ["encours_n", "encours_n1", "taux_n", "taux_n1"],
        "texte": ["mois"],
        "domaines": {"agence": PERIMETRES},
        "note": "Les taux sont en POURCENTAGE (11.6), pas en fraction.",
    },

    "portefeuille": {
        "logic": "portefeuille_logic.py",
        "cles": ["agence", "categorie"],
        "mesures": ["nb_clients", "impayes", "encours", "risque_total"],
        "texte": [],
        "booleens": ["sain"],
        "entiers": ["ordre"],
        "domaines": {"agence": PERIMETRES, "categorie": CATEGORIES_RISQUE},
        "note": "Photo au mois d'arrete, sans dimension temporelle. "
                "'ordre' = 0 a 6 selon la gravite. 'sain' = True pour les "
                "deux premieres tranches uniquement. La colonne 'part' est "
                "calculee par le front.",
    },

    "recouvrement": {
        "logic": "recouvrement_logic.py",
        "cles": ["agence", "mois_num"],
        "mesures": ["facturation", "encaissements",
                    "cumul_facturation", "cumul_encaissements"],
        "texte": ["mois"],
        "domaines": {"agence": PERIMETRES},
        "note": "Les ratios sont calcules par le front : ne les fournissez pas.",
    },

    "contentieux": {
        "logic": "contentieux_logic.py",
        "cles": ["agence", "mois_num"],
        "mesures": ["masse_debut", "nouvelles_entrees", "facturation_add",
                    "masse_fin", "encaissements"],
        "texte": ["mois"],
        "domaines": {"agence": PERIMETRES},
        "note": "masse_fin = masse_debut + nouvelles_entrees + "
                "facturation_add - encaissements.",
    },

    "qualite": {
        "logic": "qualite_acceptation_logic.py",
        "cles": ["agence", "mois_num", "produit"],
        "mesures": ["t", "t_1"],
        "texte": ["mois"],
        "domaines": {"agence": PERIMETRES, "produit": PRODUITS_QUALITE},
        "note": "Ratios en FRACTION (0.0034 pour 0,34 %), contrairement aux "
                "taux d'interet. t = periode courante, t_1 = precedente.",
    },

    "lld_flotte": {
        "logic": "lld_logic.py",
        "cles": ["mois_num", "categorie"],
        "mesures": ["valeur_n", "valeur_n1"],
        "texte": ["mois"],
        "domaines": {"categorie": CATEGORIES_LLD},
        "note": "Perimetre national : PAS de colonne 'agence'. "
                "Nombres de vehicules, pas des montants.",
    },

    "lld_clients": {
        "logic": "lld_logic.py",
        "cles": ["mois_num"],
        "mesures": ["valeur_n", "valeur_n1"],
        "texte": ["mois"],
        "domaines": {},
        "note": "Nombre de comptes actifs, perimetre national.",
    },

    "lld_facturation": {
        "logic": "lld_logic.py",
        "cles": ["mois_num"],
        "mesures": ["facturation", "encaissements"],
        "texte": ["mois"],
        "domaines": {},
        "note": "Montants en KDA. Le ratio est calcule par le front.",
    },
}


# ==============================================================================
# 3. LE VALIDATEUR
# ==============================================================================

def _distance_edition(a: str, b: str) -> int:
    """
    Distance de Levenshtein entre deux chaines : nombre minimal
    d'insertions, suppressions ou substitutions pour passer de l'une a
    l'autre. Implementation simple, sans dependance externe -- largement
    suffisante pour comparer des noms d'agence (quelques lettres,
    14 candidats), pas concue pour de gros volumes.
    """
    if len(a) < len(b):
        a, b = b, a
    if not b:
        return len(a)
    ligne_precedente = list(range(len(b) + 1))
    for i, car_a in enumerate(a):
        ligne_courante = [i + 1]
        for j, car_b in enumerate(b):
            cout = 0 if car_a == car_b else 1
            ligne_courante.append(min(
                ligne_precedente[j + 1] + 1,   # suppression
                ligne_courante[j] + 1,          # insertion
                ligne_precedente[j] + cout))    # substitution
        ligne_precedente = ligne_courante
    return ligne_precedente[-1]


def normaliser_agence(nom: str) -> str:
    """
    Convertit un nom d'agence tel que renvoyé par le SQL (colonne
    _Branch_Parameters.Branch, ex. "Sétif", "Tizi-Ouzou", "Dar El Beida")
    en la forme exigée par le contrat (ex. "SETIF", "TIZI-OUZOU",
    "DAR-EL-BEIDA") : majuscules, sans accent, tiret entre les mots.

    QUATRE NIVEAUX DE TOLERANCE, du plus strict au plus permissif. Un nom
    d'agence en base peut porter des defauts qu'aucune table de
    correspondance ecrite a la main ne peut anticiper a coup sur : espace
    de remplissage propre aux colonnes CHAR(n) de SQL Server, caractere
    NUL de completion, accent mal transcode par un mauvais charset de
    connexion. Deviner l'octet exact depuis un message d'erreur affiche
    dans un terminal est un pari perdu d'avance -- le terminal, la
    console Windows et l'encodage du fichier source peuvent chacun
    deformer un caractere invisible avant qu'il n'arrive jusqu'ici.

    1. Correspondance EXACTE dans CORRESPONDANCE_AGENCES (le cas normal,
       une fois la table renseignee).
    2. Nom complet -> code, apres suppression des accents (ex. "Sétif"
       -> "SETIF").
    3. Comparaison "neutralisee" : tout ce qui n'est PAS une lettre ou un
       chiffre est retire des DEUX cotes avant de comparer. Neutralise
       les espaces de remplissage, les NUL, les doubles tirets -- tout
       ecart de PONCTUATION ou d'espacement invisible, quelle que soit sa
       nature exacte.
    4. Tolerance a UNE ou DEUX erreurs de caractere (distance de
       Levenshtein <= 2), pour les accents mal transcodes que le niveau 3
       ne peut pas rattraper (un caractere remplace par un autre n'est
       pas une question de ponctuation). Les 14 noms d'agence sont assez
       distincts les uns des autres pour qu'une correspondance a ce
       niveau soit fiable, pas une coincidence -- verifie par
       _verifier_distinction_agences() en fin de fichier.
       Chaque usage de ce niveau declenche un avertissement explicite :
       une correspondance approchee doit rester visible, jamais
       silencieuse. Ajouter l'entree correspondante a
       CORRESPONDANCE_AGENCES fait taire l'avertissement de façon
       definitive et documentee.
    """
    if nom is None:
        return ""
    texte = str(nom).strip()

    if texte in CORRESPONDANCE_AGENCES:
        return CORRESPONDANCE_AGENCES[texte]

    sans_accent = "".join(
        c for c in unicodedata.normalize("NFKD", texte)
        if unicodedata.category(c) != "Mn")
    base = sans_accent.upper().replace(" ", "-").replace("_", "-")

    if base in PERIMETRES:
        return base
    if base in CORRESPONDANCE_AGENCES:
        return CORRESPONDANCE_AGENCES[base]

    # Niveau 3 : neutraliser toute ponctuation ou espacement invisible,
    # des deux cotes de la comparaison.
    cle_neutre = re.sub(r"[^A-Z0-9]", "", base)
    if cle_neutre:
        for cle_brute, valeur in CORRESPONDANCE_AGENCES.items():
            if re.sub(r"[^A-Z0-9]", "", cle_brute.upper()) == cle_neutre:
                return valeur
        for agence in AGENCES:
            if re.sub(r"[^A-Z0-9]", "", agence) == cle_neutre:
                return agence

    # Niveau 4 : tolerance a un accent mal transcode (1-2 caracteres
    # d'ecart), en dernier recours seulement.
    candidats = sorted(
        ((agence, _distance_edition(base, agence)) for agence in AGENCES),
        key=lambda c: c[1])
    if candidats and candidats[0][1] <= 2:
        meilleur, distance = candidats[0]
        import warnings
        warnings.warn(
            f"normaliser_agence : « {nom!r} » rapproché de « {meilleur} » "
            f"par tolérance (distance {distance}), aucune correspondance "
            f"exacte trouvée. Si c'est correct, ajoutez "
            f"CORRESPONDANCE_AGENCES[{texte!r}] = {meilleur!r} pour lever "
            f"cet avertissement de façon définitive.")
        return meilleur

    return base


def _verifier_distinction_agences(seuil: int = 2) -> list[tuple[str, str, int]]:
    """
    Verifie que les 14 noms d'agence sont assez distincts entre eux pour
    que la tolerance du niveau 4 de normaliser_agence() ne puisse jamais
    confondre deux agences reelles. Renvoie la liste des paires trop
    proches (distance <= seuil) ; une liste vide confirme que la
    tolerance est sans danger.
    """
    trop_proches = []
    for i, a in enumerate(AGENCES):
        for b in AGENCES[i + 1:]:
            d = _distance_edition(a, b)
            if d <= seuil:
                trop_proches.append((a, b, d))
    return trop_proches


# Table de correspondance EXPLICITE, à compléter dès que les vraies valeurs
# de _Branch_Parameters.Branch sont connues. Les clés à gauche sont des
# HYPOTHÈSES à vérifier ; tant qu'elles ne sont pas confirmées, comparez
# systématiquement la sortie de normaliser_agence() à la liste AGENCES
# (voir controler_agences() ci-dessous) avant de faire confiance aux
# résultats.
CORRESPONDANCE_AGENCES: dict[str, str] = {
    "Bordj Bou Arreridj": "BBA",
    "BBA": "BBA",
    # Libelles reels observes dans _Branch_Parameters.Branch le 21/08/2026 :
    "BORJ-BOU-ARRERIDJ": "BBA",
    # "B‚JAIA" (avec un caractere '‚' a la place du 'é') est un symptome
    # d'ENCODAGE, pas une orthographe a mapper comme les autres : c'est le
    # signe d'un charset mal negocie sur la connexion pymssql (Latin-1/
    # CP1252 mal transcode). A CORRIGER EN PRIORITE cote
    # backend/connexion_sqlserver.py (parametre charset="UTF-8" du
    # pymssql.connect), sans quoi TOUT texte remonte du serveur SQL Server -- noms de
    # clients, libelles produits, etc, pas seulement les agences -- risque
    # d'etre corrompu de la meme facon ailleurs dans l'application.
    # Cette entree est un filet de securite temporaire, pas la solution.
    "B‚JAIA": "BEJAIA",
}

# Hassi-Messaoud (Branch_ID 4) est explicitement HORS PERIMETRE du
# reporting (demande metier confirmee dans plusieurs _logic.py : stock,
# recouvrement, portefeuille l'excluent toutes via "WHERE Branch_ID <>
# 4"). Sa presence dans le resultat d'une requete signale que CETTE
# requete-la a oublie le filtre -- vu sur 'encours' (mef_logic.py,
# calculer_encours_par_agence / calculer_taux_productif_par_agence).
#
# On ne l'ajoute PAS a CORRESPONDANCE_AGENCES comme les autres entrees :
# la laisser passer romprait le controle "LeaseCo = somme des 14 agences" en
# ajoutant une 15e agence fantome. Les adaptateurs (table_encours() dans mef_logic.py)
# doivent la retirer explicitement avant validation.
AGENCE_HORS_PERIMETRE = "HASSI-MESSAOUD"


def controler_agences(df: pd.DataFrame, colonne: str = "agence") -> list[str]:
    """
    Renvoie la liste des valeurs de la colonne agence qui, après
    normalisation, ne correspondent à aucune agence du contrat.

    À appeler systématiquement lors du premier branchement d'une table :
    c'est la façon la plus rapide de découvrir l'orthographe exacte
    utilisée par _Branch_Parameters.Branch pour chaque agence.
    """
    if df.empty or colonne not in df.columns:
        return []
    connues = set(PERIMETRES)
    return sorted({v for v in df[colonne].unique() if v not in connues})


class ContratNonRespecte(Exception):
    """Levee quand un DataFrame ne respecte pas le schema attendu."""


def colonnes_attendues(nom_table: str) -> list[str]:
    """Liste complete des colonnes qu'une table doit porter."""
    s = SCHEMAS[nom_table]
    return (list(s["cles"]) + list(s.get("texte", []))
            + list(s.get("entiers", [])) + list(s.get("booleens", []))
            + list(s["mesures"]))


def dataframe_vide(nom_table: str) -> pd.DataFrame:
    """
    Construit un DataFrame VIDE (0 ligne) mais avec les BONS TYPES par
    colonne, pour une table du contrat.

    INDISPENSABLE, ET PAS UN DETAIL : `pd.DataFrame(columns=[...])` donne
    a TOUTES les colonnes le type générique 'object', y compris les
    colonnes booléennes ('sain' sur portefeuille) et numériques. Un
    masque booléen construit sur une colonne 'object' vide (`p["sain"]`
    dtype object, même vide) n'est PAS reconnu comme un masque booléen
    par pandas : `p[~p["sain"]]` bascule alors silencieusement en
    SELECTION DE COLONNES PAR ETIQUETTE plutôt qu'en filtre de lignes, et
    comme la liste est vide, renvoie un DataFrame SANS AUCUNE COLONNE --
    pas zéro ligne avec les bonnes colonnes, zéro colonne du tout. Le
    premier accès a une colonne leve alors un KeyError, silencieux et
    tardif. Vu en test reel le 21/08/2026, tableau de bord ouvert sans
    classeur Excel charge.

    Utiliser CETTE fonction plutot que `pd.DataFrame(columns=...)`
    partout ou une table vide mais correctement typee est necessaire :
    le repli "classeur absent" d'app.py, notamment.
    """
    s = SCHEMAS[nom_table]
    donnees_typees = {}
    for cle in s["cles"]:
        donnees_typees[cle] = pd.Series([], dtype="object")
    for col in s.get("texte", []):
        donnees_typees[col] = pd.Series([], dtype="object")
    for col in s.get("entiers", []):
        donnees_typees[col] = pd.Series([], dtype="Int64")   # nullable
    for col in s.get("booleens", []):
        donnees_typees[col] = pd.Series([], dtype="bool")
    for col in s["mesures"]:
        donnees_typees[col] = pd.Series([], dtype="float64")
    # Ordre du contrat, pas l'ordre d'insertion du dict ci-dessus.
    return pd.DataFrame(donnees_typees)[colonnes_attendues(nom_table)]


def valider(nom_table: str, df: pd.DataFrame,
            strict: bool = True) -> pd.DataFrame:
    """
    Verifie qu'un DataFrame respecte le contrat, et le renvoie.

    strict=True  : leve une exception au moindre ecart (a utiliser en
                   developpement, pour detecter les problemes tot)
    strict=False : se contente d'un avertissement (pour la production, ou
                   mieux vaut un graphique imparfait qu'une page d'erreur)

    Renvoie le DataFrame avec les colonnes dans l'ordre du contrat, ce qui
    rend les comparaisons et les exports reproductibles.
    """
    if nom_table not in SCHEMAS:
        raise ContratNonRespecte(
            f"Table inconnue : '{nom_table}'. "
            f"Tables du contrat : {', '.join(SCHEMAS)}")

    schema = SCHEMAS[nom_table]
    anomalies: list[str] = []

    if df is None:
        anomalies.append("le DataFrame est None")
        df = pd.DataFrame()

    # --- 0. Completion des colonnes deductibles ------------------------------
    # 'mois' se deduit de 'mois_num'. Refuser une table pour cette seule
    # colonne serait pointilleux : on la remplit et on continue. Le contrat
    # doit attraper les vraies erreurs, pas creer des frictions inutiles.
    attendues_init = colonnes_attendues(nom_table)
    if ("mois" in attendues_init and "mois" not in df.columns
            and "mois_num" in df.columns and not df.empty):
        df = df.copy()
        df["mois"] = df["mois_num"].map(
            lambda m: MOIS_FR[int(m) - 1] if 1 <= int(m) <= 12 else "")

    # --- 1. Les colonnes sont-elles toutes la ? ------------------------------
    attendues = colonnes_attendues(nom_table)
    manquantes = [c for c in attendues if c not in df.columns]
    if manquantes:
        anomalies.append(f"colonne(s) manquante(s) : {manquantes}")

    superflues = [c for c in df.columns if c not in attendues]
    if superflues:
        # Non bloquant : une colonne en trop ne casse rien, mais elle signale
        # souvent un malentendu sur ce qui est attendu.
        anomalies.append(f"colonne(s) inattendue(s), ignorée(s) : {superflues}")

    # --- 2. Les cles sont-elles renseignees et uniques ? ---------------------
    cles_presentes = [c for c in schema["cles"] if c in df.columns]
    if cles_presentes and not df.empty:
        for cle in cles_presentes:
            if df[cle].isna().any():
                n = int(df[cle].isna().sum())
                anomalies.append(f"colonne clé '{cle}' : {n} valeur(s) vide(s)")

        doublons = df.duplicated(subset=cles_presentes, keep=False)
        if doublons.any():
            exemple = df.loc[doublons, cles_presentes].head(3).to_dict("records")
            anomalies.append(
                f"{int(doublons.sum())} ligne(s) en double sur "
                f"{cles_presentes}. Exemples : {exemple}")

    # --- 3. Les valeurs appartiennent-elles au vocabulaire ? -----------------
    for colonne, autorisees in schema.get("domaines", {}).items():
        if colonne not in df.columns or df.empty:
            continue
        presentes = set(df[colonne].dropna().unique())
        inconnues = sorted(presentes - set(autorisees))
        if inconnues:
            anomalies.append(
                f"colonne '{colonne}' : valeur(s) inconnue(s) {inconnues[:6]}. "
                f"Attendu parmi : {autorisees[:4]}...")

    # --- 4. Les mois sont-ils bien numerotes de 1 a 12 ? ---------------------
    if "mois_num" in df.columns and not df.empty:
        hors_bornes = df[~df["mois_num"].between(1, 12)]
        if not hors_bornes.empty:
            anomalies.append(
                f"colonne 'mois_num' : {len(hors_bornes)} valeur(s) hors de "
                f"l'intervalle 1-12")

    # --- 5. Les mesures sont-elles numeriques ? ------------------------------
    for colonne in schema["mesures"]:
        if colonne not in df.columns or df.empty:
            continue
        if not pd.api.types.is_numeric_dtype(df[colonne]):
            # Cause la plus frequente : un Decimal SQL Server ou une chaine.
            essai = pd.to_numeric(df[colonne], errors="coerce")
            if essai.isna().all() and df[colonne].notna().any():
                anomalies.append(
                    f"colonne '{colonne}' : type non numérique "
                    f"({df[colonne].dtype}) et non convertible")
            else:
                anomalies.append(
                    f"colonne '{colonne}' : type {df[colonne].dtype}, "
                    f"converti automatiquement en nombre")
                df = df.copy()
                df[colonne] = essai

    # --- Verdict --------------------------------------------------------------
    bloquantes = [a for a in anomalies
                  if "inattendue" not in a and "converti automatiquement" not in a]

    if bloquantes:
        message = (f"Table '{nom_table}' non conforme au contrat :\n  - "
                   + "\n  - ".join(anomalies)
                   + f"\n\nColonnes attendues : {attendues}"
                   + f"\nColonnes reçues    : {list(df.columns)}")
        if strict:
            raise ContratNonRespecte(message)
        import warnings
        warnings.warn(message)

    # --- Normalisation --------------------------------------------------------
    # On ne garde que les colonnes du contrat, dans l'ordre du contrat.
    presentes = [c for c in attendues if c in df.columns]
    df = df[presentes].copy() if presentes else df

    return df


def decrire(nom_table: str) -> str:
    """
    Description lisible d'une table, a copier-coller dans un mail au binome.
    """
    s = SCHEMAS[nom_table]
    lignes = [f"TABLE : {nom_table}",
              f"Module attendu : {s['logic']}",
              "",
              "Colonnes :"]
    for c in s["cles"]:
        dom = s.get("domaines", {}).get(c)
        precision = f"  (valeurs : {', '.join(map(str, dom[:4]))}...)" if dom else ""
        lignes.append(f"  {c:22s} clé{precision}")
    for c in s.get("texte", []):
        lignes.append(f"  {c:22s} texte")
    for c in s.get("entiers", []):
        lignes.append(f"  {c:22s} entier")
    for c in s.get("booleens", []):
        lignes.append(f"  {c:22s} booléen")
    for c in s["mesures"]:
        lignes.append(f"  {c:22s} numérique (NaN si absent)")
    lignes += ["", f"Note : {s['note']}"]
    return "\n".join(lignes)


# ==============================================================================
# 4. AUTO-TEST  --  python contrat.py [nom_table]
# ==============================================================================

if __name__ == "__main__":
    import sys

    if len(sys.argv) > 1:
        print(decrire(sys.argv[1]))
    else:
        print("=" * 74)
        print("CONTRAT BACKEND -> FRONT : 11 tables")
        print("=" * 74)
        for nom, s in SCHEMAS.items():
            cols = colonnes_attendues(nom)
            print(f"\n{nom:18s} ({s['logic']})")
            print(f"   {' | '.join(cols)}")
        print("\n" + "=" * 74)
        print("Détail d'une table :  python contrat.py commercial")