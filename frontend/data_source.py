"""
================================================================================
 data_source.py  --  COUCHE D'ACCES AUX DONNEES  (Reporting Mensuel LeaseCo)
================================================================================

ROLE DE CE FICHIER
------------------
C'est le SEUL fichier a modifier le jour ou la source de donnees changera
(aujourd'hui : le classeur Excel  /  demain : les requetes SQL de votre binome).

Le dashboard (app.py) ne sait pas d'ou viennent les donnees. Il consomme
uniquement les "tables canoniques" decrites ci-dessous. Tant que ces tables
gardent les memes colonnes, app.py continue de fonctionner sans modification.

C'est ce qu'on appelle un "contrat de donnees" (data contract).

--------------------------------------------------------------------------------
 CONTRAT DE DONNEES : les 11 tables canoniques (format long / tidy)
--------------------------------------------------------------------------------
 1. commercial     : agence | mois_num | mois | bloc | produit | valeur_n | valeur_n1
                     bloc    in {Approbations, Mises en force, Taux MEF}
                     produit in {Leasing Auto, Leasing Mobilier, Leasing Immobilier, Global}

 2. budget         : agence | bloc | produit | budget_annuel | budget_cumul
                                  | realise_cumul | realise_cumul_n1

 3. stock          : agence | mois_num | mois | engages_n | non_engages_n
                                  | global_n | global_n1

 4. encours        : agence | mois_num | mois | encours_n | encours_n1
                                  | taux_n | taux_n1

 5. portefeuille   : agence | categorie | ordre | nb_clients | impayes
                                  | encours | risque_total | part

 6. recouvrement   : agence | mois_num | mois | facturation | encaissements | ratio
                                  | cumul_facturation | cumul_encaissements | ratio_cumul

 7. contentieux    : agence | mois_num | mois | masse_debut | nouvelles_entrees
                                  | facturation_add | masse_fin | encaissements | ratio

 8. qualite        : agence | mois_num | mois | produit | t | t_1

 9. lld_flotte     : mois_num | mois | categorie | valeur_n | valeur_n1
10. lld_clients    : mois_num | mois | valeur_n | valeur_n1
11. lld_facturation: mois_num | mois | facturation | encaissements | ratio

 + meta : dictionnaire (annee_n, annee_n1, mois_reporting, agences, ...)

--------------------------------------------------------------------------------
 REGLES APPLIQUEES A L'EXTRACTION
--------------------------------------------------------------------------------
 * Toute valeur non numerique ('NC', '#DIV/0!', '#VALUE!', vide) devient NaN.
 * Les mois posterieurs au mois de reporting sont forces a NaN (sinon les
   graphiques affichent une chute a zero sur Aout->Decembre).
 * Aucune colonne de consolidation n'est stockee (Variation, Cumul, Ecart) :
   elles sont TOUJOURS recalculees. Un chiffre stocke deux fois est un chiffre
   qui finira par diverger.
 * Les montants sont en KDA (kilo-dinars), comme dans le classeur d'origine.
================================================================================
"""

from __future__ import annotations

import unicodedata
import os
from dataclasses import dataclass, field
from datetime import date
from typing import Any

import numpy as np
import pandas as pd
from openpyxl import load_workbook

# ==============================================================================
# 1. CONSTANTES DE REFERENCE
# ==============================================================================

MOIS_FR = [
    "Janvier", "Février", "Mars", "Avril", "Mai", "Juin",
    "Juillet", "Août", "Septembre", "Octobre", "Novembre", "Décembre",
]

# Abreviations utilisees sur les axes des graphiques (gain de place)
MOIS_COURT = ["Jan", "Fév", "Mar", "Avr", "Mai", "Juin",
              "Juil", "Aoû", "Sep", "Oct", "Nov", "Déc"]

# Les 3 familles de produits + le total
PRODUITS = ["Leasing Auto", "Leasing Mobilier", "Leasing Immobilier"]
PRODUIT_GLOBAL = "Global"

# Nom du perimetre consolide (la feuille "LeaseCo" du classeur)
PERIMETRE_GLOBAL = "LeaseCo"

# Les 14 agences, dans l'ordre du classeur
AGENCES = [
    "ALGER", "SETIF", "ORAN", "ANNABA", "CONSTANTINE", "TIZI-OUZOU",
    "BEJAIA", "TLEMCEN", "BATNA", "BBA", "BLIDA", "DAR-EL-BEIDA",
    "MOSTAGANEM", "HYDRA",
]

# Libelle "joli" pour l'affichage (le classeur ecrit SETIF, on affiche Sétif)
LIBELLE_AGENCE = {
    "LeaseCo": "Global LeaseCo",
    "ALGER": "Alger", "SETIF": "Sétif", "ORAN": "Oran", "ANNABA": "Annaba",
    "CONSTANTINE": "Constantine", "TIZI-OUZOU": "Tizi-Ouzou", "BEJAIA": "Bejaïa",
    "TLEMCEN": "Tlemcen", "BATNA": "Batna", "BBA": "BBA", "BLIDA": "Blida",
    "DAR-EL-BEIDA": "Dar El Beida", "MOSTAGANEM": "Mostaganem", "HYDRA": "Hydra",
}

# Categories de risque du portefeuille, dans l'ordre de gravite croissante.
# 'ordre' sert a trier les graphiques ; 'sain' sert a calculer le taux de sante.
CATEGORIES_RISQUE = [
    ("Clients en règle (0j)",            0, True),
    ("Clients avec retard de 1 à 30 j",  1, True),
    ("Clients avec retard de 31 à 60 j", 2, False),
    ("Clients avec retard de 61 à 90 j", 3, False),
    ("Clients avec retard > 90 J",       4, False),
    ("Contentieux",                      5, False),
    ("Write off",                        6, False),
]

# Correspondance libelle du budget annuel -> (bloc, produit)
MAP_BUDGET = {
    "Approbations LA": ("Approbations", "Leasing Auto"),
    "Approbations LM": ("Approbations", "Leasing Mobilier"),
    "Approbations LI": ("Approbations", "Leasing Immobilier"),
    "MEF LA":          ("Mises en force", "Leasing Auto"),
    "MEF LM":          ("Mises en force", "Leasing Mobilier"),
    "MEF LI":          ("Mises en force", "Leasing Immobilier"),
}

# Titres des tableaux tels qu'ils apparaissent dans le classeur.
# Ils alimentent le filtre "Tableaux du reporting" de la barre laterale.
TITRES_TABLEAUX = [
    "Approbations",
    "Mises en force",
    "Taux (%) des contrats mis en force",
    "Stock des contrats en attente de mise en force",
    "Encours productif",
    "Structure du portefeuille",
    "Performances du recouvrement sur les loyers courants",
    "Recouvrement contentieux",
    "Qualité d'acceptation",
    "Evolution de la Flotte (LLD)",
    "Evolution Client (LLD)",
    # Renomme le 09/11/2026 (avant : "Facturation et Recouvrement (LLD)").
    "Facturation versus encaissement du mois (LLD)",
    "Budget annuel",
]


# ==============================================================================
# 2. PETITS OUTILS BAS NIVEAU
# ==============================================================================

def _num(valeur: Any) -> float:
    """
    Convertit une cellule Excel en nombre.

    Tout ce qui n'est pas un nombre exploitable ('NC', '#DIV/0!', '#VALUE!',
    texte, cellule vide) devient NaN. NaN = "donnee absente", ce qui permet
    aux graphiques de laisser un trou plutot que de tracer un zero trompeur.
    """
    if valeur is None:
        return np.nan
    if isinstance(valeur, bool):          # True/False n'est jamais une donnee metier ici
        return np.nan
    if isinstance(valeur, (int, float)):
        return float(valeur)
    return np.nan                          # chaine de caracteres -> donnee absente


def _cle_agence(libelle: str) -> str:
    """
    Normalise un nom d'agence pour pouvoir rapprocher les differentes
    orthographes du classeur.

    'Sétif' -> 'SETIF' | 'Dar El Beida' -> 'DAR-EL-BEIDA' | 'Tizi-Ouzou' -> 'TIZI-OUZOU'

    Methode : on retire les accents, on met en majuscules, on remplace les
    espaces par des tirets.
    """
    if libelle is None:
        return ""
    texte = str(libelle).strip()
    # unicodedata.normalize('NFKD', ...) separe la lettre de son accent,
    # puis on supprime les accents (categorie 'Mn' = Mark, nonspacing).
    sans_accent = "".join(
        c for c in unicodedata.normalize("NFKD", texte)
        if unicodedata.category(c) != "Mn"
    )
    return sans_accent.upper().replace(" ", "-").replace("_", "-")


def _trouver_ligne(feuille, texte: str, col_max: int = 3, ligne_max: int = 140) -> int | None:
    """
    Cherche dans les premieres colonnes d'une feuille la ligne qui contient
    exactement un libelle donne, et renvoie son numero.

    Pourquoi ? Le bloc "Structure du portefeuille" n'est pas a la meme ligne
    sur la feuille LeaseCo (ligne 80) et sur les feuilles agences (ligne 92).
    Plutot que de coder les deux cas en dur, on cherche l'ancre par son texte :
    si quelqu'un insere une ligne dans le modele Excel, le code continue a
    fonctionner.
    """
    cible = texte.strip().lower()
    for ligne in range(1, ligne_max + 1):
        for col in range(1, col_max + 1):
            val = feuille.cell(ligne, col).value
            if isinstance(val, str) and val.strip().lower() == cible:
                return ligne
    return None


# ==============================================================================
# 3. CONTENEUR DE RESULTAT
# ==============================================================================

@dataclass
class ReportingData:
    """
    Objet qui transporte l'ensemble des tables canoniques.

    Une dataclass = une classe "boite a donnees" : on declare les champs,
    Python genere automatiquement le constructeur. On y accede ensuite
    par  donnees.commercial,  donnees.portefeuille, etc.
    """
    commercial:      pd.DataFrame = field(default_factory=pd.DataFrame)
    budget:          pd.DataFrame = field(default_factory=pd.DataFrame)
    stock:           pd.DataFrame = field(default_factory=pd.DataFrame)
    encours:         pd.DataFrame = field(default_factory=pd.DataFrame)
    portefeuille:    pd.DataFrame = field(default_factory=pd.DataFrame)
    recouvrement:    pd.DataFrame = field(default_factory=pd.DataFrame)
    contentieux:     pd.DataFrame = field(default_factory=pd.DataFrame)
    qualite:         pd.DataFrame = field(default_factory=pd.DataFrame)
    lld_flotte:      pd.DataFrame = field(default_factory=pd.DataFrame)
    lld_clients:     pd.DataFrame = field(default_factory=pd.DataFrame)
    lld_facturation: pd.DataFrame = field(default_factory=pd.DataFrame)
    meta:            dict = field(default_factory=dict)


# ==============================================================================
# 4. EXTRACTEURS -- une fonction par bloc du reporting
# ==============================================================================
#
# Toutes ces fonctions recoivent une feuille openpyxl deja ouverte et
# renvoient une LISTE DE DICTIONNAIRES (une ligne = un dictionnaire).
# On assemble ensuite le tout en DataFrame. C'est plus lisible et plus
# facile a deboguer qu'une construction de DataFrame en une seule passe.
# ==============================================================================

# Positions des blocs, identiques sur la feuille LeaseCo et sur les 14 agences.
# (ligne_entete = la ligne des noms de produits, ligne_debut = Janvier)
BLOCS_COMMERCIAL = {
    "Approbations":   {"ligne_debut": 10, "ligne_cumul": 22, "ligne_budget": 23},
    "Mises en force": {"ligne_debut": 28, "ligne_cumul": 40, "ligne_budget": 41},
    "Taux MEF":       {"ligne_debut": 46, "ligne_cumul": 58, "ligne_budget": None},
}

# Colonnes (index numerique openpyxl : A=1, B=2, ...) par produit.
# Pour chaque produit : (colonne annee N-1, colonne annee N)
COLONNES_PRODUIT = {
    "Leasing Auto":       (2, 3),    # B, C
    "Leasing Mobilier":   (5, 6),    # E, F
    "Leasing Immobilier": (8, 9),    # H, I
    "Global":             (11, 12),  # K, L
}


def _extraire_commercial(feuille, agence: str, mois_reporting: int) -> list[dict]:
    """
    Extrait les 3 blocs commerciaux : Approbations, Mises en force, Taux MEF.

    Structure lue dans le classeur (identique pour les 15 feuilles) :
        ligne 10-21 : Janvier..Decembre  (Approbations)
        ligne 28-39 : Janvier..Decembre  (Mises en force)
        ligne 46-57 : Janvier..Decembre  (Taux MEF)
    et pour chaque produit, 2 colonnes : annee N-1 puis annee N.
    """
    lignes = []
    for bloc, pos in BLOCS_COMMERCIAL.items():
        for i, nom_mois in enumerate(MOIS_FR):
            ligne_excel = pos["ligne_debut"] + i
            mois_num = i + 1
            for produit, (col_n1, col_n) in COLONNES_PRODUIT.items():
                v_n1 = _num(feuille.cell(ligne_excel, col_n1).value)
                v_n = _num(feuille.cell(ligne_excel, col_n).value)
                # Les mois futurs sont vides dans le modele : on force NaN
                # pour ne pas tracer une chute a zero sur les graphiques.
                if mois_num > mois_reporting:
                    v_n1, v_n = np.nan, np.nan
                lignes.append({
                    "agence": agence,
                    "mois_num": mois_num,
                    "mois": nom_mois,
                    "bloc": bloc,
                    "produit": produit,
                    "valeur_n": v_n,
                    "valeur_n1": v_n1,
                })
    return lignes


def _extraire_budget(feuille, agence: str) -> list[dict]:
    """
    Recupere, pour Approbations et Mises en force :
      - le realise cumule (ligne 22 / 40)
      - le budget cumule au mois de reporting (ligne 23 / 41)
    Le budget ANNUEL est ajoute plus tard depuis la feuille 'Budget annuel'.
    """
    lignes = []
    for bloc in ("Approbations", "Mises en force"):
        pos = BLOCS_COMMERCIAL[bloc]
        for produit, (col_n1, col_n) in COLONNES_PRODUIT.items():
            lignes.append({
                "agence": agence,
                "bloc": bloc,
                "produit": produit,
                "realise_cumul":    _num(feuille.cell(pos["ligne_cumul"], col_n).value),
                "realise_cumul_n1": _num(feuille.cell(pos["ligne_cumul"], col_n1).value),
                "budget_cumul":     _num(feuille.cell(pos["ligne_budget"], col_n).value),
            })
    return lignes


def _extraire_stock(feuille, agence: str, mois_reporting: int) -> list[dict]:
    """
    Bloc "Stock des contrats en attente de mise en force" (lignes 64 a 75).

    Colonnes :  B = global N-1 | C = engages N | D = non engages N | E = global N
    """
    lignes = []
    for i, nom_mois in enumerate(MOIS_FR):
        r = 64 + i
        mois_num = i + 1
        vide = mois_num > mois_reporting
        lignes.append({
            "agence": agence,
            "mois_num": mois_num,
            "mois": nom_mois,
            "global_n1":     np.nan if vide else _num(feuille.cell(r, 2).value),
            "engages_n":     np.nan if vide else _num(feuille.cell(r, 3).value),
            "non_engages_n": np.nan if vide else _num(feuille.cell(r, 4).value),
            "global_n":      np.nan if vide else _num(feuille.cell(r, 5).value),
        })
    return lignes


def _extraire_encours(feuille, agence: str, mois_reporting: int) -> list[dict]:
    """
    Bloc "Encours productif" (lignes 64 a 75, partie droite de la feuille).

    Colonnes : I = encours N-1 | J = encours N | L = taux N-1 | M = taux N
    Le "taux de l'encours productif" est un taux d'interet moyen (~11,5 %),
    pas un pourcentage de completude : on le traite comme un taux en points.
    """
    lignes = []
    for i, nom_mois in enumerate(MOIS_FR):
        r = 64 + i
        mois_num = i + 1
        vide = mois_num > mois_reporting
        lignes.append({
            "agence": agence,
            "mois_num": mois_num,
            "mois": nom_mois,
            "encours_n1": np.nan if vide else _num(feuille.cell(r, 9).value),
            "encours_n":  np.nan if vide else _num(feuille.cell(r, 10).value),
            "taux_n1":    np.nan if vide else _num(feuille.cell(r, 12).value),
            "taux_n":     np.nan if vide else _num(feuille.cell(r, 13).value),
        })
    return lignes


def _extraire_portefeuille(feuille, agence: str) -> list[dict]:
    """
    Bloc "Structure du portefeuille" : photo du risque au mois de reporting.

    ATTENTION : ce bloc n'est PAS a la meme ligne selon les feuilles
    (LeaseCo = ligne 80, agences = ligne 92). On localise donc la premiere
    categorie par son libelle, puis on descend de 7 lignes.

    Colonnes : C = nb clients | D = impayes | E = encours | F = risque total
    (la colonne G '%' du classeur est ignoree : on la recalcule)
    """
    ligne_depart = _trouver_ligne(feuille, "Clients en règle (0j)")
    if ligne_depart is None:
        return []

    lignes = []
    for decalage, (categorie, ordre, sain) in enumerate(CATEGORIES_RISQUE):
        r = ligne_depart + decalage
        lignes.append({
            "agence": agence,
            "categorie": categorie,
            "ordre": ordre,
            "sain": sain,
            "nb_clients":   _num(feuille.cell(r, 3).value),
            "impayes":      _num(feuille.cell(r, 4).value),
            "encours":      _num(feuille.cell(r, 5).value),
            "risque_total": _num(feuille.cell(r, 6).value),
        })
    return lignes


def _extraire_recouvrement(feuille, agence: str, mois_reporting: int) -> list[dict]:
    """
    Bloc "Recouvrement amiable" (lignes 105 a 116).

    Colonnes : B = facturation | C = encaissements
               E = cumul facturation | F = cumul encaissements
    Les ratios sont recalcules (jamais lus depuis Excel).
    """
    lignes = []
    for i, nom_mois in enumerate(MOIS_FR):
        r = 105 + i
        mois_num = i + 1
        vide = mois_num > mois_reporting
        facturation = np.nan if vide else _num(feuille.cell(r, 2).value)
        encaissements = np.nan if vide else _num(feuille.cell(r, 3).value)
        cumul_f = np.nan if vide else _num(feuille.cell(r, 5).value)
        cumul_e = np.nan if vide else _num(feuille.cell(r, 6).value)
        lignes.append({
            "agence": agence,
            "mois_num": mois_num,
            "mois": nom_mois,
            "facturation": facturation,
            "encaissements": encaissements,
            "cumul_facturation": cumul_f,
            "cumul_encaissements": cumul_e,
        })
    return lignes


def _extraire_contentieux(feuille, agence: str, mois_reporting: int) -> list[dict]:
    """
    Bloc "Recouvrement contentieux" (lignes 105 a 116, partie droite).

    Colonnes : H = masse a recouvrer debut de mois | I = nouvelles entrees
               J = facturation additionnelle | K = masse fin de mois
               L = encaissements
    """
    lignes = []
    for i, nom_mois in enumerate(MOIS_FR):
        r = 105 + i
        mois_num = i + 1
        vide = mois_num > mois_reporting
        lignes.append({
            "agence": agence,
            "mois_num": mois_num,
            "mois": nom_mois,
            "masse_debut":      np.nan if vide else _num(feuille.cell(r, 8).value),
            "nouvelles_entrees": np.nan if vide else _num(feuille.cell(r, 9).value),
            "facturation_add":  np.nan if vide else _num(feuille.cell(r, 10).value),
            "masse_fin":        np.nan if vide else _num(feuille.cell(r, 11).value),
            "encaissements":    np.nan if vide else _num(feuille.cell(r, 12).value),
        })
    return lignes


# --- Feuilles annexes ---------------------------------------------------------

# Position des 4 blocs de la feuille "Qualité d'acceptation"
BLOCS_QUALITE = {
    "Tous Produits":      8,
    "Leasing Auto":       24,
    "Leasing Mobilier":   40,
    "Leasing Immobilier": 62,
}


def _extraire_qualite(feuille, mois_reporting: int) -> list[dict]:
    """
    Feuille "Qualité d'acceptation".

    Mise en page : chaque bloc produit contient 15 entites en colonnes
    (GLOBAL + 14 agences), chacune sur 2 colonnes : T (periode courante)
    et T-1 (periode precedente). Les mois sont en lignes.

    Colonnes : B/C = GLOBAL, D/E = ALGER, F/G = SETIF, ... (pas de 2)

    Le ratio mesure les impayes de la production des 12 derniers mois
    rapportes aux echeances facturees : plus il est BAS, mieux c'est.
    """
    entites = [PERIMETRE_GLOBAL] + AGENCES
    lignes = []
    for produit, ligne_janvier in BLOCS_QUALITE.items():
        for i, nom_mois in enumerate(MOIS_FR):
            r = ligne_janvier + i
            mois_num = i + 1
            if mois_num > mois_reporting:
                continue
            for j, entite in enumerate(entites):
                col_t = 2 + 2 * j       # B, D, F, ...
                col_t1 = col_t + 1      # C, E, G, ...
                lignes.append({
                    "agence": entite,
                    "mois_num": mois_num,
                    "mois": nom_mois,
                    "produit": produit,
                    "t":   _num(feuille.cell(r, col_t).value),
                    "t_1": _num(feuille.cell(r, col_t1).value),
                })
    return lignes


def _extraire_budget_annuel(feuille) -> list[dict]:
    """
    Feuille "Budget annuel".

    Mise en page : colonne C = nom d'agence (renseignee une seule fois puis
    vide sur les lignes suivantes), colonne D = libelle du poste,
    colonne E = budget annuel.

    On propage donc le dernier nom d'agence rencontre (technique du
    "forward fill" faite a la main, plus lisible ici qu'un ffill pandas).
    """
    lignes = []
    agence_courante = None
    for r in range(5, 105):
        nom = feuille.cell(r, 3).value          # colonne C
        if isinstance(nom, str) and nom.strip():
            brut = nom.strip()
            agence_courante = (PERIMETRE_GLOBAL if "global" in brut.lower()
                               else _cle_agence(brut))
        libelle = feuille.cell(r, 4).value      # colonne D
        if not isinstance(libelle, str):
            continue
        cle = libelle.strip()
        if cle not in MAP_BUDGET or agence_courante is None:
            continue
        bloc, produit = MAP_BUDGET[cle]
        lignes.append({
            "agence": agence_courante,
            "bloc": bloc,
            "produit": produit,
            "budget_annuel": _num(feuille.cell(r, 5).value),
        })
    return lignes


def _extraire_lld(feuille, mois_reporting: int) -> tuple[list[dict], list[dict], list[dict]]:
    """
    Feuille "LLD" (Location Longue Duree). Trois tableaux :
      - Evolution de la flotte  (lignes 8-19)  : LLD / LCD / LOA / MOTO
      - Evolution client        (lignes 24-35)
      - Facturation & recouvrement (lignes 41-52)
    """
    # --- Flotte : 4 categories, 2 colonnes chacune (N-1 puis N) ---
    colonnes_flotte = {
        "LLD":  (2, 3),    # B, C
        "LCD":  (5, 6),    # E, F
        "LOA":  (8, 9),    # H, I
        "MOTO": (11, 12),  # K, L
    }
    flotte = []
    for i, nom_mois in enumerate(MOIS_FR):
        r = 8 + i
        mois_num = i + 1
        vide = mois_num > mois_reporting
        for categorie, (c1, c2) in colonnes_flotte.items():
            flotte.append({
                "mois_num": mois_num,
                "mois": nom_mois,
                "categorie": categorie,
                "valeur_n1": np.nan if vide else _num(feuille.cell(r, c1).value),
                "valeur_n":  np.nan if vide else _num(feuille.cell(r, c2).value),
            })

    # --- Nombre de clients LLD ---
    clients = []
    for i, nom_mois in enumerate(MOIS_FR):
        r = 24 + i
        mois_num = i + 1
        vide = mois_num > mois_reporting
        clients.append({
            "mois_num": mois_num,
            "mois": nom_mois,
            "valeur_n1": np.nan if vide else _num(feuille.cell(r, 2).value),
            "valeur_n":  np.nan if vide else _num(feuille.cell(r, 3).value),
        })

    # --- Facturation / encaissements LLD ---
    facturation = []
    for i, nom_mois in enumerate(MOIS_FR):
        r = 41 + i
        mois_num = i + 1
        vide = mois_num > mois_reporting
        facturation.append({
            "mois_num": mois_num,
            "mois": nom_mois,
            "facturation":   np.nan if vide else _num(feuille.cell(r, 2).value),
            "encaissements": np.nan if vide else _num(feuille.cell(r, 3).value),
        })

    return flotte, clients, facturation


# ==============================================================================
# 5. FONCTION PRINCIPALE : charger tout le classeur
# ==============================================================================

def charger_depuis_excel(chemin: str) -> ReportingData:
    """
    Point d'entree unique. Ouvre le classeur et renvoie les 11 tables canoniques.

    data_only=True : on lit les VALEURS calculees par Excel, pas les formules.
    """
    classeur = load_workbook(chemin, data_only=True, read_only=False)

    # --- Metadonnees : annee et mois de reporting -----------------------------
    # La feuille 'Budget annuel' porte l'annee en E1 et le mois en E2.
    # C'est l'ancre la plus fiable du classeur.
    feuille_budget = classeur["Budget annuel"]
    annee_n = int(_num(feuille_budget["E1"].value) or 0)
    mois_reporting = int(_num(feuille_budget["E2"].value) or 0)

    # Filet de securite : si l'ancre est absente, on deduit le mois de reporting
    # du dernier mois renseigne dans les approbations de la feuille LeaseCo.
    if not (1 <= mois_reporting <= 12):
        feuille_leaseco = classeur[PERIMETRE_GLOBAL]
        mois_reporting = 0
        for i in range(12):
            if not np.isnan(_num(feuille_leaseco.cell(10 + i, 12).value)):
                mois_reporting = i + 1
    if not annee_n:
        annee_n = 2026

    # --- Feuilles perimetres : LeaseCo + 14 agences -------------------------------
    feuilles_perimetre = [PERIMETRE_GLOBAL] + AGENCES

    l_commercial, l_budget, l_stock = [], [], []
    l_encours, l_portefeuille, l_recouv, l_ctx = [], [], [], []

    for nom_feuille in feuilles_perimetre:
        if nom_feuille not in classeur.sheetnames:
            continue                       # feuille absente -> on ignore proprement
        f = classeur[nom_feuille]
        l_commercial += _extraire_commercial(f, nom_feuille, mois_reporting)
        l_budget += _extraire_budget(f, nom_feuille)
        l_stock += _extraire_stock(f, nom_feuille, mois_reporting)
        l_encours += _extraire_encours(f, nom_feuille, mois_reporting)
        l_portefeuille += _extraire_portefeuille(f, nom_feuille)
        l_recouv += _extraire_recouvrement(f, nom_feuille, mois_reporting)
        l_ctx += _extraire_contentieux(f, nom_feuille, mois_reporting)

    # --- Feuilles annexes -----------------------------------------------------
    l_qualite = []
    if "Qualité d'acceptation" in classeur.sheetnames:
        l_qualite = _extraire_qualite(classeur["Qualité d'acceptation"], mois_reporting)

    l_budget_annuel = _extraire_budget_annuel(feuille_budget)

    l_flotte, l_clients, l_factu = [], [], []
    if "LLD" in classeur.sheetnames:
        l_flotte, l_clients, l_factu = _extraire_lld(classeur["LLD"], mois_reporting)

    classeur.close()

    # --- Assemblage en DataFrames --------------------------------------------
    df_commercial = pd.DataFrame(l_commercial)
    df_budget = pd.DataFrame(l_budget)
    df_stock = pd.DataFrame(l_stock)
    df_encours = pd.DataFrame(l_encours)
    df_portefeuille = pd.DataFrame(l_portefeuille)
    df_recouv = pd.DataFrame(l_recouv)
    df_ctx = pd.DataFrame(l_ctx)
    df_qualite = pd.DataFrame(l_qualite)
    df_flotte = pd.DataFrame(l_flotte)
    df_clients = pd.DataFrame(l_clients)
    df_factu = pd.DataFrame(l_factu)

    # Rattacher le budget annuel au budget cumule (jointure sur 3 cles)
    df_budget_annuel = pd.DataFrame(l_budget_annuel)
    if not df_budget_annuel.empty and not df_budget.empty:
        df_budget = df_budget.merge(
            df_budget_annuel, on=["agence", "bloc", "produit"], how="left"
        )
        # Le budget annuel "Global" n'existe pas dans la feuille : on le somme.
        totaux = (df_budget[df_budget["produit"] != PRODUIT_GLOBAL]
                  .groupby(["agence", "bloc"], as_index=False)["budget_annuel"].sum())
        totaux = totaux.rename(columns={"budget_annuel": "_total"})
        df_budget = df_budget.merge(totaux, on=["agence", "bloc"], how="left")
        est_global = df_budget["produit"] == PRODUIT_GLOBAL
        df_budget.loc[est_global, "budget_annuel"] = df_budget.loc[est_global, "_total"]
        df_budget = df_budget.drop(columns=["_total"])
    else:
        df_budget["budget_annuel"] = np.nan

    # --- Colonnes derivees (toujours recalculees, jamais stockees en amont) ---
    df_recouv = _ajouter_ratios_recouvrement(df_recouv)
    df_ctx = _ajouter_ratio_contentieux(df_ctx)
    df_portefeuille = _ajouter_part_portefeuille(df_portefeuille)
    df_factu = _ajouter_ratio_lld(df_factu)
    meta = {
        "annee_n": annee_n,
        "annee_n1": annee_n - 1,
        "mois_reporting": mois_reporting,
        "libelle_mois_reporting": MOIS_FR[mois_reporting - 1] if mois_reporting else "",
        "agences": AGENCES,
        "perimetres": feuilles_perimetre,
        "unite": "KDA",
        "source": chemin,
    }

    return ReportingData(
        commercial=df_commercial, budget=df_budget, stock=df_stock,
        encours=df_encours, portefeuille=df_portefeuille,
        recouvrement=df_recouv, contentieux=df_ctx, qualite=df_qualite,
        lld_flotte=df_flotte, lld_clients=df_clients, lld_facturation=df_factu,
        meta=meta,
    )

# ==============================================================================
# 6. CALCULS DERIVES
# ==============================================================================

def _division_sure(numerateur, denominateur):
    """
    Division qui ne plante jamais et ne renvoie jamais l'infini.

    En finance, un denominateur nul (aucune facturation sur le mois) doit
    donner "pas de ratio" (NaN) et non une erreur ou un ratio infini.
    """
    num = pd.to_numeric(numerateur, errors="coerce")
    den = pd.to_numeric(denominateur, errors="coerce")
    resultat = num / den.where(den != 0, other=np.nan)
    return resultat.replace([np.inf, -np.inf], np.nan)


def _ajouter_ratios_recouvrement(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty:
        return df
    df = df.copy()
    df["ratio"] = _division_sure(df["encaissements"], df["facturation"])
    df["ratio_cumul"] = _division_sure(df["cumul_encaissements"], df["cumul_facturation"])
    return df


def _ajouter_ratio_contentieux(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty:
        return df
    df = df.copy()
    df["ratio"] = _division_sure(df["encaissements"], df["masse_fin"])
    return df


def _ajouter_part_portefeuille(df: pd.DataFrame) -> pd.DataFrame:
    """Part de chaque categorie de risque dans le risque total de l'agence."""
    if df.empty:
        return df
    df = df.copy()
    total = df.groupby("agence")["risque_total"].transform("sum")
    df["part"] = _division_sure(df["risque_total"], total)
    return df


def _ajouter_ratio_lld(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty:
        return df
    df = df.copy()
    df["ratio"] = _division_sure(df["encaissements"], df["facturation"])
    return df


def calculer_colonnes_derivees(donnees: "ReportingData") -> "ReportingData":
    """
    Applique a UN ReportingData deja construit les quatre colonnes
    calculees (ratio, ratio_cumul, part) sur recouvrement, contentieux,
    portefeuille et lld_facturation.

    POURQUOI CETTE FONCTION EXISTE, SEPAREMENT DE charger_depuis_excel() :
    ces colonnes ne sont JAMAIS stockees en amont, toujours recalculees --
    c'est la regle du contrat de donnees. Mais tant que ce calcul ne
    vivait qu'A L'INTERIEUR de charger_depuis_excel(), tout ReportingData
    construit autrement (le repli "classeur absent" d'app.py, ou une table
    rafraichie en direct via source_sql.fusionner_temps_reel()) se
    retrouvait SANS ces colonnes du tout -- pas juste vides, absentes.
    Un acces a donnees.contentieux["ratio"] y levait alors un KeyError
    pur et simple, plantant toute la page (Streamlit interrompt le rendu
    de la totalite du script des la premiere exception non rattrapee, pas
    seulement le graphique fautif).

    Regle desormais : appeler cette fonction juste apres CHAQUE
    construction ou modification d'un ReportingData, quelle que soit son
    origine (Excel, repli vide, fusion temps reel). Idempotente : la
    rappeler plusieurs fois de suite ne pose aucun probleme, elle
    recalcule simplement les memes colonnes a partir des memes valeurs
    brutes.
    """
    donnees.recouvrement = _ajouter_ratios_recouvrement(donnees.recouvrement)
    donnees.contentieux = _ajouter_ratio_contentieux(donnees.contentieux)
    donnees.portefeuille = _ajouter_part_portefeuille(donnees.portefeuille)
    donnees.lld_facturation = _ajouter_ratio_lld(donnees.lld_facturation)
    return donnees


# ==============================================================================
# 7. FONCTIONS D'AIDE UTILISEES PAR LE DASHBOARD
# ==============================================================================

def variation(valeur_n, valeur_n1):
    """
    Variation relative N / N-1, exprimee en fraction (0.15 = +15 %).

    Renvoie NaN si l'annee N-1 est nulle ou absente : une croissance
    "infinie" par rapport a zero n'a aucun sens pour un comite de direction.
    """
    n = pd.to_numeric(valeur_n, errors="coerce")
    n1 = pd.to_numeric(valeur_n1, errors="coerce")
    if isinstance(n, pd.Series):
        return _division_sure(n - n1, n1.abs())
    if n1 in (0, None) or pd.isna(n1) or pd.isna(n):
        return np.nan
    return (n - n1) / abs(n1)


def ecart_points(valeur_n, valeur_n1):
    """
    Ecart en POINTS pour les taux (taux MEF, taux d'encours productif).

    Passer de 11,6 % a 11,0 % n'est pas "-5 %", c'est "-0,6 point".
    Confondre les deux est une erreur classique de reporting financier.
    """
    n = pd.to_numeric(valeur_n, errors="coerce")
    n1 = pd.to_numeric(valeur_n1, errors="coerce")
    return n - n1


def ratio(numerateur, denominateur):
    """
    Ratio protege, utilisable depuis le dashboard.

    Renvoie NaN plutot qu'une erreur ou un infini quand le denominateur est
    nul : sur un graphique, une valeur manquante se voit, un infini casse
    l'echelle de tout le graphique.
    """
    return _division_sure(numerateur, denominateur)


def cumuler(df: pd.DataFrame, colonnes: list[str], cles: list[str]) -> pd.DataFrame:
    """
    Transforme des valeurs mensuelles en valeurs cumulees depuis janvier.

    Utilise par le selecteur "Granularite : Cumulé" du dashboard.
    """
    if df.empty:
        return df
    df = df.sort_values(cles + ["mois_num"]).copy()
    for col in colonnes:
        df[col] = df.groupby(cles, dropna=False)[col].cumsum()
    return df


def libelle(agence: str) -> str:
    """Nom d'affichage d'un perimetre ('SETIF' -> 'Sétif')."""
    return LIBELLE_AGENCE.get(agence, agence.title())


# ==============================================================================
# 8. FRAICHEUR DES DONNEES  --  arrete mensuel contre temps reel
# ==============================================================================
#
# Toutes les donnees du reporting ne vieillissent pas a la meme vitesse, et
# surtout, toutes ne PEUVENT PAS etre recalculees a l'instant t :
#
#   * Les bases GESTION et ENTREPOT restaurees en fin de mois sont des images
#     figees : par construction, elles ne bougent plus.
#   * La base ENTREPOT de production, elle, est a jour en continu.
#   * La table clientx du serveur SQL Server est un instantane calcule sur getdate() : elle
#     ne sait repondre QUE pour aujourd'hui, jamais pour une date passee.
#
# Ce dictionnaire declare, bloc par bloc, ce qui est techniquement possible.
# Le dashboard s'en sert pour afficher un badge de fraicheur et pour n'activer
# le mode temps reel que la ou il a un sens. Quand la couche SQL sera branchee,
# c'est la seule table a mettre a jour : l'interface suit automatiquement.
#
#   possible : le bloc peut-il etre recalcule a la demande ?
#   source   : d'ou viendrait la valeur temps reel
#   note     : ce qu'il faut dire a l'utilisateur
# ==============================================================================

CAPACITE_TEMPS_REEL = {
    "Approbations": dict(
        possible=True, source="ENTREPOT production",
        note="La base ENTREPOT de production est alimentée en continu."),
    "Mises en force": dict(
        possible=True, source="ENTREPOT production",
        note="La base ENTREPOT de production est alimentée en continu."),
    "Stock des contrats en attente de mise en force": dict(
        possible=True, source="ENTREPOT production",
        note="Écart entre approbations et mises en force, calculable à la demande."),
    "Encours productif": dict(
        possible=False, source="GESTION arrêtée",
        note="Nécessite l'image figée de fin de mois : pas de calcul intermédiaire fiable."),
    "Structure du portefeuille": dict(
        possible=True, source="clientx (SQL Server)",
        note="La table clientx est un instantané du jour : elle ne sait répondre "
             "que pour aujourd'hui, jamais pour une date passée."),
    "Performances du recouvrement sur les loyers courants": dict(
        possible=True, source="ENTREPOT production",
        note="Facturation et encaissements sont enregistrés au fil de l'eau."),
    "Recouvrement contentieux": dict(
        possible=True, source="ENTREPOT production",
        note="Masse et encaissements suivis en continu."),
    "Qualité d'acceptation": dict(
        possible=False, source="GESTION arrêtée",
        note="Ratio calculé sur 12 mois glissants à partir des bases arrêtées."),
    "Budget annuel": dict(
        possible=False, source="Budget validé",
        note="Enveloppe annuelle figée, sans objet en temps réel."),
    "CMP Ressources": dict(
        possible=False, source="Fichier métier",
        note="Produit hors Cassiopae et déposé manuellement par la Direction Financière."),
    "LLD": dict(
        possible=False, source="Fichier métier",
        note="Produit hors Cassiopae et déposé manuellement par le service LLD."),
}


# ==============================================================================
# 9. CMP RESSOURCES  --  extraction autonome
# ==============================================================================
#
# La feuille est batie a l'envers des autres : les MOIS sont en COLONNES
# (fenetre glissante de 14 mois, du plus recent au plus ancien) et les
# INDICATEURS en lignes. Elle n'est donc pas rattachable au modele
# "agence x mois" du reste du reporting : elle a sa propre table.
#
# Table canonique produite :
#     date_colonne | famille | indicateur | type | valeur
#     type in {taux, ratio, montant}
# ==============================================================================

# Familles des indicateurs codes (colonne A du fichier : 'A-', 'B-', ...)
CMP_FAMILLES_CODES = {
    "A": ("Taux de placement", "taux"),
    "B": ("Taux de placement", "taux"),
    "C": ("Taux de placement", "taux"),
    "D": ("Coût des ressources longues", "taux"),
    "E": ("Coût des ressources longues", "taux"),
    "F": ("Coût des ressources longues", "taux"),
    "G": ("Coût des ressources courtes", "taux"),
    "H": ("Coût des ressources courtes", "taux"),
    "I": ("Coût des ressources courtes", "taux"),
    "J": ("Marges", "taux"),
    "K": ("Marges", "taux"),
    "L": ("Risque de taux", "montant"),
    "M": ("Risque de taux", "montant"),
    "N": ("Risque de taux", "ratio"),
    "O": ("Risque de transformation", "montant"),
    "P": ("Risque de transformation", "montant"),
    "Q": ("Risque de transformation", "ratio"),
}

# Les trois blocs de detail du bas de la feuille, reperes par leur
# premiere et derniere ligne (on cherche les libelles, pas les numeros de
# ligne : le fichier peut bouger d'un mois sur l'autre).
CMP_BLOCS_DETAIL = [
    ("Composition des ressources à taux variable",
     "Emprunts Obligataires", "% des ressources à TV (3)=(1)/(2)"),
    ("Composition des emplois à plus d'un an",
     "Risque total du portefeuille", "Emplois à plus d'un an"),
    ("Composition des ressources à plus d'un an",
     "Fonds propres nets", "Ressources à plus d'un an"),
]


def _normaliser(texte) -> str:
    """Minuscules, sans accents, espaces normalises : pour comparer des libelles."""
    if texte is None:
        return ""
    brut = str(texte).replace("\n", " ").strip()
    sans_accent = "".join(
        c for c in unicodedata.normalize("NFKD", brut)
        if unicodedata.category(c) != "Mn"
    )
    return " ".join(sans_accent.lower().split())


def extraire_cmp(feuille) -> tuple[pd.DataFrame, object]:
    """
    Lit une feuille 'CMP Ressources' et renvoie (table longue, date d'arrete).

    La date d'arrete est la plus recente des colonnes de dates.
    """
    # --- 1. Reperer la ligne d'en-tete portant les dates ---------------------
    ligne_dates, colonnes_dates = None, {}
    for r in range(1, 15):
        trouvees = {}
        for c in range(1, feuille.max_column + 1):
            val = feuille.cell(r, c).value
            if hasattr(val, "year") and hasattr(val, "month"):
                trouvees[c] = pd.Timestamp(val).normalize()
        if len(trouvees) >= 4:          # au moins 4 dates = c'est l'en-tete
            ligne_dates, colonnes_dates = r, trouvees
            break

    if ligne_dates is None:
        return pd.DataFrame(), None

    date_arrete = max(colonnes_dates.values())

    # --- 2. Indicateurs codes (colonne A : 'A-', 'B-', ...) ------------------
    lignes = []
    derniere_codee = ligne_dates
    for r in range(ligne_dates + 1, feuille.max_row + 1):
        code_brut = feuille.cell(r, 1).value
        if not isinstance(code_brut, str):
            continue
        code = code_brut.strip().rstrip("-").strip().upper()
        if code not in CMP_FAMILLES_CODES:
            continue
        intitule = feuille.cell(r, 2).value
        if not isinstance(intitule, str) or not intitule.strip():
            continue
        famille, type_ = CMP_FAMILLES_CODES[code]
        derniere_codee = r
        for col, dt in colonnes_dates.items():
            lignes.append({
                "date_colonne": dt, "famille": famille, "code": code,
                "indicateur": " ".join(intitule.split()),
                "type": type_, "valeur": _num(feuille.cell(r, col).value),
            })

    # --- 3. Blocs de detail du bas de la feuille -----------------------------
    # On indexe une fois les libelles de la colonne B situes SOUS la derniere
    # ligne codee, pour ne pas confondre 'Risque total du portefeuille' du
    # bloc M- avec celui du bloc detail.
    index_libelles = {}
    for r in range(derniere_codee + 1, feuille.max_row + 1):
        val = feuille.cell(r, 2).value
        if isinstance(val, str) and val.strip():
            index_libelles.setdefault(_normaliser(val), r)

    for famille, debut, fin in CMP_BLOCS_DETAIL:
        r_debut = index_libelles.get(_normaliser(debut))
        r_fin = index_libelles.get(_normaliser(fin))
        if r_debut is None or r_fin is None or r_fin < r_debut:
            continue
        for r in range(r_debut, r_fin + 1):
            intitule = feuille.cell(r, 2).value
            if not isinstance(intitule, str) or not intitule.strip():
                continue
            propre = " ".join(intitule.split())
            type_ = "ratio" if "%" in propre else "montant"
            for col, dt in colonnes_dates.items():
                lignes.append({
                    "date_colonne": dt, "famille": famille, "code": "",
                    "indicateur": propre, "type": type_,
                    "valeur": _num(feuille.cell(r, col).value),
                })

    df = pd.DataFrame(lignes)
    if not df.empty:
        # Un libelle identique peut apparaitre dans deux blocs : on garde
        # la premiere occurrence par (famille, indicateur, date).
        df = df.drop_duplicates(subset=["famille", "indicateur", "date_colonne"])
    return df, date_arrete


def extraire_lld_long(feuille, annee_n: int | None = None
                      ) -> tuple[pd.DataFrame, object]:
    """
    Lit une feuille 'LLD' et renvoie (table longue absolue, date d'arrete).

    Difference avec _extraire_lld() : ici on produit des annees ABSOLUES
    (2025, 2026) au lieu de colonnes valeur_n / valeur_n1. C'est
    indispensable pour empiler les depots successifs dans un historique :
    'annee N' ne veut plus rien dire quand on melange trois fichiers
    deposes a trois dates differentes.

    Table produite : annee | mois_num | bloc | categorie | valeur
        bloc in {flotte, clients, facturation}
    """
    # L'annee de reference est en M1 dans le modele ; sinon on la fournit.
    if annee_n is None:
        brut = feuille.cell(1, 13).value
        annee_n = int(brut) if isinstance(brut, (int, float)) and brut > 1900 else None
    if annee_n is None:
        # CORRIGE (30/09/2026) : M1 est une FORMULE (='Budget annuel'!E1),
        # souvent illisible dans un fichier depose. L'ancien repli "annee
        # du jour" etait faux en janvier : un LLD de decembre 2026 depose
        # le 5 janvier 2027 aurait ete range en 2027. Regle : si le fichier
        # contient des mois POSTERIEURS au mois d'aujourd'hui, il concerne
        # forcement l'annee precedente (on ne depose pas le futur).
        aujourdhui = date.today()
        annee_n = aujourdhui.year
        dernier_rempli = 0
        for i in range(12):
            if any(isinstance(feuille.cell(8 + i, c).value, (int, float))
                   for c in (3, 6, 9, 12)):
                dernier_rempli = i + 1
        if dernier_rempli > aujourdhui.month:
            annee_n -= 1

    lignes = []

    def ajouter(bloc, categorie, ligne_depart, col_n1, col_n):
        for i in range(12):
            r = ligne_depart + i
            for annee, col in ((annee_n - 1, col_n1), (annee_n, col_n)):
                valeur = _num(feuille.cell(r, col).value)
                lignes.append({"annee": annee, "mois_num": i + 1, "bloc": bloc,
                               "categorie": categorie, "valeur": valeur})

    for categorie, (c1, c2) in {"LLD": (2, 3), "LCD": (5, 6),
                                "LOA": (8, 9), "MOTO": (11, 12)}.items():
        ajouter("flotte", categorie, 8, c1, c2)

    ajouter("clients", "Clients", 24, 2, 3)

    # Facturation : la feuille ne porte QUE l'annee courante (pas de N-1).
    for i in range(12):
        r = 41 + i
        for categorie, col in (("Facturation", 2), ("Encaissements", 3)):
            lignes.append({"annee": annee_n, "mois_num": i + 1,
                           "bloc": "facturation", "categorie": categorie,
                           "valeur": _num(feuille.cell(r, col).value)})

    df = pd.DataFrame(lignes)

    # Date d'arrete = dernier mois de l'annee courante reellement renseigne
    # sur la flotte (le bloc le plus fiablement rempli).
    dispo = df[(df["annee"] == annee_n) & (df["bloc"] == "flotte")
               & df["valeur"].notna()]
    dernier = int(dispo["mois_num"].max()) if not dispo.empty else 0
    date_arrete = (pd.Timestamp(year=annee_n, month=dernier, day=1)
                   + pd.offsets.MonthEnd(0)) if dernier else None

    return df, date_arrete


def lld_vers_tables(df_long: pd.DataFrame, annee_n: int
                    ) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    """
    Convertit la table LLD longue (annees absolues) vers les trois tables
    attendues par le dashboard (valeur_n / valeur_n1).

    C'est l'adaptateur entre le format de stockage (absolu, empilable) et le
    format d'affichage (comparatif N / N-1).
    """
    vides = (pd.DataFrame(), pd.DataFrame(), pd.DataFrame())
    if df_long is None or df_long.empty:
        return vides

    def pivoter(bloc: str, avec_categorie: bool) -> pd.DataFrame:
        sel = df_long[df_long["bloc"] == bloc]
        if sel.empty:
            return pd.DataFrame()
        cles = ["mois_num"] + (["categorie"] if avec_categorie else [])
        n = (sel[sel["annee"] == annee_n]
             .groupby(cles, as_index=False)["valeur"].sum(min_count=1)
             .rename(columns={"valeur": "valeur_n"}))
        n1 = (sel[sel["annee"] == annee_n - 1]
              .groupby(cles, as_index=False)["valeur"].sum(min_count=1)
              .rename(columns={"valeur": "valeur_n1"}))
        res = n.merge(n1, on=cles, how="outer")
        res["mois"] = res["mois_num"].map(lambda m: MOIS_FR[int(m) - 1])
        return res.sort_values(cles)

    flotte = pivoter("flotte", True)
    clients = pivoter("clients", False)

    factu = df_long[(df_long["bloc"] == "facturation")
                    & (df_long["annee"] == annee_n)]
    if factu.empty:
        facturation = pd.DataFrame()
    else:
        facturation = factu.pivot_table(index="mois_num", columns="categorie",
                                        values="valeur", aggfunc="sum").reset_index()
        for col in ("Facturation", "Encaissements"):
            if col not in facturation.columns:
                facturation[col] = np.nan
        facturation = facturation.rename(columns={"Facturation": "facturation",
                                                  "Encaissements": "encaissements"})
        facturation["mois"] = facturation["mois_num"].map(lambda m: MOIS_FR[int(m) - 1])
        facturation = _ajouter_ratio_lld(facturation)

    return flotte, clients, facturation


# ==============================================================================
# 10. AUTO-TEST  --  a lancer avec :  python data_source.py <chemin_du_fichier>
# ==============================================================================

# ==============================================================================
# 9. INSTANTANES QUOTIDIENS ET RESOLUTION D'UNE DATE
# ==============================================================================
# Ce bloc remplace le mode "Temps reel" interactif : au lieu de recalculer
# en direct au clic de l'utilisateur, on relit un instantane deja calcule
# par generer_instantane_quotidien.py (tache planifiee quotidienne).
#
# Trois notions distinctes, a ne pas confondre :
#   - un INSTANTANE QUOTIDIEN  : classeur interne, une feuille par table du
#     contrat, sans mise en forme, sans N-1.
#   - une ARCHIVE MENSUELLE    : le classeur d'impression habituel (une
#     feuille par agence), qui porte deja N et N-1 -- format lu par
#     charger_depuis_excel(), inchange.
#   - une DATE DE REPORTING    : ce que choisit l'utilisateur. Elle designe
#     TOUJOURS un instantane quotidien ; elle ne declenche la lecture d'une
#     archive mensuelle QUE si elle tombe sur le dernier jour d'un mois deja
#     clos, pour fournir le comparatif N-1.

import calendar
import datetime as _dt

DOSSIER_INSTANTANES_DEFAUT = os.environ.get(
    "LEASECO_INSTANTANES",
    os.path.join(os.path.dirname(os.path.abspath(__file__)),
                 "..", "data", "instantanes_quotidiens"))

DOSSIER_ARCHIVES_DEFAUT = os.environ.get(
    "LEASECO_ARCHIVES",
    os.path.join(os.path.dirname(os.path.abspath(__file__)),
                 "..", "data", "archives_mensuelles"))


def chemin_instantane(date_cible, dossier_racine: str | None = None):
    """
    Chemin attendu de l'instantane d'une date, sans verifier qu'il existe.

    Doit rester IDENTIQUE a la fonction de meme nom cote
    backend/run/generer_instantane_quotidien.py -- les deux cotes du
    projet doivent s'accorder sur le meme rangement, sinon le dashboard
    cherche un fichier que le script range ailleurs.
    """
    racine = dossier_racine or DOSSIER_INSTANTANES_DEFAUT
    return os.path.join(racine, f"{date_cible.year:04d}", f"{date_cible.month:02d}",
                        f"reporting_{date_cible.isoformat()}.xlsx")


def est_fin_de_mois_clos(date_cible, aujourdhui=None) -> bool:
    """
    Vrai uniquement si 'date_cible' est le DERNIER jour calendaire de son
    mois, ET que ce mois est deja entierement passe (strictement avant le
    mois en cours).

    C'est la regle exacte demandee : le 21 aout n'a pas de N-1 (le mois
    n'est pas fini) ; le 31 juillet en a un (juillet est clos) ; le
    31 aout, meme apres le 21, n'en aura QUE le jour ou l'on sera
    effectivement en septembre ou plus tard -- avant cette date, ce
    n'est encore qu'une projection, pas un arrete.
    """
    aujourdhui = aujourdhui or _dt.date.today()
    dernier_jour_du_mois = calendar.monthrange(date_cible.year, date_cible.month)[1]
    est_dernier_jour = date_cible.day == dernier_jour_du_mois
    mois_clos = (date_cible.year, date_cible.month) < (aujourdhui.year, aujourdhui.month)
    return est_dernier_jour and mois_clos


def charger_instantane_quotidien(chemin: str) -> "ReportingData":
    """
    Lit un classeur d'instantane quotidien (produit par
    generer_instantane_quotidien.py) : une feuille par table du contrat,
    colonnes brutes.

    Beaucoup plus simple que charger_depuis_excel() : pas de coordonnees
    de cellules a interpreter, chaque feuille est deja un tableau propre
    -- pd.read_excel() suffit. Les tables absentes du classeur (une
    feuille qui n'existe pas, cote 'strict=False' du script generateur en
    cas d'echec partiel) sont remplacees par une table vide mais
    correctement typee, jamais par une exception.
    """
    import contrat as _contrat

    if not os.path.exists(chemin):
        raise FileNotFoundError(f"Instantané introuvable : {chemin}")

    classeur = pd.ExcelFile(chemin)
    tables = {}
    for nom_table in _contrat.SCHEMAS:
        if nom_table in classeur.sheet_names:
            df = pd.read_excel(classeur, sheet_name=nom_table)
            tables[nom_table] = _contrat.valider(nom_table, df, strict=False)
        else:
            tables[nom_table] = _contrat.dataframe_vide(nom_table)

    horodatage = os.path.getmtime(chemin)
    return ReportingData(**tables, meta={
        "annee_n": _dt.date.today().year,
        "annee_n1": _dt.date.today().year - 1,
        "mois_reporting": _dt.datetime.fromtimestamp(horodatage).month,
        "libelle_mois_reporting": "",
        "agences": AGENCES,
        "perimetres": [PERIMETRE_GLOBAL] + AGENCES,
        "unite": "KDA",
        "source": chemin,
    })


def resoudre_source_pour_date(date_cible,
                              dossier_instantanes: str | None = None,
                              dossier_archives: str | None = None,
                              aujourdhui=None) -> "ReportingData":
    """
    Point d'entree unique du dashboard : donne une date, renvoie le
    ReportingData a afficher.

    Logique :
      1. Charge l'instantane du jour demande (l'annee N).
      2. Si ce jour est un dernier-jour-de-mois-clos, cherche l'archive
         mensuelle correspondante et y puise le N-1 -- en ne touchant
         QUE les colonnes 'valeur_n1' / 'encours_n1' / ... des tables
         concernees, jamais les valeurs N deja chargees depuis
         l'instantane (qui restent la reference : c'est la donnee la
         plus fraiche et la plus fiable).

    Si l'instantane exact n'existe pas (tache pas encore executee ce
    jour-la), AUCUN REPLI n'est tente (CHANGE le 26/08/2026 -- avant ce
    correctif, la fonction remontait silencieusement au dernier
    instantane disponible, avec juste un badge discret pour le signaler).
    Desormais, une date sans donnee renvoie une structure vide, avec
    meta['aucune_donnee'] = True -- a app.py de l'afficher clairement et
    d'arreter le rendu, plutot que de montrer un autre jour sans que la
    personne ne s'en rende compte.
    """
    import contrat as _contrat

    dossier_instantanes = dossier_instantanes or DOSSIER_INSTANTANES_DEFAUT
    dossier_archives = dossier_archives or DOSSIER_ARCHIVES_DEFAUT
    aujourdhui = aujourdhui or _dt.date.today()

    chemin = chemin_instantane(date_cible, dossier_instantanes)

    if not os.path.exists(chemin):
        # CHANGE le 26/08/2026 : ne remonte PLUS automatiquement au dernier
        # instantane disponible avant 'date_cible'. Avant ce correctif, une
        # date sans donnee affichait silencieusement une AUTRE date (celle
        # trouvee en remontant jour par jour), avec juste un badge discret
        # pour le signaler -- facile a manquer. Desormais : une date sans
        # instantane reste VIDE, sans substitution. Voir 'aucune_donnee'
        # dans les metadonnees, utilise par app.py pour arreter le rendu
        # avec un message clair plutot que d'afficher un dashboard vide
        # section par section.
        tables_vides = {nom: _contrat.dataframe_vide(nom) for nom in _contrat.SCHEMAS}
        return ReportingData(**tables_vides, meta={
            "annee_n": date_cible.year, "annee_n1": date_cible.year - 1,
            "mois_reporting": date_cible.month, "libelle_mois_reporting": "",
            "agences": AGENCES, "perimetres": [PERIMETRE_GLOBAL] + AGENCES,
            "unite": "KDA", "source": "(aucun instantané pour cette date)",
            "date_reporting": date_cible, "date_reporting_reelle": None,
            "instantane_degrade": False, "comparaison_n1_disponible": False,
            "aucune_donnee": True,
        })

    donnees = charger_instantane_quotidien(chemin)
    donnees.meta["date_reporting"] = date_cible
    donnees.meta["date_reporting_reelle"] = date_cible
    donnees.meta["instantane_degrade"] = False
    donnees.meta["aucune_donnee"] = False
    donnees.meta["mois_reporting"] = date_cible.month
    donnees.meta["annee_n"] = date_cible.year
    donnees.meta["annee_n1"] = date_cible.year - 1
    donnees.meta["libelle_mois_reporting"] = MOIS_FR[date_cible.month - 1]

    comparaison_possible = est_fin_de_mois_clos(date_cible, aujourdhui)
    donnees.meta["comparaison_n1_disponible"] = comparaison_possible

    if comparaison_possible:
        _fusionner_n1_depuis_archive(donnees, date_cible, dossier_archives)

    return donnees


def _fusionner_n1_depuis_archive(donnees: "ReportingData", date_reelle,
                                 dossier_archives: str) -> None:
    """
    Complete les colonnes *_n1 de 'donnees' (deja chargee depuis
    l'instantane quotidien) a partir de l'archive mensuelle du meme mois,
    annee precedente.

    Ne remplace JAMAIS les valeurs N : seules les colonnes N-1 sont
    ecrasees, table par table, sur les lignes correspondant au mois de
    'date_reelle'. Si aucune archive n'est trouvee, les colonnes N-1
    restent a NaN -- pas d'exception, un comparatif absent se voit tout
    de suite sur un graphique, une exception casse toute la page.
    """
    if not os.path.isdir(dossier_archives):
        return

    # Le nom exact des archives varie (mois en toutes lettres, tirets ou
    # espaces) : on cherche un fichier dont le nom contient a la fois le
    # mois et l'annee, plutot que d'imposer un format rigide.
    nom_mois = MOIS_FR[date_reelle.month - 1]
    candidats = [f for f in os.listdir(dossier_archives)
                if nom_mois.lower() in f.lower() and str(date_reelle.year) in f
                and f.lower().endswith(".xlsx")]
    if not candidats:
        return

    chemin_archive = os.path.join(dossier_archives, sorted(candidats)[-1])
    try:
        archive = charger_depuis_excel(chemin_archive)
    except Exception:
        # Une archive illisible ne doit pas faire tomber tout le
        # dashboard : le N reste affiche, seul le comparatif manque.
        return

    correspondances = {
        "commercial": (["agence", "mois_num", "bloc", "produit"], ["valeur_n1"]),
        "stock": (["agence", "mois_num"], ["global_n1"]),
        "encours": (["agence", "mois_num"], ["encours_n1", "taux_n1"]),
        "recouvrement": (["agence", "mois_num"],
                         ["cumul_facturation", "cumul_encaissements"]),
        "qualite": (["agence", "mois_num", "produit"], ["t_1"]),
    }
    for nom_table, (cles, colonnes_n1) in correspondances.items():
        source = getattr(archive, nom_table)
        cible = getattr(donnees, nom_table)
        if source.empty or cible.empty:
            continue
        colonnes_dispo = [c for c in colonnes_n1 if c in source.columns]
        if not colonnes_dispo:
            continue
        # CORRIGE le 26/08/2026 : ce filtre ne gardait que la ligne du mois
        # de reporting dans l'archive source, AVANT la fusion -- alors que
        # 'mois_num' fait deja partie de 'cles', donc le merge() plus bas
        # sait deja aligner chaque mois avec son homologue de l'an dernier.
        # Resultat du bug : seul le mois de reporting recevait un N-1,
        # tous les mois anterieurs de la serie (janvier a mois-1) restaient
        # a NaN sur les graphiques "evolution mensuelle" -- visible sur
        # Approbations/MEF, mais touchait en realite Stock, Encours,
        # Recouvrement et Qualite de la meme facon.
        appoint = source[cles + colonnes_dispo].drop_duplicates(subset=cles)
        cible = cible.drop(columns=[c for c in colonnes_dispo if c in cible.columns])
        fusion = cible.merge(appoint, on=cles, how="left")
        setattr(donnees, nom_table, fusion)