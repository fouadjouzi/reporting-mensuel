"""
================================================================================
 reporting_logic.py  --  ASSEMBLE LA TABLE 'commercial'
================================================================================

 POURQUOI UN FICHIER SEPARE, ET NON UN AJOUT DANS approbation_logic.py OU
 mef_logic.py :
 la table 'commercial' du contrat melange trois blocs (Approbations, Mises
 en force, Taux MEF) qui vivent aujourd'hui dans DEUX fichiers differents.
 La faire vivre dans l'un des deux creerait une dependance croisee
 (approbation_logic qui importe mef_logic, ou l'inverse) qui n'a pas de
 sens metier : ce sont deux domaines independants, seul le REPORTING les
 rapproche. Ce fichier joue donc exactement le role que joue deja
 socle_etats.py pour le catalogue d'etats a la demande : une couche de
 rassemblement, sans logique metier propre.

 CE QUE CE FICHIER NE FAIT PAS :
 aucune requete SQL n'est ecrite ici. Il appelle uniquement les fonctions
 de lecture de approbation_logic.py et mef_logic.py.
================================================================================
"""

from __future__ import annotations

import numpy as np
import pandas as pd

import contrat
import approbation_logic
import mef_logic


# ---------------------------------------------------------------------------
# CORRESPONDANCES DE LIBELLES
# ---------------------------------------------------------------------------
# Les deux domaines (Approbations, MEF) nomment les produits differemment
# selon le point de la chaine SQL : parfois via Code Produit Leasing
# (colonne [Type de Leasing]), parfois via Leasing_Product_Correspondance
# (colonne libelle_Final). A CONFIRMER PAR UN SELECT DISTINCT sur chaque
# table reelle avant la premiere execution : les cles ci-dessous sont des
# hypotheses de depart, a completer au fur et a mesure des ecarts
# remontes par contrat.valider().

_CORRESPONDANCE_PRODUIT = {
    "Leasing Auto": "Leasing Auto",
    "Leasing Mobilier": "Leasing Mobilier",
    "Leasing Immobilier": "Leasing Immobilier",
    "Auto": "Leasing Auto",
    "Mobilier": "Leasing Mobilier",
    "Immobilier": "Leasing Immobilier",
    "LA": "Leasing Auto",
    "LM": "Leasing Mobilier",
    "LI": "Leasing Immobilier",
    # Libelles reels observes dans ENTREPOT.dbo.Approbation le 21/08/2026
    # (double espace et "s" a Autos -- copies tels quels, ne pas
    # "corriger" l'orthographe ici, elle doit matcher la base a la
    # lettre) :
    "Leasing  Autos": "Leasing Auto",
}


def _traduire_produit(libelle_brut: str) -> str | None:
    return _CORRESPONDANCE_PRODUIT.get(str(libelle_brut).strip())


def _grille_complete(df: pd.DataFrame, colonne_valeur: str,
                     produits: list[str]) -> pd.DataFrame:
    """
    Force la presence de toutes les combinaisons agence x produit, avec 0
    la ou aucune activite n'a ete trouvee.

    NECESSAIRE ICI, ET PAS AILLEURS DANS LE PROJET : calculer_approbation_
    par_type_leasing_agence() et calculer_taux_mef_par_type_leasing_agence()
    utilisent toutes deux un INNER JOIN entre la table de mouvements et
    _Branch_Parameters (voir les docstrings de ces fonctions cote backend).
    Consequence directe : une agence SANS AUCUNE approbation ou MEF sur le
    mois demande est absente du resultat, pas presente avec un 0. Toutes
    les autres tables du projet (stock, encours, recouvrement...)
    utilisent au contraire un LEFT JOIN depuis les agences, donc n'ont pas
    ce probleme.

    Sans cette fonction, une agence inactive un mois donne disparaitrait
    purement et simplement de la table 'commercial' pour ce mois -- ce qui
    fausserait silencieusement tout calcul de somme ou de moyenne cote
    dashboard (une agence absente n'est pas la meme chose qu'une agence a
    zero, voir BRIEF_BACKEND.md).
    """
    grille = pd.MultiIndex.from_product(
        [contrat.AGENCES, produits], names=["agence", "produit"]).to_frame(index=False)
    fusion = grille.merge(df, on=["agence", "produit"], how="left")
    # pymssql renvoie les SUM() SQL en decimal.Decimal, pas en float.
    # fillna(0.0) seul mele alors Decimal et float dans la meme colonne,
    # ce qui casse toute somme/cumul ulterieur (TypeError). Convertit
    # explicitement AVANT le fillna -- meme correctif que celui applique
    # a contentieux_logic.py le 26/08/2026, apres un plantage constate en
    # conditions reelles.
    fusion[colonne_valeur] = fusion[colonne_valeur].astype(float).fillna(0.0)
    return fusion


# ---------------------------------------------------------------------------
# BLOC APPROBATIONS
# ---------------------------------------------------------------------------

def _approbations_mois(mois: int, annee: int) -> pd.DataFrame:
    """
    Une ligne par agence et par produit, pour un mois donne.

    S'appuie sur calculer_approbation_par_type_leasing_agence(), deja
    ecrite cote backend (approbation_logic.py). Colonnes reelles :
    Branch, Type_Leasing, Type_Leasing_ID, SommeDeMontant.
    """
    df = approbation_logic.calculer_approbation_par_type_leasing_agence(mois, annee)
    if df.empty:
        base = pd.DataFrame(columns=["agence", "produit", "valeur"])
        return _grille_complete(base, "valeur", list(contrat.PRODUITS[:3]))

    df["agence"] = df["Branch"].map(contrat.normaliser_agence)
    df["produit"] = df["Type_Leasing"].map(_traduire_produit)

    non_reconnus = sorted(set(df.loc[df["produit"].isna(), "Type_Leasing"]
                              .dropna().unique()))
    if non_reconnus:
        import warnings
        warnings.warn(
            f"table_commercial (Approbations, {mois:02d}/{annee}) : "
            f"produits non reconnus {non_reconnus}. Complétez "
            f"_CORRESPONDANCE_PRODUIT dans reporting_logic.py.")

    df = df.dropna(subset=["produit"])
    df = df.groupby(["agence", "produit"], as_index=False)["SommeDeMontant"].sum()
    df = df.rename(columns={"SommeDeMontant": "valeur"})

    # Garantit les 14 agences x 3 produits, meme sans activite (voir
    # _grille_complete ci-dessus : la requete source utilise un INNER
    # JOIN qui omet les agences inactives).
    df = _grille_complete(df, "valeur", list(contrat.PRODUITS[:3]))

    glob = df.groupby("agence", as_index=False)["valeur"].sum()
    glob["produit"] = "Global"
    return pd.concat([df, glob], ignore_index=True)


# ---------------------------------------------------------------------------
# BLOC MISES EN FORCE + TAUX MEF
# ---------------------------------------------------------------------------

def _moyenne_ponderee(valeurs: pd.Series, poids: pd.Series) -> float:
    """
    Moyenne de 'valeurs' ponderee par 'poids'.

    NON UTILISEE actuellement (29/08/2026) -- _mef_mois() utilisait cette
    fonction pour le taux LeaseCo, remplacee depuis par une moyenne simple
    (voir plus bas), a la demande du metier, pour rester coherent avec
    calculer_taux_mef_par_type_leasing() (etats_mef.py). Conservee ici
    au cas ou une moyenne ponderee serait a nouveau utile ailleurs.

    Utilisee pour tous les taux consolides de ce fichier : un taux moyen
    sur plusieurs produits ou plusieurs agences doit etre pondere par le
    montant que chaque taux represente, pas moyenne simplement -- sinon
    un petit produit a taux atypique pese autant qu'un gros produit
    representatif. Meme principe que calculer_taux_productif() dans
    mef_logic.py, applique ici au niveau du reporting.

    Ecarte explicitement les lignes ou le taux est absent (NaN), qui
    correspondent aux agences sans MEF ce mois-la (voir _grille_complete
    dans _mef_mois). Sans cet ecart, un NaN multiplie par un poids nul
    resterait NaN (et non 0) et contaminerait toute la somme -- piege
    classique de pandas avec les valeurs manquantes.
    """
    valide = valeurs.notna() & poids.notna()
    v, p = valeurs[valide], poids[valide].fillna(0)
    if p.sum() == 0:
        return np.nan
    return float((v * p).sum() / p.sum())


def _mef_mois(mois: int, annee: int) -> tuple[pd.DataFrame, pd.DataFrame]:
    """
    Renvoie deux DataFrames pour un mois donne : les montants MEF et les
    taux, chacun sous la forme agence | produit | valeur, AVEC dans les
    deux cas les lignes consolidees 'LeaseCo' et le produit 'Global'.

    Quatre niveaux d'agregation a construire pour le taux, chacun pondere
    par le montant MEF qu'il represente :
        agence x produit        (le detail lu en base)
        agence x Global         (pondere sur les 3 produits de l'agence)
        LeaseCo    x produit        (pondere sur les 14 agences, a produit fixe)
        LeaseCo    x Global         (pondere sur tout : agences x produits)
    """
    df = mef_logic.calculer_taux_mef_par_type_leasing_agence(mois, annee)
    if df.empty:
        vide = pd.DataFrame(columns=["agence", "produit", "valeur"])
        return vide, vide.copy()

    df["agence"] = df["Branch"].map(contrat.normaliser_agence)
    df["produit"] = df["libelle_Final"].map(_traduire_produit)

    non_reconnus = sorted(set(df.loc[df["produit"].isna(), "libelle_Final"]
                              .dropna().unique()))
    if non_reconnus:
        import warnings
        warnings.warn(
            f"table_commercial (MEF, {mois:02d}/{annee}) : produits non "
            f"reconnus {non_reconnus}. Complétez _CORRESPONDANCE_PRODUIT.")

    df = df.dropna(subset=["produit"])
    df = df.groupby(["agence", "produit"], as_index=False).agg(
        mef=("MEF", "sum"), taux=("Taux_", "mean"))

    # Garantit les 14 agences x 3 produits pour les MONTANTS (0 si aucune
    # MEF ce mois-la) : calculer_taux_mef_par_type_leasing_agence() utilise
    # un INNER JOIN qui omet les agences inactives (voir _grille_complete).
    # Pour les TAUX en revanche, un 0 n'aurait aucun sens (ce n'est pas un
    # montant, on ne "somme" pas un taux) : une agence sans MEF garde un
    # taux absent (NaN), pas zero.
    montants = _grille_complete(df[["agence", "produit", "mef"]], "mef",
                                list(contrat.PRODUITS[:3]))
    taux_valides = df[["agence", "produit", "taux"]]
    df = montants.merge(taux_valides, on=["agence", "produit"], how="left")

    # --- Montants : simple sommation, tous niveaux ---------------------------
    mef_detail = df[["agence", "produit", "mef"]].rename(columns={"mef": "valeur"})

    mef_agence_global = df.groupby("agence", as_index=False)["mef"].sum()
    mef_agence_global["produit"] = "Global"
    mef_agence_global = mef_agence_global.rename(columns={"mef": "valeur"})

    mef_leaseco_produit = df.groupby("produit", as_index=False)["mef"].sum()
    mef_leaseco_produit["agence"] = "LeaseCo"
    mef_leaseco_produit = mef_leaseco_produit.rename(columns={"mef": "valeur"})

    mef_leaseco_global = pd.DataFrame({
        "agence": ["LeaseCo"], "produit": ["Global"], "valeur": [df["mef"].sum()]})

    mef = pd.concat([mef_detail, mef_agence_global, mef_leaseco_produit,
                     mef_leaseco_global], ignore_index=True)

    # --- Taux : moyenne ARITHMETIQUE SIMPLE au niveau agence x produit ------
    # CHANGE le 29/08/2026, DEUXIEME PASSE : passer a une moyenne simple
    # ne suffisait pas -- "la moyenne de plusieurs moyennes d'agences"
    # n'est PAS mathematiquement egale a "une moyenne unique sur tous les
    # contrats nationaux", sauf si chaque agence avait exactement le meme
    # nombre de contrats (jamais le cas). Le metier a confirme l'ecart
    # persistant meme apres le premier correctif (10,96 vs 10,95, pas un
    # arrondi). Pour le niveau LeaseCo x produit, on appelle donc DIRECTEMENT
    # calculer_taux_mef_par_type_leasing() -- la MEME requete nationale
    # que etats_mef.py -- au lieu d'essayer de la reconstituer a partir
    # des moyennes d'agences en Python. Resultat garanti identique, car
    # c'est litteralement le meme calcul SQL.
    taux_detail = df[["agence", "produit", "taux"]].rename(columns={"taux": "valeur"})

    taux_agence_global = (
        df.groupby("agence")["taux"].mean()
          .rename("valeur").reset_index())
    taux_agence_global["produit"] = "Global"

    taux_national = mef_logic.calculer_taux_mef_par_type_leasing(mois, annee)
    if taux_national.empty:
        taux_leaseco_produit = pd.DataFrame(columns=["produit", "valeur", "agence"])
    else:
        taux_national["produit"] = taux_national["libelle_Final"].map(_traduire_produit)
        taux_national = taux_national.dropna(subset=["produit"])
        taux_leaseco_produit = taux_national[["produit", "Taux_"]].rename(
            columns={"Taux_": "valeur"})
        taux_leaseco_produit["agence"] = "LeaseCo"

    taux_leaseco_global = pd.DataFrame({
        "agence": ["LeaseCo"], "produit": ["Global"],
        # CHANGE le 29/08/2026 : confirme par le metier, la cellule Excel
        # existante utilise =MOYENNE(C47;F47;I47) -- une moyenne simple
        # des 3 colonnes produit de la MEME ligne (Auto/Mobilier/
        # Immobilier), pas une moyenne sur toutes les lignes agence x
        # produit (42 valeurs) comme avant. Excel MOYENNE() ignore
        # nativement les cellules vides/NC -- .mean() de pandas fait
        # deja pareil avec des NaN (skipna=True par defaut), donc un
        # produit "NC" ce mois-la est bien exclu du calcul, pas compte
        # comme zero.
        "valeur": [taux_leaseco_produit["valeur"].mean() if not taux_leaseco_produit.empty else np.nan]})

    taux = pd.concat([taux_detail, taux_agence_global, taux_leaseco_produit,
                      taux_leaseco_global], ignore_index=True)

    return mef, taux


# ---------------------------------------------------------------------------
# ASSEMBLAGE FINAL  --  table_commercial()
# ---------------------------------------------------------------------------

def table_commercial(cnx, annee: int, mois: int) -> pd.DataFrame:
    """
    Assemble la table 'commercial' complete : Approbations, Mises en
    force et Taux MEF, par agence et par produit, de janvier au mois
    demande, pour l'annee ET l'annee precedente.

    'cnx' n'est pas utilise directement : chaque fonction sous-jacente
    ouvre sa propre connexion via get_connection() (c'est ainsi que
    approbation_logic.py et mef_logic.py sont ecrits). Le parametre est
    conserve dans la signature pour respecter la forme commune imposee
    par le contrat -- voir BRIEF_BACKEND.md, regle 2.

    Cout : pour mois=7, cela represente 7 mois x 2 annees x 2 domaines
    (Approbations, MEF) = 28 appels SQL. Assumer ce cout est le choix le
    plus simple pour une premiere version correcte ; si le temps de
    chargement devient genant, le regrouper en une requete unique groupee
    par mois sera a envisager avec le binome -- mais seulement une fois
    la version simple validee ligne a ligne face a Access.
    """
    lignes = []

    for annee_demandee, colonne in ((annee, "valeur_n"), (annee - 1, "valeur_n1")):
        for m in range(1, mois + 1):
            appro = _approbations_mois(m, annee_demandee)
            appro["bloc"] = "Approbations"

            mef, taux = _mef_mois(m, annee_demandee)
            mef["bloc"] = "Mises en force"
            taux["bloc"] = "Taux MEF"

            bloc_mois = pd.concat([appro, mef, taux], ignore_index=True)
            bloc_mois["mois_num"] = m
            bloc_mois = bloc_mois.rename(columns={"valeur": colonne})
            lignes.append(bloc_mois[["agence", "mois_num", "bloc", "produit",
                                     colonne]])

    df_n = pd.concat([l for l in lignes if "valeur_n" in l.columns],
                     ignore_index=True)
    df_n1 = pd.concat([l for l in lignes if "valeur_n1" in l.columns],
                      ignore_index=True)

    cles = ["agence", "mois_num", "bloc", "produit"]
    df = df_n.merge(df_n1, on=cles, how="outer")

    # Consolide national pour Approbations et Mises en force : somme des
    # agences. Pour Taux MEF, deja porte par la ligne 'LeaseCo' produite dans
    # _mef_mois() (pondere), on ne le retraite pas ici.
    df_sans_leaseco = df[df["agence"] != "LeaseCo"]
    montants = df_sans_leaseco[df_sans_leaseco["bloc"] != "Taux MEF"]
    consolide = (montants.groupby(["mois_num", "bloc", "produit"], as_index=False)
                        [["valeur_n", "valeur_n1"]].sum())
    consolide["agence"] = "LeaseCo"

    df_final = pd.concat([
        df[(df["agence"] == "LeaseCo")],
        consolide,
        df_sans_leaseco,
    ], ignore_index=True)
    # En cas de doublon LeaseCo (theorique, si _mef_mois en produisait deja
    # un ET qu'on le recalcule ici pour Approbations/MEF), on garde la
    # derniere version -- celle recalculee par somme, la plus fiable pour
    # les montants.
    df_final = df_final.drop_duplicates(subset=cles, keep="last")

    df_final["mois"] = df_final["mois_num"].map(lambda m: contrat.MOIS_FR[int(m) - 1])

    return contrat.valider("commercial", df_final)


# ---------------------------------------------------------------------------
# AUTO-TEST  --  python reporting_logic.py 2026 7
# ---------------------------------------------------------------------------

if __name__ == "__main__":
    import sys

    annee = int(sys.argv[1]) if len(sys.argv) > 1 else 2026
    mois = int(sys.argv[2]) if len(sys.argv) > 2 else 7

    df = table_commercial(None, annee, mois)
    print(f"{len(df)} lignes")

    ref = df[(df.agence == "LeaseCo") & (df.bloc == "Approbations")
             & (df.produit == "Global")]["valeur_n"].sum()
    som = df[(df.agence != "LeaseCo") & (df.bloc == "Approbations")
             & (df.produit == "Global")]["valeur_n"].sum()
    print(f"LeaseCo Approbations : {ref:,.0f}  |  somme agences : {som:,.0f}  "
          f"|  écart : {ref - som:,.2f}")

    inconnues = contrat.controler_agences(df)
    if inconnues:
        print("Agences non reconnues :", inconnues)