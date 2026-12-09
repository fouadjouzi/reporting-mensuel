"""
================================================================================
 archive_mensuelle.py  --  GENERE LA COPIE-ET-COMPLETE DU CLASSEUR MENSUEL
================================================================================

 CE QUE FAIT CE FICHIER, EN UNE PHRASE
 ---------------------------------------
 Le DERNIER JOUR calendaire de chaque mois, copie l'archive du mois
 precedent (data/archives_mensuelles/Reporting_Mensuel_LEASECO_<Mois>_<Annee>.
 xlsx), la renomme pour le mois qui se termine, et REMPLIT UNIQUEMENT les
 cellules brutes de ce mois -- jamais les colonnes formule (Variation,
 masse_fin...), qui se recalculent seules des que leurs cellules d'entree
 sont renseignees.

 CE QUI A ETE VERIFIE CONTRE LE VRAI CLASSEUR avant d'ecrire ce code
 ----------------------------------------------------------------------
 (voir la conversation : sonde cellule par cellule sur
  Reporting_Mensuel_LEASECO_Juillet_2026.xlsx, en chargeant SANS data_only
  pour voir les formules brutes plutot que leurs valeurs mises en cache)

   - Colonne "Variation" (D, G, J, M, entre chaque paire de colonnes
     produit) : FORMULE deja presente sur TOUTES les lignes, y compris
     les mois futurs encore vides. Jamais touchee.
   - "masse_fin" du contentieux (colonne K) : FORMULE '=H+I+J'. Jamais
     touchee -- se recalcule seule des que H (masse_debut), I (nouvelles
     entrees) et J (facturation additionnelle) sont remplies.
   - "masse_debut" (colonne H) : valeur BRUTE, pas une formule. Ecrite ici
     par REPORT du masse_fin du mois precedent (deja present dans le
     classeur copie) -- ce qui resout, sans aucun appel SQL, le "trou"
     documente de longue date sur ce bloc.
   - "cumul_facturation"/"cumul_encaissements" (colonnes E, F du bloc
     recouvrement) : valeurs BRUTES, pas des formules. Calculees ici par
     report (cumul du mois precedent + flux du mois).
   - "Stock global N" (colonne E du bloc stock) : FORMULE '=C+D'. C'etait
     le MEME PIEGE que pour "Global" commercial / cumul Budget / masse_fin
     Contentieux (formule Excel jamais evaluee par openpyxl) -- corrige le
     30/09/2026 : desormais ecrite directement comme une valeur brute
     (engages_n + non_engages_n), plus jamais laissee en formule.
   - La feuille LeaseCo n'est PAS une somme Excel des 14 agences : c'est une
     ligne independante, exactement comme reporting_logic.table_
     commercial() la produit deja cote SQL. Ecrite comme n'importe quelle
     autre feuille.
   - LLD et CMP Ressources : feuilles VOLONTAIREMENT IGNOREES par ce
     script. Elles restent alimentees par le depot metier existant
     (magasin.py). Voir la note de fin de fichier sur la limite actuelle
     de cette separation.

 CE QUE CE FICHIER NE FAIT PAS
 -------------------------------
 Le rollover d'ANNEE (generer Janvier a partir de Decembre) n'est PAS
 automatise : il demande de re-agencer TOUTES les colonnes N-1 de tout le
 classeur (l'ancien N devient le nouveau N-1, sur 12 mois, 15 feuilles), une
 transformation structurellement differente d'une simple copie-et-complete.
 Ce cas est detecte et signale explicitement (voir generer_archive_
 mensuelle), pas devine silencieusement.
================================================================================
"""

from __future__ import annotations

import calendar
import datetime
import os
import re
import shutil
import sys
from pathlib import Path

import numpy as np
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.styles.numbers import is_date_format
import pandas as pd

import contrat
import data_source as ds

# Chemin vers la racine du projet (backend/run/ -> backend/ -> racine)
# Utilise par remplir_lld_cmp() pour trouver frontend/magasin.py.
RACINE_PROJET = Path(__file__).resolve().parent.parent.parent

# ==============================================================================
# 1. COORDONNEES -- IDENTIQUES A CELLES DE data_source.py, VOLONTAIREMENT
#    DUPLIQUEES PLUTOT QU'IMPORTEES
# ==============================================================================
# data_source.py garde ses constantes BLOCS_COMMERCIAL / COLONNES_PRODUIT en
# variables de MODULE, pas exportees pour un usage externe -- les reprendre
# ici EN DUR, avec la meme valeur, documente EXPLICITEMENT le couplage entre
# lecture et ecriture plutot que de le laisser implicite. Si un jour la mise
# en page du classeur change, les DEUX fichiers doivent changer ensemble ;
# etre visible dans les deux plutot que cache dans un import fait remarquer
# l'oubli plus facilement en revue de code.

BLOCS_COMMERCIAL = {
    # CORRIGE (29/09/2026) : "ligne_cumul" (realise cumule, lu par l'onglet
    # Budget & Ecarts) et "ligne_budget" (cible proratee) manquaient ici --
    # le code plus bas qui les utilise (pos.get(...)) ne levait pas
    # d'erreur en leur absence, il ecrivait juste silencieusement RIEN.
    "Approbations":   {"ligne_debut": 10, "ligne_cumul": 22, "ligne_budget": 23},
    "Mises en force": {"ligne_debut": 28, "ligne_cumul": 40, "ligne_budget": 41},
    "Taux MEF":       {"ligne_debut": 46, "ligne_cumul": None, "ligne_budget": None},
}
COLONNES_PRODUIT = {
    "Leasing Auto":       (2, 3),    # B, C
    "Leasing Mobilier":   (5, 6),    # E, F
    "Leasing Immobilier": (8, 9),    # H, I
    "Global":             (11, 12),  # K, L
}
LIGNE_STOCK_ENCOURS_DEBUT = 64
LIGNE_RECOUV_CTX_DEBUT = 105
LIGNE_QUALITE = {
    "Tous Produits":      8,
    "Leasing Auto":       24,
    "Leasing Mobilier":   40,
    "Leasing Immobilier": 62,
}

FEUILLES_PERIMETRE = ["LeaseCo"] + contrat.AGENCES
# CORRIGE le 26/08/2026 : ce chemin ne remontait qu'UN SEUL niveau
# (backend/run/.. = backend/), alors qu'il en faut DEUX pour atteindre la
# racine du projet depuis backend/run/ -- resultat, le defaut pointait
# vers backend/data/archives_mensuelles (inexistant) au lieu de
# data/archives_mensuelles. Jamais declenche jusqu'ici : chaque appel
# dans le projet passait jusqu'a present un dossier explicite.
DOSSIER_ARCHIVES_DEFAUT = os.environ.get(
    "LEASECO_ARCHIVES",
    os.path.join(os.path.dirname(os.path.abspath(__file__)),
                 "..", "..", "data", "archives_mensuelles"))


# ==============================================================================
# 2. TROUVER LE FICHIER D'UN MOIS DONNE
# ==============================================================================

def chemin_archive_mois(annee: int, mois: int,
                        dossier: str | None = None) -> Path | None:
    """
    Cherche le fichier archive d'un mois/annee donnes, sans imposer un nom
    de fichier rigide (accepte tirets, espaces...). Renvoie None si
    introuvable -- jamais d'exception, un fichier manquant est une
    situation normale (mois pas encore cloture, ou premiere annee du
    projet).
    """
    dossier = dossier or DOSSIER_ARCHIVES_DEFAUT
    if not os.path.isdir(dossier):
        return None
    nom_mois = contrat.MOIS_FR[mois - 1].lower()
    candidats = [f for f in os.listdir(dossier)
                if nom_mois in f.lower() and str(annee) in f
                and f.lower().endswith(".xlsx")
                and not f.startswith("~$")]  # fichier verrou Office, jamais une vraie archive
    if not candidats:
        return None
    return Path(dossier) / sorted(candidats)[-1]


def archive_la_plus_recente(dossier: str | None = None) -> tuple[int, int, Path] | None:
    """
    Trouve, parmi toutes les archives presentes dans le dossier, celle du
    mois le plus RECENT -- en se basant sur le mois et l'annee reconnus
    dans chaque nom de fichier (meme reconnaissance que chemin_archive_
    mois : accepte tirets, espaces, n'importe quel prefixe).

    Utile pour un bouton "telecharger le dernier reporting" cote dashboard :
    peu importe la date choisie dans la barre laterale, on veut toujours
    l'archive la plus a jour disponible sur le disque.

    Renvoie (annee, mois, chemin) du fichier le plus recent, ou None si le
    dossier est vide ou introuvable.
    """
    dossier = dossier or DOSSIER_ARCHIVES_DEFAUT
    if not os.path.isdir(dossier):
        return None

    meilleure = None  # (annee, mois, chemin)
    for nom_fichier in os.listdir(dossier):
        if not nom_fichier.lower().endswith(".xlsx"):
            continue
        if nom_fichier.startswith("~$"):
            continue  # fichier verrou Office (Excel/LibreOffice), jamais une vraie archive
        nom_bas = nom_fichier.lower()
        for indice, nom_mois in enumerate(contrat.MOIS_FR, start=1):
            if nom_mois.lower() not in nom_bas:
                continue
            match_annee = re.search(r"(20\d{2})", nom_fichier)
            if not match_annee:
                continue
            annee = int(match_annee.group(1))
            if meilleure is None or (annee, indice) > (meilleure[0], meilleure[1]):
                meilleure = (annee, indice, Path(dossier) / nom_fichier)
            break  # un seul nom de mois peut correspondre par fichier

    return meilleure


def _mois_precedent(annee: int, mois: int) -> tuple[int, int]:
    """Renvoie (annee, mois) du mois precedent, avec bascule d'annee."""
    return (annee - 1, 12) if mois == 1 else (annee, mois - 1)


# ==============================================================================
# 3. LECTURE DES DONNEES SOURCES (le mois qui se termine, en direct)
# ==============================================================================

def _construire_donnees_du_mois(annee: int, mois: int, strict: bool = False):
    """
    Recalcule, EN DIRECT sur la base de production, les SEPT tables SQL du
    mois qui se termine -- exactement la meme mecanique que l'instantane
    quotidien (source_sql.py), reutilisee ici plutot que dupliquee.

    'qualite' AJOUTEE ICI (elle etait absente jusqu'au 25/08/2026) : la
    feuille "Qualite d'acceptation" avait ses constantes de position
    (LIGNE_QUALITE, plus bas) deja ecrites, mais rien ne les utilisait --
    cette table n'etait tout simplement jamais lue. Contrairement a LLD et
    CMP Ressources (exclues VOLONTAIREMENT, voir la note de fin de
    fichier), cette absence n'etait documentee nulle part : un vrai oubli,
    pas un choix.

    RESILIENCE PAR TABLE ajoutee le 26/08/2026 : avant ce correctif, une
    exception sur UNE SEULE table (par exemple 'qualite', dont la requete
    a fenetre glissante est plus fragile que les autres) faisait echouer
    TOUTE la generation de l'archive mensuelle -- y compris les 6 autres
    tables parfaitement valides. Meme principe de resilience que
    generer_instantane_quotidien.py, jusqu'ici absent de ce script-ci.

    Renvoie (tables, erreurs) : 'erreurs' est un dict {nom_table: message}
    pour les tables qui ont echoue (vide si tout a reussi). Une table en
    echec est remplacee par une table vide, jamais par une exception qui
    remonte -- c'est a l'appelant de decider quoi faire d'echecs partiels.
    """
    import source_sql
    tables = {}
    erreurs = {}
    connexion = source_sql._ouvrir_connexion()
    try:
        for nom_table in ("commercial", "stock", "encours", "portefeuille",
                          "recouvrement", "contentieux", "qualite"):
            try:
                df = source_sql.charger_table(nom_table, connexion, annee, mois,
                                              strict=strict)
                tables[nom_table] = df if df is not None else contrat.dataframe_vide(nom_table)
            except Exception as erreur:
                tables[nom_table] = contrat.dataframe_vide(nom_table)
                erreurs[nom_table] = str(erreur)
    finally:
        connexion.close()
    return tables, erreurs


# ==============================================================================
# 4. LECTURE DU N-1 DEPUIS L'ARCHIVE DE L'AN DERNIER
# ==============================================================================

def _lire_n_de_larchive(chemin: Path, nom_feuille: str, ligne: int,
                        colonne: int, permettre_nc: bool = False):
    """
    Lit la valeur N (pas N-1 !) d'une cellule dans l'archive de l'annee
    precedente : c'est CE nombre qui devient le N-1 du nouveau classeur.

    data_only=True : on veut la valeur CALCULEE, pas une formule -- que la
    cellule source soit elle-meme une formule ou une valeur brute ne nous
    concerne pas ici, on ne fait que la RECOPIER telle quelle.

    permettre_nc : si vrai, une cellule source contenant le texte "NC" est
    RENVOYEE TELLE QUELLE (la chaine "NC"), pas convertie en np.nan --
    demande du metier (29/08/2026) : un N-1 marque NC l'annee derniere
    doit rester visible comme tel cette annee, pas silencieusement
    disparaitre dans une case vide. Desactive par defaut : les autres
    appelants (Stock, Encours, Recouvrement...) sont des domaines
    purement numeriques ou "NC" ne devrait jamais apparaitre -- ce
    parametre evite de changer leur comportement sans y avoir reflechi.
    """
    if chemin is None or not chemin.exists():
        return np.nan
    classeur = openpyxl.load_workbook(chemin, data_only=True, read_only=True)
    try:
        if nom_feuille not in classeur.sheetnames:
            return np.nan
        v = classeur[nom_feuille].cell(ligne, colonne).value
        if isinstance(v, (int, float)):
            return float(v)
        if permettre_nc and v == "NC":
            return "NC"
        return np.nan
    finally:
        classeur.close()


# ==============================================================================
# 5. ECRITURE D'UNE FEUILLE (une agence, ou LeaseCo)
# ==============================================================================

def _somme_des_mois(feuille, ligne_debut: int, mois: int, colonne: int):
    """
    AJOUTE (21/10/2026) : somme des cases NUMERIQUES d'une colonne, de
    janvier (ligne_debut) jusqu'au mois du reporting inclus. Les cases
    vides ou "NC" sont ignorees, comme le fait =SUM() dans Excel.
    Renvoie None si aucune case n'est numerique (on ne touche alors pas
    au cumul existant).
    """
    valeurs = [feuille.cell(ligne_debut + i, colonne).value for i in range(mois)]
    nombres = [float(v) for v in valeurs
               if isinstance(v, (int, float)) and not isinstance(v, bool)
               and not np.isnan(float(v))]
    return float(sum(nombres)) if nombres else None


def _forcer_ligne_en_noir(feuille, ligne: int, colonne_min: int, colonne_max: int) -> None:
    """
    Force la couleur de police en noir sur une ligne (colonnes colonne_min
    a colonne_max incluses), en gardant les autres attributs (gras,
    taille, police) tels quels -- on ne fait QUE changer la couleur.

    Pourquoi : le modele copie d'un mois sur l'autre porte par endroits
    une couleur de police heritee invisible (blanc sur blanc, ou tres
    clair) sur certaines cellules -- meme probleme de fond que le
    remplissage bleu de juin deja corrige : un artefact qui se propage
    de copie en copie sans que notre code n'y touche jamais. Applique a
    la ligne du MOIS QU'ON VIENT D'ECRIRE (pas retroactivement sur les
    mois passes, qui ne sont de toute facon jamais retouches -- voir la
    note dans generer_archive_mensuelle() sur la propagation d'une
    archive a l'autre).
    """
    for col in range(colonne_min, colonne_max + 1):
        cellule = feuille.cell(ligne, col)
        police_actuelle = cellule.font
        cellule.font = Font(
            name=police_actuelle.name, size=police_actuelle.size,
            bold=police_actuelle.bold, italic=police_actuelle.italic,
            color="FF000000")


def _lire_budgets_annuels(feuille_budget_annuel) -> dict:
    """
    Relit la feuille "Budget annuel" et renvoie
    {(agence, bloc, produit): budget_annuel}.

    Reutilise EXACTEMENT la meme lecture que data_source._extraire_
    budget_annuel() (forward-fill du nom d'agence en colonne C, libelle
    en colonne D, valeur en colonne E) -- pour que "quelles lignes
    appartiennent a quelle agence" ne soit jamais defini deux fois de
    facon divergente entre lecture et ecriture.

    AJOUTE (29/09/2026) suite a un constat direct sur le fichier reel :
    le bloc "Global LeaseCo" (lignes 94-99) avait ses libelles mais AUCUNE
    valeur en colonne E -- jamais rempli, contrairement aux 14 agences.
    Voir backfill_budget_global_leaseco.py pour le rattrapage ponctuel qui
    comble ce vide une bonne fois (le budget annuel ne varie pas d'un
    mois sur l'autre, pas besoin de le refaire a chaque generation).
    """
    resultat = {}
    agence_courante = None
    for r in range(5, 105):
        nom = feuille_budget_annuel.cell(r, 3).value
        if isinstance(nom, str) and nom.strip():
            brut = nom.strip()
            agence_courante = ("LeaseCo" if "global" in brut.lower() else ds._cle_agence(brut))
        libelle = feuille_budget_annuel.cell(r, 4).value
        if not isinstance(libelle, str) or not libelle.strip():
            continue
        cle = libelle.strip()
        if cle not in ds.MAP_BUDGET or agence_courante is None:
            continue
        bloc, produit = ds.MAP_BUDGET[cle]
        valeur = feuille_budget_annuel.cell(r, 5).value
        if isinstance(valeur, (int, float)):
            resultat[(agence_courante, bloc, produit)] = float(valeur)

    # AJOUTE (30/09/2026) : filet de securite -- si le bloc "Global LeaseCo" de
    # la feuille Budget annuel est vide (cas constate en 2026), on prend la
    # somme des 14 agences, poste par poste (meme regle que
    # backfill_budget_global_leaseco.py).
    for (ag, bloc, produit) in {(a, b, p) for (a, b, p) in resultat if a != "LeaseCo"}:
        if ("LeaseCo", bloc, produit) in resultat:
            continue
        resultat[("LeaseCo", bloc, produit)] = sum(
            v for (a, b, p), v in resultat.items()
            if a != "LeaseCo" and b == bloc and p == produit)
    return resultat


def _ecrire_feuille(feuille, agence: str, mois: int, donnees: dict,
                    chemin_archive_n1: Path | None,
                    budgets_annuels: dict | None = None) -> None:
    """
    Ecrit, pour UNE feuille (une agence ou LeaseCo), toutes les cellules
    brutes du mois qui se termine.

    Recouvrement (cumuls) et Contentieux (masse_debut/masse_fin) ne
    reportent plus de valeur lue dans le classeur du mois precedent
    (ancien mecanisme valeurs_precedentes / _lire_valeurs_mois_precedent,
    supprime le 26/08/2026) : table_recouvrement() et table_contentieux()
    calculent maintenant ces valeurs directement, par cumul SQL mois par
    mois depuis le debut de l'annee (voir les docstrings de ces deux
    fonctions dans recouvrement_logic.py et contentieux_logic.py). Plus
    fiable : ne depend plus de la fidelite d'une archive precedente
    potentiellement issue d'Access.
    """
    # --- Nettoyage des remplissages herites du modele copie --------------
    # CORRIGE le 29/08/2026 : le modele (recopie chaque mois via
    # shutil.copy2 depuis l'archive precedente) porte un remplissage bleu
    # clair (FFD1F3FF) sur la ligne de juin, dans TOUS les blocs -- un
    # artefact de sa toute premiere creation, jamais notre code qui
    # l'aurait ajoute (aucun PatternFill n'existait avant dans ce
    # fichier). Comme il se propage de copie en copie, il ne peut pas se
    # corriger tout seul : on l'efface explicitement, sur TOUTES les
    # lignes de donnees (pas seulement juin, au cas ou un autre mois
    # porterait un artefact similaire un jour), avant d'ecrire quoi que
    # ce soit.
    _AUCUN_REMPLISSAGE = PatternFill(fill_type=None)
    for _ligne_depart in (BLOCS_COMMERCIAL["Approbations"]["ligne_debut"],
                          BLOCS_COMMERCIAL["Mises en force"]["ligne_debut"],
                          BLOCS_COMMERCIAL["Taux MEF"]["ligne_debut"],
                          LIGNE_STOCK_ENCOURS_DEBUT):
        for _decalage_mois in range(12):
            for _col in range(2, 14):  # B a M : couvre tous les produits + N-1/N
                feuille.cell(_ligne_depart + _decalage_mois, _col).fill = _AUCUN_REMPLISSAGE

    # --- Bloc commercial : Approbations, Mises en force, Taux MEF --------
    # "Taux MEF" est un bloc REEL produit par table_commercial() (fonction
    # _mef_mois() dans reporting_logic.py) : une MOYENNE ARITHMETIQUE
    # SIMPLE du taux d'indexation propre a chaque contrat, PAS un ratio
    # de montants (Mises en force / Approbations) -- deux tentatives
    # anterieures corrigees le 29/08/2026 : la premiere pensait ce bloc
    # inexistant (faux), la deuxieme utilisait encore une moyenne
    # PONDEREE par le montant MEF (incoherente avec calculer_taux_mef_
    # par_type_leasing(), utilisee par etats_mef.py, qui a toujours fait
    # une moyenne simple -- "le choix fait dans Access"). Desormais les
    # deux utilisent la meme methode.
    com = donnees["commercial"]
    com_agence = com[com["agence"] == agence] if not com.empty else com
    for bloc, pos in BLOCS_COMMERCIAL.items():
        ligne = pos["ligne_debut"] + (mois - 1)
        # AJOUTE (29/09/2026) : on retient au passage les valeurs des 3
        # "vrais" produits (Auto, Mobilier, Immobilier), pour pouvoir
        # calculer "Global" nous-memes juste apres -- voir l'explication
        # complete plus bas, avant l'ecriture de "Global".
        valeurs_produits_n: dict[str, float] = {}
        valeurs_produits_n1: dict[str, float] = {}

        for produit, (col_n1, col_n) in COLONNES_PRODUIT.items():
            if produit == "Global":
                # CORRIGE (29/09/2026) : "Global" (colonnes K/L) est une
                # FORMULE Excel dans le modele (=B+E+H, =C+F+I) -- openpyxl
                # ne l'evalue JAMAIS. Avant ce correctif, on ecrivait "Global"
                # comme les 3 autres produits, c'est-a-dire SEULEMENT si le
                # SQL du mois renvoyait explicitement une ligne "Global" (ce
                # qui n'arrivait pas tous les mois), ou si l'annee derniere
                # avait deja une valeur figee a copier. Resultat constate :
                # Janvier a Juin avaient la formule jamais recalculee, donc
                # une cellule lue comme VIDE par le dashboard (qui lit les
                # valeurs calculees, pas les formules) -- alors que Juillet
                # et Aout, eux, avaient eu la chance d'une ligne SQL ou d'une
                # valeur archivee. Un hasard de la donnee source, pas une
                # regle fiable.
                #
                # Desormais on calcule "Global" nous-memes, a partir des 3
                # produits qu'on vient d'ecrire juste au-dessus dans cette
                # meme boucle -- toujours des valeurs reelles, jamais une
                # formule, donc jamais vide au prochain rechargement.
                # "Taux MEF" est un TAUX (pourcentage) : la moyenne des 3
                # produits a un sens, pas leur somme. "Approbations" et
                # "Mises en force" sont des MONTANTS : leur somme a un sens,
                # pas leur moyenne.
                agreger = np.nanmean if bloc == "Taux MEF" else np.nansum
                vals_n = [v for v in valeurs_produits_n.values() if not np.isnan(v)]
                vals_n1 = [v for v in valeurs_produits_n1.values() if not np.isnan(v)]
                v_n = float(agreger(vals_n)) if vals_n else np.nan
                v_n1 = float(agreger(vals_n1)) if vals_n1 else np.nan
                if not np.isnan(v_n):
                    feuille.cell(ligne, col_n).value = v_n
                if not np.isnan(v_n1):
                    feuille.cell(ligne, col_n1).value = v_n1
                continue

            sel = com_agence[(com_agence["bloc"] == bloc)
                             & (com_agence["produit"] == produit)
                             & (com_agence["mois_num"] == mois)] \
                  if not com_agence.empty else com_agence
            v_n = float(sel["valeur_n"].iloc[0]) if not sel.empty else np.nan
            if not np.isnan(v_n):
                feuille.cell(ligne, col_n).value = v_n
            elif bloc == "Taux MEF" and not sel.empty:
                # La ligne existe (l'agence/produit a ete vue ce mois-la)
                # mais le taux est NaN -- typiquement une agence/produit
                # sans aucune MEF ce mois-la, taux non definissable.
                # NC plutot qu'une cellule vide (demande explicite du
                # metier, deja la convention du modele d'origine).
                feuille.cell(ligne, col_n).value = "NC"

            # CHANGE le 29/08/2026 : pour Taux MEF specifiquement, un N-1
            # marque "NC" l'an dernier doit rester "NC" cette annee aussi
            # -- demande explicite du metier ("il les copie tel quel meme
            # si NC"), pas de recalcul, pas de case vide silencieuse.
            v_n1 = _lire_n_de_larchive(chemin_archive_n1, agence, ligne,
                                       col_n, permettre_nc=(bloc == "Taux MEF"))
            if isinstance(v_n1, str) and v_n1 == "NC":
                feuille.cell(ligne, col_n1).value = "NC"
            elif isinstance(v_n1, (int, float)) and not np.isnan(v_n1):
                feuille.cell(ligne, col_n1).value = v_n1

            # Memorise pour le calcul de "Global" ci-dessus (uniquement
            # utile pour Approbations/Mises en force -- Taux MEF ne passe
            # jamais par la branche "Global" en fonction de agreger, mais
            # on collecte de la meme facon pour rester simple).
            valeurs_produits_n[produit] = v_n
            valeurs_produits_n1[produit] = (
                v_n1 if isinstance(v_n1, (int, float)) and not np.isnan(v_n1)
                else np.nan)

        # Police forcee en noir sur la ligne du mois qu'on vient d'ecrire
        # (colonnes B a M : couvre les 4 produits, N-1 et N).
        _forcer_ligne_en_noir(feuille, ligne, 2, 13)

        # AJOUTE (29/09/2026) : la ligne "cumul" de ce bloc (ligne 22 pour
        # Approbations, 40 pour Mises en force -- utilisee par l'onglet
        # Budget & Ecarts) est, dans le modele Excel, une pure FORMULE
        # (=SUM(B10:B21) etc.) -- jamais evaluee par openpyxl, donc jamais
        # visible cote dashboard tant que le fichier n'a pas ete recalcule
        # par un vrai Excel/LibreOffice. Meme cause, meme remede que pour
        # "Global" plus haut : on l'ecrit nous-memes, en sommant les mois
        # 1 a "mois" deja presents sur la feuille (colonnes B/C, E/F, H/I
        # des 3 vrais produits -- deja ecrites juste au-dessus dans la
        # boucle mensuelle). "Taux MEF" est exclu : un TAUX ne se cumule
        # pas par somme, et son cumul n'est de toute facon pas lu par
        # l'onglet Budget (_extraire_budget() ne lit que Approbations et
        # Mises en force).
        if bloc in ("Approbations", "Mises en force") and pos.get("ligne_cumul"):
            ligne_cumul = pos["ligne_cumul"]
            # CORRIGE (21/10/2026) : le cumul est la SOMME DES MOIS AFFICHES
            # sur la feuille (lignes janvier a "mois"), exactement comme la
            # formule d'origine du modele (=SUM(B10:B21)).
            # Avant, il etait recalcule depuis le SQL du jour (valeur_n1),
            # alors que les mois N-1 affiches, eux, sont recopies de
            # l'archive de l'an dernier : deux sources differentes, donc un
            # cumul N-1 qui ne tombait pas juste des que la base avait bouge
            # depuis 2025 (constate par le metier sur Immobilier et Global).
            for produit, (col_n1, col_n) in COLONNES_PRODUIT.items():
                if produit == "Global":
                    continue  # ecrit apres, comme somme des 3 vrais produits
                for col in (col_n1, col_n):
                    total = _somme_des_mois(feuille, pos["ligne_debut"], mois, col)
                    if total is not None:
                        feuille.cell(ligne_cumul, col).value = total

            # Global cumule = somme des 3 cumuls des vrais produits, qu'on
            # vient d'ecrire juste au-dessus (colonnes C/F/I pour N,
            # B/E/H pour N-1).
            col_n1_g, col_n_g = COLONNES_PRODUIT["Global"]
            vals_n = [v for v in (feuille.cell(ligne_cumul, c).value for c in (3, 6, 9))
                     if isinstance(v, (int, float))]
            vals_n1 = [v for v in (feuille.cell(ligne_cumul, c).value for c in (2, 5, 8))
                      if isinstance(v, (int, float))]
            if vals_n:
                feuille.cell(ligne_cumul, col_n_g).value = float(np.nansum(vals_n))
            if vals_n1:
                feuille.cell(ligne_cumul, col_n1_g).value = float(np.nansum(vals_n1))

            # AJOUTE (29/09/2026) : la ligne "budget" (23 pour Approbations,
            # 41 pour Mises en force) est, dans le modele Excel, une formule
            # cross-feuille ('Budget annuel'!E../12*'Budget annuel'!E2) --
            # jamais evaluee par openpyxl, meme cause que tout le reste de
            # ce soir. On la calcule nous-memes : budget annuel / 12 *
            # mois_reporting (prorata), a partir de 'budgets_annuels' (lu
            # une seule fois par generer_archive_mensuelle() et transmis
            # ici). "Global" = somme des 3 vrais produits, comme ailleurs.
            if pos.get("ligne_budget") and budgets_annuels:
                ligne_budget = pos["ligne_budget"]
                vals_budget_produits = []
                for produit, (_, col_n) in COLONNES_PRODUIT.items():
                    if produit == "Global":
                        continue
                    annuel = budgets_annuels.get((agence, bloc, produit))
                    if annuel is None:
                        continue
                    valeur = float(annuel) / 12 * mois
                    feuille.cell(ligne_budget, col_n).value = valeur
                    vals_budget_produits.append(valeur)
                if vals_budget_produits:
                    _, col_n_g_budget = COLONNES_PRODUIT["Global"]
                    feuille.cell(ligne_budget, col_n_g_budget).value = float(
                        np.nansum(vals_budget_produits))

    # --- Bloc stock (B=global N-1 | C=engages N | D=non engages N) -------
    # CORRIGE (30/09/2026) : E (global N) etait une FORMULE '=C+D', jamais
    # evaluee par openpyxl -- meme piege que Global commercial / cumul
    # Budget / masse_fin Contentieux. Desormais ecrite en dur ci-dessous.
    stock = donnees["stock"]
    s = stock[stock["agence"] == agence] if not stock.empty else stock
    # Securite (30/09/2026) : si la table contient plusieurs mois, on ne
    # garde que le mois genere (sinon .iloc[0] prendrait Janvier).
    if "mois_num" in s.columns and (s["mois_num"] == mois).any():
        s = s[s["mois_num"] == mois]
    if not s.empty:
        ligne = LIGNE_STOCK_ENCOURS_DEBUT + (mois - 1)
        v_engages = float(s["engages_n"].iloc[0])
        v_non_engages = float(s["non_engages_n"].iloc[0])
        feuille.cell(ligne, 3).value = v_engages
        feuille.cell(ligne, 4).value = v_non_engages
        feuille.cell(ligne, 5).value = v_engages + v_non_engages  # E = C+D, ecrit en dur
        v_n1 = _lire_n_de_larchive(chemin_archive_n1, agence, ligne, 5)  # E = global N (source)
        if not np.isnan(v_n1):
            feuille.cell(ligne, 2).value = v_n1

    # --- Bloc encours (I=encours N-1 | J=encours N | L=taux N-1 | M=taux N)
    encours = donnees["encours"]
    e = encours[encours["agence"] == agence] if not encours.empty else encours
    # Securite (30/09/2026) : si la table contient plusieurs mois, on ne
    # garde que le mois genere (sinon .iloc[0] prendrait Janvier).
    if "mois_num" in e.columns and (e["mois_num"] == mois).any():
        e = e[e["mois_num"] == mois]
    if not e.empty:
        ligne = LIGNE_STOCK_ENCOURS_DEBUT + (mois - 1)
        feuille.cell(ligne, 10).value = float(e["encours_n"].iloc[0])
        feuille.cell(ligne, 13).value = float(e["taux_n"].iloc[0])
        v_enc_n1 = _lire_n_de_larchive(chemin_archive_n1, agence, ligne, 10)
        v_taux_n1 = _lire_n_de_larchive(chemin_archive_n1, agence, ligne, 13)
        if not np.isnan(v_enc_n1):
            feuille.cell(ligne, 9).value = v_enc_n1
        if not np.isnan(v_taux_n1):
            feuille.cell(ligne, 12).value = v_taux_n1

    if not s.empty or not e.empty:
        _forcer_ligne_en_noir(feuille, LIGNE_STOCK_ENCOURS_DEBUT + (mois - 1), 2, 13)

    # --- Structure du portefeuille : PHOTO, remplacee, pas cumulee -------
    portefeuille = donnees["portefeuille"]
    p = (portefeuille[portefeuille["agence"] == agence]
         if not portefeuille.empty else portefeuille)
    if not p.empty:
        ligne_depart = _trouver_ligne_categorie(feuille)
        if ligne_depart is not None:
            for decalage, (categorie, _ordre, _sain) in enumerate(ds.CATEGORIES_RISQUE):
                sel = p[p["categorie"] == categorie]
                if sel.empty:
                    continue
                r = ligne_depart + decalage
                feuille.cell(r, 3).value = float(sel["nb_clients"].iloc[0])
                feuille.cell(r, 4).value = float(sel["impayes"].iloc[0])
                feuille.cell(r, 5).value = float(sel["encours"].iloc[0])
                feuille.cell(r, 6).value = float(sel["risque_total"].iloc[0])

    # --- Recouvrement amiable (B=facturation | C=encaissements) ----------
    # E/F (cumuls) VIENNENT MAINTENANT DIRECTEMENT de table_recouvrement()
    # (recouvrement_logic.py), qui les calcule par cumsum() SQL mois par
    # mois depuis janvier -- CHANGE le 26/08/2026. Auparavant, ces cumuls
    # etaient reportes depuis le classeur du mois precedent (mecanisme
    # valeurs_precedentes, supprime) : fragile, et source d'un ecart
    # constate face au fichier Access (le cumul de juin d'Access ne
    # correspondait pas exactement a celui recalcule). Desormais, le
    # cumul est recalcule en direct depuis la base a chaque generation,
    # independamment de ce qui existe dans une archive precedente.
    recouv = donnees["recouvrement"]
    r_ = recouv[(recouv["agence"] == agence) & (recouv["mois_num"] == mois)] \
        if not recouv.empty else recouv
    if not r_.empty:
        ligne = LIGNE_RECOUV_CTX_DEBUT + (mois - 1)
        feuille.cell(ligne, 2).value = float(r_["facturation"].iloc[0])
        feuille.cell(ligne, 3).value = float(r_["encaissements"].iloc[0])
        if "cumul_facturation" in r_.columns:
            v = r_["cumul_facturation"].iloc[0]
            if not np.isnan(v):
                feuille.cell(ligne, 5).value = float(v)
        if "cumul_encaissements" in r_.columns:
            v = r_["cumul_encaissements"].iloc[0]
            if not np.isnan(v):
                feuille.cell(ligne, 6).value = float(v)

    # --- Recouvrement contentieux (H=masse_debut | I | J | K=masse_fin) --
    # masse_debut ET masse_fin VIENNENT MAINTENANT DIRECTEMENT de
    # table_contentieux() (contentieux_logic.py) -- CHANGE le 26/08/2026.
    # Cette table calcule desormais ces deux valeurs par cumul depuis un
    # ANCRAGE reel (calculer_masse_a_recouvrer_par_agence(), mis en cache
    # par backend/run/calculer_ancrage_contentieux.py -- voir ce script
    # pour la marche a suivre si l'ancrage n'a pas encore ete calcule).
    #
    # TRANCHE AVEC LE METIER (29/09/2026) : la cellule K ("masse fin") suit
    # la formule D'ORIGINE du template Excel -- masse_debut + nouvelles_
    # entrees + facturation_add, SANS soustraire les encaissements (L).
    # contentieux_logic.table_contentieux() calcule de son cote une
    # "masse_fin" DIFFERENTE (avec soustraction des encaissements) --
    # utile ailleurs eventuellement, mais ce n'est PLUS ce qu'on ecrit
    # dans la colonne K. On calcule K nous-memes en Python (H+I+J), plutot
    # que de compter sur la formule Excel : meme cause que "Global" et le
    # cumul du Budget plus haut dans ce fichier -- openpyxl n'evalue
    # jamais une formule, donc une cellule qui ne serait QUE une formule
    # resterait vide pour le dashboard tant que personne n'a ouvert le
    # fichier dans un vrai Excel/LibreOffice. Ecrire K nous-memes elimine
    # cette dependance definitivement.
    ctx = donnees["contentieux"]
    c_ = ctx[(ctx["agence"] == agence) & (ctx["mois_num"] == mois)] \
        if not ctx.empty else ctx
    if not c_.empty:
        ligne = LIGNE_RECOUV_CTX_DEBUT + (mois - 1)
        masse_debut = c_["masse_debut"].iloc[0]
        nouvelles_entrees = c_["nouvelles_entrees"].iloc[0]
        facturation_add = c_["facturation_add"].iloc[0]
        if not np.isnan(masse_debut):
            feuille.cell(ligne, 8).value = float(masse_debut)
        feuille.cell(ligne, 9).value = float(nouvelles_entrees)
        feuille.cell(ligne, 10).value = float(facturation_add)
        feuille.cell(ligne, 12).value = float(c_["encaissements"].iloc[0])
        # CORRIGE (30/09/2026) : masse fin ecrite SEULEMENT si la masse de
        # debut est connue. Sans elle (base Gestion N-1 non restauree ce
        # mois-la), on aurait ecrit "entrees + facturation" seules -- un
        # chiffre faux et minuscule, qui aurait fait exploser le taux de
        # recouvrement. Mieux vaut une case vide, signalee par le controle
        # de fin de generation (controler_archive).
        if not np.isnan(masse_debut):
            feuille.cell(ligne, 11).value = float(
                masse_debut + np.nan_to_num(nouvelles_entrees)
                + np.nan_to_num(facturation_add))

    if not r_.empty or not c_.empty:
        _forcer_ligne_en_noir(feuille, LIGNE_RECOUV_CTX_DEBUT + (mois - 1), 2, 12)


def _ecrire_qualite(feuille, mois: int, df, chemin_archive_n1: Path | None) -> None:
    """
    Ecrit la feuille "Qualite d'acceptation" -- feuille UNIQUE (pas une
    par agence, contrairement au reste), avec 15 entites en colonnes
    (LeaseCo + 14 agences), chacune sur 2 colonnes (T | T-1), et un bloc de
    lignes par produit (voir LIGNE_QUALITE plus haut).

    Disposition VERIFIEE CONTRE LA LECTURE existante (_extraire_qualite
    dans frontend/data_source.py, meme mise en page) :
        colonnes : B/C = LeaseCo, D/E = ALGER, F/G = SETIF, ...
        (meme ordre que contrat.AGENCES, LeaseCo en premier)

    'df' est le DataFrame renvoye par qualite_acceptation_logic.
    table_qualite() : colonnes agence / produit / t / t_1 / mois_num.
    Contrairement au bloc commercial (voir le bug corrige plus haut dans
    ce fichier), on filtre ICI explicitement sur mois_num des le depart --
    lecon retenue.

    T-1 -- CORRIGE LE 25/08/2026, PAS LA COLONNE 't_1' DE table_qualite() :
    verifie avec le metier, le "N-1" de cette feuille suit la MEME regle
    que partout ailleurs dans le classeur : c'est la valeur T du classeur
    de l'ANNEE PRECEDENTE, au meme mois, pas un mois-1 recalcule en SQL.
    table_qualite() calcule bien un 't_1', mais celui-ci compare au MOIS
    PRECEDENT (meme annee) -- une notion differente, utile ailleurs
    (dashboard ?) mais PAS celle attendue dans cette feuille. On l'ignore
    donc ici, et on relit T-1 depuis l'archive N-1 exactement comme
    _lire_n_de_larchive() le fait pour les autres blocs.
    """
    entites = ["LeaseCo"] + list(contrat.AGENCES)
    df_mois = df[df["mois_num"] == mois] if not df.empty else df
    nom_feuille = "Qualité d'acceptation"

    for produit, ligne_debut in LIGNE_QUALITE.items():
        ligne = ligne_debut + (mois - 1)
        bloc = df_mois[df_mois["produit"] == produit] if not df_mois.empty else df_mois
        for j, entite in enumerate(entites):
            col_t = 2 + 2 * j        # B, D, F, ...
            col_t1 = col_t + 1        # C, E, G, ...

            sel = bloc[bloc["agence"] == entite] if not bloc.empty else bloc
            if not sel.empty:
                v_t = sel["t"].iloc[0]
            else:
                v_t = np.nan
            if isinstance(v_t, (int, float)) and not np.isnan(v_t):
                feuille.cell(ligne, col_t).value = float(v_t)
            else:
                feuille.cell(ligne, col_t).value = "NC"
            # Force le format pourcentage, meme si la cellule source avait
            # un format 'General' (cas frequent sur les lignes de mois
            # futurs, jamais ouvertes en Excel auparavant).
            feuille.cell(ligne, col_t).number_format = "0.00%"

            # T-1 : la valeur T de la MEME cellule (meme ligne, meme
            # colonne col_t), dans l'archive de l'annee precedente --
            # pas sel["t_1"].
            v_t1 = _lire_n_de_larchive(chemin_archive_n1, nom_feuille,
                                       ligne, col_t)
            if not np.isnan(v_t1):
                feuille.cell(ligne, col_t1).value = v_t1
            else:
                feuille.cell(ligne, col_t1).value = "NC"
            feuille.cell(ligne, col_t1).number_format = "0.00%"

        # 15 entites x 2 colonnes (T | T-1) = colonnes B a AE (2 a 31).
        _forcer_ligne_en_noir(feuille, ligne, 2, 1 + 2 * len(entites))


def _trouver_ligne_categorie(feuille, libelle: str = "Clients en règle (0j)"):
    """Identique a data_source._trouver_ligne : cherche une etiquette dans
    la colonne A/B de la feuille, colonne par colonne, ligne par ligne."""
    for ligne in feuille.iter_rows(min_row=1, max_row=feuille.max_row):
        for cellule in ligne:
            if isinstance(cellule.value, str) and cellule.value.strip() == libelle:
                return cellule.row
    return None


# ==============================================================================
# 6. POINT D'ENTREE
# ==============================================================================

def est_dernier_jour_du_mois(date_cible: datetime.date | None = None) -> bool:
    """Vrai si 'date_cible' (aujourd'hui par defaut) est le dernier jour
    calendaire de son mois."""
    date_cible = date_cible or datetime.date.today()
    dernier_jour = calendar.monthrange(date_cible.year, date_cible.month)[1]
    return date_cible.day == dernier_jour


def generer_archive_mensuelle(annee: int, mois: int,
                              dossier_archives: str | None = None,
                              strict: bool = False) -> dict:
    """
    Cree l'archive mensuelle du mois (annee, mois), a partir d'une copie
    de l'archive du mois precedent, completee avec les donnees reelles.

    A n'appeler QUE le dernier jour calendaire du mois -- verification
    faite par l'appelant (voir le bloc principal de
    generer_instantane_quotidien.py), pas ici, pour que cette fonction
    reste testable independamment de la date du jour.

    Renvoie un compte rendu structure, jamais une exception : une archive
    manquante ou un rollover d'annee non gere doit etre visible dans le
    compte rendu, pas faire planter la tache planifiee.
    """
    dossier_archives = dossier_archives or DOSSIER_ARCHIVES_DEFAUT
    resultat = {"annee": annee, "mois": mois, "succes": False, "message": ""}

    # --- Cas non automatise : bascule d'annee ---------------------------------
    if mois == 1:
        resultat["message"] = (
            "Rollover d'année (Décembre → Janvier) non automatisé : "
            "toutes les colonnes N-1 du classeur doivent être décalées "
            "d'un an, sur les 15 feuilles. Nécessite une intervention "
            "manuelle ou un développement dédié.")
        return resultat

    # --- Trouver le mois precedent, dans la MEME annee ------------------------
    annee_prec, mois_prec = _mois_precedent(annee, mois)
    chemin_base = chemin_archive_mois(annee_prec, mois_prec, dossier_archives)
    if chemin_base is None:
        resultat["message"] = (
            f"Aucune archive trouvée pour {contrat.MOIS_FR[mois_prec - 1]} "
            f"{annee_prec} dans {dossier_archives} : impossible de "
            f"construire {contrat.MOIS_FR[mois - 1]} {annee} par copie. "
            f"Le premier mois du projet nécessite un classeur de départ "
            f"déposé manuellement.")
        return resultat

    # --- Copier le fichier tel quel (formules, mise en forme incluses) -------
    nom_nouveau = f"Reporting_Mensuel_LEASECO_{contrat.MOIS_FR[mois - 1]}_{annee}.xlsx"
    chemin_nouveau = Path(dossier_archives) / nom_nouveau
    shutil.copy2(chemin_base, chemin_nouveau)

    # --- Chemin de l'archive N-1 (meme mois, annee precedente) ---------------
    chemin_archive_n1 = chemin_archive_mois(annee - 1, mois, dossier_archives)

    # --- Donnees du mois qui se termine, en direct sur la base de prod -------
    # CHANGE le 26/08/2026 : une connexion totalement injoignable reste
    # bloquante (rien n'est possible sans base), mais l'echec d'UNE SEULE
    # table SQL parmi les 7 ne bloque plus le reste -- voir la docstring
    # de _construire_donnees_du_mois pour le raisonnement complet.
    try:
        donnees, erreurs_tables = _construire_donnees_du_mois(annee, mois, strict=strict)
    except Exception as erreur:
        resultat["message"] = f"Échec de connexion à la base : {erreur}"
        return resultat

    # --- Ecriture, feuille par feuille -----------------------------------------
    classeur = openpyxl.load_workbook(chemin_nouveau, data_only=False)
    # AJOUTE (30/09/2026) : fige les valeurs memorisees des mois deja
    # presents dans la copie (mois precedents), AVANT toute sauvegarde --
    # voir figer_formules_lues().
    figer_formules_lues(classeur, chemin_nouveau, mois_prec)
    # Lu UNE SEULE fois ici (pas par agence) : le budget annuel ne varie
    # jamais d'une feuille a l'autre au sein d'un meme classeur. Voir
    # _lire_budgets_annuels() : corrige le 29/09/2026 suite au constat
    # que "Global LeaseCo" (lignes 94-99 de cette feuille) n'avait jamais ete
    # rempli, contrairement aux 14 agences.
    budgets_annuels = (_lire_budgets_annuels(classeur["Budget annuel"])
                      if "Budget annuel" in classeur.sheetnames else {})
    try:
        for agence in FEUILLES_PERIMETRE:
            if agence not in classeur.sheetnames:
                continue
            _ecrire_feuille(classeur[agence], agence, mois, donnees,
                            chemin_archive_n1, budgets_annuels)

        # Qualite d'acceptation : feuille UNIQUE, pas une par agence --
        # traitee a part, hors de la boucle ci-dessus.
        df_qualite = donnees.get("qualite")
        if (df_qualite is not None and not df_qualite.empty
                and "Qualité d'acceptation" in classeur.sheetnames):
            _ecrire_qualite(classeur["Qualité d'acceptation"], mois,
                            df_qualite, chemin_archive_n1)

        # Metadonnee : mois de reporting (feuille Budget annuel, cellule E2)
        if "Budget annuel" in classeur.sheetnames:
            classeur["Budget annuel"]["E2"].value = mois

        # LLD et CMP : remplies seulement si le metier a deja depose.
        # Si pas encore depose -> feuilles laissees vides (aucune donnee
        # du mois precedent ne doit y figurer -- les mois passes restent
        # dans le CSV, pas dans le classeur).
        # Si depose apres la generation -> relancer remplir_lld_cmp()
        # sur l'archive deja generee, sans tout regenerer.
        infos_metier = remplir_lld_cmp(classeur, annee, mois)

        classeur.save(chemin_nouveau)
    finally:
        classeur.close()

    # --- Recalcul des formules (Cumul, Variation, Total Portefeuille...) -----
    # Ne fait rien tant que LEASECO_RECALCUL n'est pas positionnee dans le .env
    # (voir recalculer_excel.py) -- comportement actuel inchange par
    # defaut, activable des que l'IT confirme Excel ou LibreOffice
    # disponible sur le serveur.
    import recalculer_excel
    recalcul_ok, recalcul_message = recalculer_excel.recalculer_si_configure(chemin_nouveau)

    # --- Controle automatique (ajoute le 30/09/2026) -------------------------
    alertes = controler_archive(chemin_nouveau, mois)
    journaliser_controle(chemin_nouveau, alertes)
    resultat["alertes"] = alertes

    resultat["succes"] = True
    resultat["chemin"] = str(chemin_nouveau)
    resultat["archive_n1_utilisee"] = str(chemin_archive_n1) if chemin_archive_n1 else None
    resultat["tables_en_echec"] = erreurs_tables  # dict vide si tout a reussi
    resultat["recalcul"] = {"succes": recalcul_ok, "message": recalcul_message}
    resultat["message"] = (
        f"Archive {contrat.MOIS_FR[mois - 1]} {annee} générée depuis "
        f"{chemin_base.name}" +
        (f", N-1 depuis {chemin_archive_n1.name}"
         if chemin_archive_n1 else ", N-1 non disponible (aucune archive "
                                    f"{contrat.MOIS_FR[mois-1]} {annee-1} trouvée)") +
        (f" | LLD : {infos_metier['lld']}" if infos_metier.get("lld") else "") +
        (f" | CMP : {infos_metier['cmp']}" if infos_metier.get("cmp") else "") +
        f" | {recalcul_message}" +
        (f" | ATTENTION, {len(erreurs_tables)} table(s) en échec : "
         f"{', '.join(erreurs_tables.keys())} (voir resultat['tables_en_echec'] "
         f"pour le détail)" if erreurs_tables else "") +
        (f"\n  CONTRÔLE : {len(alertes)} alerte(s) :\n    - " + "\n    - ".join(alertes)
         if alertes else "\n  CONTRÔLE : aucune anomalie détectée."))
    return resultat


# ==============================================================================
# CONTROLE AUTOMATIQUE D'UNE ARCHIVE (ajoute le 30/09/2026)
# ==============================================================================
#
# POURQUOI : le 29-30/09/2026, on a passe une soiree a decouvrir un par un
# des trous dans le dashboard (Global commercial, cumul budget, masse fin
# contentieux, stock global...), tous dus au meme piege : une case Excel
# qui contient une FORMULE que Python ne sait pas calculer, donc lue comme
# vide. Ce controle les cherche TOUS d'un coup, automatiquement, a la fin
# de chaque generation d'archive et de chaque remplissage LLD/CMP -- pour
# qu'un probleme se voie dans le journal le jour meme, pas des semaines
# plus tard sur un graphique.
#
# Deux familles d'alertes :
#   1. "FORMULE NON CALCULEE" : une case lue par le dashboard contient une
#      formule sans valeur -> le dashboard verra un vide.
#   2. "CASE VIDE" : une donnee attendue (mois deja passe) est absente,
#      quelle qu'en soit la cause (SQL en echec, base non restauree...).
# Le controle ne modifie JAMAIS le fichier : il ne fait que lire et
# signaler.

# (ligne de depart, colonnes lues par le dashboard) pour chaque bloc mensuel
_ZONES_MENSUELLES = [
    (10, (2, 3, 5, 6, 8, 9, 11, 12)),                 # Approbations
    (28, (2, 3, 5, 6, 8, 9, 11, 12)),                 # Mises en force
    (46, (2, 3, 5, 6, 8, 9, 11, 12)),                 # Taux MEF
    (LIGNE_STOCK_ENCOURS_DEBUT, (2, 3, 4, 5, 9, 10, 12, 13)),  # Stock + Encours
    (LIGNE_RECOUV_CTX_DEBUT, (2, 3, 5, 6, 8, 9, 10, 11, 12)),  # Recouvrement + Contentieux
]
# Lignes fixes (cumul realise, budget cumule) et leurs colonnes lues
_ZONES_FIXES = [
    (22, (2, 3, 5, 6, 8, 9, 11, 12)), (23, (3, 6, 9, 12)),
    (40, (2, 3, 5, 6, 8, 9, 11, 12)), (41, (3, 6, 9, 12)),
]


def _cases_lues(classeur, mois: int):
    """
    Enumere (feuille, ligne, colonne) de toutes les cases que le dashboard
    lit dans une archive, pour les mois 1 a 'mois' (plus les lignes fixes
    et les metadonnees). Une seule liste, partagee par figer_formules_lues()
    et controler_archive(), pour qu'elles ne puissent jamais diverger.
    """
    noms = classeur.sheetnames
    for agence in FEUILLES_PERIMETRE:
        if agence not in noms:
            continue
        for ligne_depart, colonnes in _ZONES_MENSUELLES:
            for i in range(mois):
                for c in colonnes:
                    yield agence, ligne_depart + i, c
        for r, colonnes in _ZONES_FIXES:
            for c in colonnes:
                yield agence, r, c
        ligne_portefeuille = _trouver_ligne_categorie(classeur[agence])
        if ligne_portefeuille is not None:
            for decalage in range(len(ds.CATEGORIES_RISQUE)):
                for c in (3, 4, 5, 6):
                    yield agence, ligne_portefeuille + decalage, c
    if "Qualité d'acceptation" in noms:
        for ligne_debut in LIGNE_QUALITE.values():
            for i in range(mois):
                for c in range(2, 2 + 2 * len(FEUILLES_PERIMETRE)):
                    yield "Qualité d'acceptation", ligne_debut + i, c
    if "LLD" in noms:
        for i in range(mois):
            for c in (2, 3, 5, 6, 8, 9, 11, 12):
                yield "LLD", 8 + i, c
            for c in (2, 3):
                yield "LLD", 24 + i, c
                yield "LLD", 41 + i, c
    if "Budget annuel" in noms:
        yield "Budget annuel", 1, 5
        yield "Budget annuel", 2, 5
        for r in range(5, 105):
            yield "Budget annuel", r, 5


def figer_formules_lues(classeur_brut, chemin_source, mois: int | None = None) -> int:
    """
    AJOUTE le 30/09/2026 -- A APPELER JUSTE APRES CHAQUE
    openpyxl.load_workbook(data_only=False) D'UNE ARCHIVE, AVANT de la
    sauvegarder.

    LE PROBLEME : quand une archive a ete ouverte et enregistree dans Excel
    (cas des archives de Juin et Juillet 2026), chaque formule y porte sa
    valeur calculee "en memoire". Mais le moindre enregistrement par
    Python (openpyxl) EFFACE toutes ces valeurs -- sans rien dire. Le
    dashboard, qui lit les valeurs et pas les formules, voit alors des
    cases vides. C'est tres probablement la vraie cause des "ca marchait
    avant" du 29/09/2026 (et c'est ce qui avait deja ete vu le 28/08).

    LA PARADE : avant d'enregistrer, pour chaque case LUE par le dashboard
    qui contient une formule AVEC une valeur memorisee, on remplace la
    formule par cette valeur. Le chiffre ne change pas ; il ne peut juste
    plus disparaitre. Les formules que le dashboard ne lit pas (colonnes
    Variation...) restent des formules.

    chemin_source : le fichier tel qu'il est encore sur le disque (pas
    encore ecrase) -- c'est la qu'on lit les valeurs memorisees.
    mois : mois de reporting du fichier (lu en E2 de Budget annuel si
    absent). Seuls les mois 1..mois sont figes, pour ne pas figer des 0
    sur les mois futurs encore vides.

    Renvoie le nombre de cases figees. Ne leve jamais d'exception.
    """
    try:
        valeurs = openpyxl.load_workbook(str(chemin_source), data_only=True)
    except Exception:
        return 0
    try:
        if mois is None:
            mois = (int(ds._num(valeurs["Budget annuel"]["E2"].value) or 0)
                    if "Budget annuel" in valeurs.sheetnames else 0)
        if not 1 <= mois <= 12:
            return 0
        figees = 0
        for nom_feuille, r, c in _cases_lues(classeur_brut, mois):
            if nom_feuille not in valeurs.sheetnames:
                continue
            cellule = classeur_brut[nom_feuille].cell(r, c)
            if isinstance(cellule.value, str) and cellule.value.startswith("="):
                memorisee = valeurs[nom_feuille].cell(r, c).value
                if memorisee is not None:
                    cellule.value = memorisee
                    figees += 1
        return figees
    except Exception:
        return 0
    finally:
        valeurs.close()


def controler_archive(chemin, mois: int | None = None) -> list[str]:
    """
    Controle une archive mensuelle et renvoie la liste des alertes (liste
    vide = tout va bien). Ne leve jamais d'exception : un controle qui
    plante ne doit pas faire echouer la generation qu'il accompagne.
    """
    alertes: list[str] = []
    try:
        chemin = str(chemin)
        brut = openpyxl.load_workbook(chemin, data_only=False)
        valeurs = openpyxl.load_workbook(chemin, data_only=True)
        if mois is None:
            mois = int(ds._num(valeurs["Budget annuel"]["E2"].value) or 0) \
                if "Budget annuel" in valeurs.sheetnames else 0
        if not 1 <= mois <= 12:
            return [f"mois de reporting illisible dans {Path(chemin).name}"]

        # --- 1. Formules non calculees dans les cases lues ---------------
        pieges = {}
        for nom_feuille, r, c in _cases_lues(brut, mois):
            v_brute = brut[nom_feuille].cell(r, c).value
            if (isinstance(v_brute, str) and v_brute.startswith("=")
                    and valeurs[nom_feuille].cell(r, c).value is None):
                pieges.setdefault(nom_feuille, []).append(
                    brut[nom_feuille].cell(r, c).coordinate)
        for nom_feuille, cases in pieges.items():
            alertes.append(
                f"FORMULE NON CALCULEE : {nom_feuille} -- {len(cases)} case(s) "
                f"lue(s) par le dashboard ({', '.join(cases[:8])}"
                f"{'...' if len(cases) > 8 else ''})")

        # --- 2. Cases vides pour des mois deja passes --------------------
        donnees = ds.charger_depuis_excel(chemin)
        def _vides(nom, df, colonnes, filtre=None):
            if df is None or df.empty:
                alertes.append(f"CASE VIDE : table '{nom}' entierement vide")
                return
            x = df[df["mois_num"] <= mois] if "mois_num" in df.columns else df
            if filtre is not None:
                x = filtre(x)
            for col in colonnes:
                if col not in x.columns:
                    continue
                trous = x[x[col].isna()]
                if trous.empty:
                    continue
                exemples = []
                for _, t in trous.head(5).iterrows():
                    morceaux = [str(t.get("agence", ""))]
                    if "bloc" in t:
                        morceaux.append(str(t["bloc"]))
                    if "produit" in t:
                        morceaux.append(str(t["produit"]))
                    if "mois_num" in t and not pd.isna(t["mois_num"]):
                        morceaux.append(contrat.MOIS_FR[int(t["mois_num"]) - 1])
                    exemples.append(" ".join(m for m in morceaux if m))
                alertes.append(
                    f"CASE VIDE : {nom}.{col} -- {len(trous)} case(s) "
                    f"(ex. {'; '.join(exemples)})")

        _vides("commercial", donnees.commercial, ["valeur_n", "valeur_n1"],
               filtre=lambda x: x[x["bloc"] != "Taux MEF"])  # NC normal pour Taux MEF
        _vides("stock", donnees.stock,
               ["engages_n", "non_engages_n", "global_n", "global_n1"])
        _vides("encours", donnees.encours, ["encours_n", "encours_n1"])
        _vides("recouvrement", donnees.recouvrement,
               ["facturation", "encaissements",
                "cumul_facturation", "cumul_encaissements"])
        _vides("contentieux", donnees.contentieux,
               ["masse_debut", "nouvelles_entrees", "facturation_add",
                "masse_fin", "encaissements"])
        _vides("budget", donnees.budget,
               ["realise_cumul", "budget_cumul", "budget_annuel"])

        # LLD : simple information si le mois n'est pas encore depose
        flotte = donnees.lld_flotte
        if flotte is not None and not flotte.empty:
            ce_mois = flotte[flotte["mois_num"] == mois]
            if ce_mois["valeur_n"].isna().all():
                alertes.append(
                    f"INFO : LLD de {contrat.MOIS_FR[mois - 1]} pas encore "
                    f"déposée (lancer remplir_lld_cmp.py après le dépôt)")
    except Exception as erreur:
        alertes.append(f"controle impossible : {erreur}")
    return alertes


def journaliser_controle(chemin, alertes: list[str]) -> None:
    """Ajoute le resultat du controle a data/logs/controle_archives.log."""
    try:
        dossier = RACINE_PROJET / "data" / "logs"
        dossier.mkdir(parents=True, exist_ok=True)
        horodatage = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        with open(dossier / "controle_archives.log", "a", encoding="utf-8") as f:
            f.write(f"\n[{horodatage}] {Path(str(chemin)).name} : "
                    f"{len(alertes)} alerte(s)\n")
            for a in alertes:
                f.write(f"  - {a}\n")
    except Exception:
        pass  # un journal qui ne s'ecrit pas ne doit rien bloquer


# ==============================================================================
# LLD ET CMP RESSOURCES -- ECRITURE DANS L'ARCHIVE EXCEL
# ==============================================================================

def _ecrire_lld(feuille, annee: int, mois: int, df: pd.DataFrame) -> str:
    """
    Remplit la feuille 'LLD' depuis le CSV historique.

    Structure de la feuille (verifiee contre le vrai classeur juillet 2026) :
      Flotte   : lignes 8-19 (janvier-decembre)
                 LLD    col B (N-1) / C (N)
                 LCD    col E (N-1) / F (N)
                 LOA    col H (N-1) / I (N)
                 MOTO   col K (N-1) / L (N)
      Clients  : lignes 24-35, col B (N-1) / C (N)
      Facturation : lignes 41-52, col B (Facturation) / C (Encaissements)
                    annee N uniquement (pas de N-1 dans la feuille)

    Seuls les mois disponibles dans le CSV sont ecrits : si juillet manque,
    la ligne de juillet reste vide. La variation (col D/G/J/M) est une
    formule Excel -> jamais ecrite par Python.

    Retourne un message de statut (ex. "juillet ecrit", "aucune donnee").
    """
    if df.empty:
        _vider_mois_lld(feuille, mois)
        return "aucune donnée LLD disponible"

    BLOCS_FLOTTE = {
        "LLD":  (2, 3),
        "LCD":  (5, 6),
        "LOA":  (8, 9),
        "MOTO": (11, 12),
    }
    LIGNE_FLOTTE_DEBUT = 8
    LIGNE_CLIENTS_DEBUT = 24
    LIGNE_FACT_DEBUT = 41

    annee_n1 = annee - 1
    mois_ecrits = []

    # AJOUTE (05/10/2026) : l'historique peut contenir des mois POSTERIEURS
    # a celui de l'archive (ex. depot d'aout applique a l'archive de
    # juillet). On n'ecrit l'annee N que jusqu'au mois de l'archive : le
    # fichier de juillet ne doit pas montrer aout.
    df = df.copy()
    df["annee"] = pd.to_numeric(df["annee"], errors="coerce")
    df["mois_num"] = pd.to_numeric(df["mois_num"], errors="coerce")
    df = df[~((df["annee"] == annee) & (df["mois_num"] > mois))]

    for mois_num in range(1, 13):
        r_flotte = LIGNE_FLOTTE_DEBUT + (mois_num - 1)
        r_clients = LIGNE_CLIENTS_DEBUT + (mois_num - 1)
        r_fact = LIGNE_FACT_DEBUT + (mois_num - 1)

        # Flotte
        for cat, (col_n1, col_n) in BLOCS_FLOTTE.items():
            sel_n = df[(df["annee"] == annee) & (df["mois_num"] == mois_num)
                       & (df["bloc"] == "flotte") & (df["categorie"] == cat)]
            sel_n1 = df[(df["annee"] == annee_n1) & (df["mois_num"] == mois_num)
                        & (df["bloc"] == "flotte") & (df["categorie"] == cat)]
            if not sel_n.empty and pd.notna(sel_n["valeur"].iloc[0]):
                feuille.cell(r_flotte, col_n).value = float(sel_n["valeur"].iloc[0])
            if not sel_n1.empty and pd.notna(sel_n1["valeur"].iloc[0]):
                feuille.cell(r_flotte, col_n1).value = float(sel_n1["valeur"].iloc[0])

        # Clients
        sel_cn = df[(df["annee"] == annee) & (df["mois_num"] == mois_num)
                    & (df["bloc"] == "clients")]
        sel_cn1 = df[(df["annee"] == annee_n1) & (df["mois_num"] == mois_num)
                     & (df["bloc"] == "clients")]
        if not sel_cn.empty and pd.notna(sel_cn["valeur"].iloc[0]):
            feuille.cell(r_clients, 3).value = float(sel_cn["valeur"].iloc[0])
        if not sel_cn1.empty and pd.notna(sel_cn1["valeur"].iloc[0]):
            feuille.cell(r_clients, 2).value = float(sel_cn1["valeur"].iloc[0])

        # Facturation (annee N seulement)
        for cat, col in (("Facturation", 2), ("Encaissements", 3)):
            sel_f = df[(df["annee"] == annee) & (df["mois_num"] == mois_num)
                       & (df["bloc"] == "facturation") & (df["categorie"] == cat)]
            if not sel_f.empty and pd.notna(sel_f["valeur"].iloc[0]):
                feuille.cell(r_fact, col).value = float(sel_f["valeur"].iloc[0])

        # Noter les mois effectivement ecrits (au moins une valeur flotte N)
        sel_mois = df[(df["annee"] == annee) & (df["mois_num"] == mois_num)
                      & (df["bloc"] == "flotte")]
        if not sel_mois["valeur"].dropna().empty:
            mois_ecrits.append(contrat.MOIS_FR[mois_num - 1])

    # AJOUTE (09/11/2026) : le mois de l'archive lui-meme doit refleter
    # EXACTEMENT l'historique. S'il n'y a plus rien pour lui (cas d'un depot
    # annule depuis le dashboard), ses cases de l'annee N sont videes ; avant,
    # les chiffres annules restaient dans le classeur. Les mois precedents ne
    # sont pas touches (comportement inchange).
    donnees_du_mois = df[(df["annee"] == annee) & (df["mois_num"] == mois)]
    if donnees_du_mois["valeur"].dropna().empty:
        _vider_mois_lld(feuille, mois)

    if not mois_ecrits:
        return "aucune donnée LLD pour cette année"
    return f"{len(mois_ecrits)} mois écrits (jusqu'à {mois_ecrits[-1]})"


def _vider_mois_lld(feuille, mois: int) -> None:
    """
    AJOUTE le 09/11/2026. Vide les cases de l'annee N d'un mois de la feuille
    LLD (flotte, clients, facturation), jamais une formule ni l'annee N-1.
    Memes lignes et colonnes que _ecrire_lld.
    """
    cases = [(8 + mois - 1, col) for col in (3, 6, 9, 12)]      # flotte N
    cases.append((24 + mois - 1, 3))                            # clients N
    cases += [(41 + mois - 1, col) for col in (2, 3)]           # facturation
    for ligne, colonne in cases:
        cellule = feuille.cell(ligne, colonne)
        if isinstance(cellule.value, str) and cellule.value.startswith("="):
            continue
        cellule.value = None


def _ecrire_cmp(feuille, df: pd.DataFrame, annee: int, mois: int) -> str:
    """
    Remplit la feuille 'CMP Ressources' depuis le CSV historique.

    Le CMP est en colonnes GLISSANTES sur 14 mois. A chaque depot, toute
    la feuille est reconstruite depuis le CSV, parce que les colonnes
    bougent d'un mois a l'autre.

    REGLE CLE : si le CSV ne contient PAS de donnees pour le mois demande
    (annee/mois), les cellules de valeurs sont EFFACEES. On ne laisse pas
    des donnees d'un mois precedent (heritees du fichier copie) dans une
    feuille qui est censee refleter le mois en cours. Le metier doit
    deposer explicitement le CMP de juillet pour que juillet apparaisse.

    Retourne un message de statut.
    """
    # CORRIGE (19/10/2026) -- deux reperes etaient codes en dur et faux :
    #
    #  1. LES LIGNES. Le code ecrivait les en-tetes de dates en ligne 4 et
    #     les valeurs a partir de la ligne 5. La vraie feuille porte ses
    #     dates en LIGNE 1 et ses valeurs des la LIGNE 2 (A- Taux moyen de
    #     placement du mois). Consequences constatees :
    #       - les lignes A- et B- n'etaient JAMAIS ecrites : elles gardaient
    #         les valeurs heritees du mois copie, qu'un depot correctif ne
    #         corrigeait donc pas ;
    #       - la ligne C- voyait ses valeurs effacees puis remplacees par
    #         les en-tetes de dates (origine du "la ligne C- contient des
    #         dates au lieu de taux").
    #
    #  2. LE NOMBRE DE COLONNES. Le code gardait 14 mois ("structure de la
    #     feuille"), alors que la feuille en porte 28 (08/2026 a 06/2023),
    #     tout comme l'historique. On lit donc desormais la largeur reelle
    #     sur la feuille elle-meme.
    #
    # Les deux reperes sont trouves comme le fait deja la LECTURE
    # (data_source.extraire_cmp) : plus rien n'est code en dur.
    COL_DEBUT_VALEURS = 3   # C

    def _reperer_lignes():
        """
        (ligne des en-tetes de dates, 1re ligne de valeurs, message d'alerte).

        Deux reperes, du plus fiable au moins fiable :
          1. la ligne portant le code "A-" en colonne A : les valeurs
             commencent la, et les dates sont juste au-dessus ;
          2. a defaut, la premiere ligne contenant au moins 4 dates --
             exactement le critere utilise par extraire_cmp().
        Si aucun repere n'est trouve, on garde l'ancien comportement et on
        le signale, plutot que d'ecrire au hasard.
        """
        for r in range(1, 16):
            code = feuille.cell(r, 1).value
            if isinstance(code, str) and code.strip().rstrip("-").strip().upper() == "A":
                return max(1, r - 1), r, ""
        for r in range(1, 16):
            dates = sum(1 for c in range(1, feuille.max_column + 1)
                        if hasattr(feuille.cell(r, c).value, "year"))
            if dates >= 4:
                return r, r + 1, ""
        return 4, 5, " [structure de feuille inhabituelle : lignes par défaut]"

    LIGNE_DATES, LIGNE_DEBUT_VALEURS, ALERTE_STRUCTURE = _reperer_lignes()

    # Derniere ligne du bloc : la derniere qui porte un code (colonne A) ou
    # un libelle (colonne B). Au-dela, lignes vides ou notes : on n'y touche pas.
    LIGNE_FIN_VALEURS = LIGNE_DEBUT_VALEURS
    for r in range(LIGNE_DEBUT_VALEURS, feuille.max_row + 1):
        code = feuille.cell(r, 1).value
        libelle = feuille.cell(r, 2).value
        if (isinstance(code, str) and code.strip()) or (isinstance(libelle, str) and libelle.strip()):
            LIGNE_FIN_VALEURS = r

    # Largeur reelle de la feuille : nombre de colonnes de dates deja en
    # place. On la mesure AVANT tout effacement. A defaut (feuille neuve),
    # on retombe sur l'ancienne valeur de 14.
    NB_COLONNES = sum(1 for c in range(COL_DEBUT_VALEURS, feuille.max_column + 1)
                      if hasattr(feuille.cell(LIGNE_DATES, c).value, "year")) or 14

    def _effacer_valeurs(nb_colonnes=None):
        """
        Vide les cellules de valeurs (jamais les libelles).

        nb_colonnes=None  -> toute la largeur (cas "aucune donnee : feuille vidée")
        nb_colonnes=N     -> seulement les N colonnes qui vont etre reecrites,
                             pour ne JAMAIS effacer un mois ancien qu'on ne
                             réécrirait pas.
        """
        derniere = (feuille.max_column if nb_colonnes is None
                    else COL_DEBUT_VALEURS + nb_colonnes - 1)
        for r in range(LIGNE_DEBUT_VALEURS, LIGNE_FIN_VALEURS + 1):
            # Une archive produite AVANT ce correctif porte un format de
            # DATE sur la ligne C-, la ou les en-tetes avaient ete ecrits
            # par erreur. On lui rend le format de sa ligne (pourcentage
            # ou montant), sinon la valeur reecrite s'afficherait comme
            # une heure. Les autres formats ne sont jamais touches.
            formats = [feuille.cell(r, c).number_format
                       for c in range(COL_DEBUT_VALEURS, derniere + 1)]
            ordinaires = [f for f in formats if not is_date_format(f)]
            format_ligne = max(set(ordinaires), key=ordinaires.count) if ordinaires else "General"
            for c in range(COL_DEBUT_VALEURS, derniere + 1):
                cellule = feuille.cell(r, c)
                # AJOUTE (21/10/2026) : les FORMULES du modele (marges J- a
                # Q-, totaux du bloc detail : =C6-C9, =SUM(C27:C30)...) ne
                # sont jamais effacees. Si le depot du metier fournit la
                # valeur, elle les remplacera plus bas ; sinon la formule
                # reste et Excel la calcule. Avant, elles etaient videes
                # puis perdues des qu'une valeur manquait au depot.
                if isinstance(cellule.value, str) and cellule.value.startswith("="):
                    continue
                cellule.value = None
                if is_date_format(cellule.number_format):
                    cellule.number_format = format_ligne
        for c in range(COL_DEBUT_VALEURS, derniere + 1):
            feuille.cell(LIGNE_DATES, c).value = None

    if df.empty:
        _effacer_valeurs()
        return "aucune donnée CMP disponible — feuille vidée"

    # Verifier si le mois demande est present dans le CSV -- via
    # date_colonne (le VRAI mois de chaque valeur), pas date_arrete
    # (l'etiquette unique du formulaire de depot). Constate le 29/08/2026 :
    # un fichier deposant plusieurs
    # mois a la fois (ex. juillet ET aout dans un seul fichier) ne serait
    # sinon reconnu que pour le mois choisi dans le formulaire.
    df["date_colonne"] = pd.to_datetime(df["date_colonne"], errors="coerce")
    mois_disponibles = df["date_colonne"].dropna()
    mois_present = any(
        t.year == annee and t.month == mois
        for t in mois_disponibles
    )

    # CHANGE le 09/11/2026 (demande) : comme la LLD, si le mois de l'archive
    # n'est pas encore depose, on ecrit quand meme les mois disponibles
    # (jusqu'au dernier depose, jamais au-dela du mois de l'archive) au lieu
    # de vider la feuille. La premiere colonne est alors le dernier mois
    # depose ; le depot du mois decalera les colonnes. Le message garde les
    # mots « non encore déposé » : fin_de_mois.py s'en sert pour la phrase
    # du mail.
    note_mois_absent = ""
    if not mois_present:
        note_mois_absent = (f"CMP de {contrat.MOIS_FR[mois - 1]} {annee} non encore "
                            f"déposé — mois disponibles écrits. ")

    # Colonnes disponibles dans le CSV, triees du plus recent au plus ancien
    dates_dispo = sorted(
        pd.to_datetime(df["date_colonne"], errors="coerce").dropna().unique(),
        reverse=True
    )
    if not dates_dispo:
        _effacer_valeurs()
        return "aucune colonne de date dans le CSV CMP — feuille vidée"

    # AJOUTE (05/10/2026) : jamais de colonne posterieure au mois de
    # l'archive (ex. un CMP d'aout deja depose, applique a l'archive de
    # juillet : la feuille de juillet doit s'arreter a juillet).
    dates_dispo = [d for d in dates_dispo
                   if (pd.Timestamp(d).year, pd.Timestamp(d).month) <= (annee, mois)]
    if not dates_dispo:
        # Aucun mois depose jusqu'au mois de l'archive : feuille videe (comme avant).
        _effacer_valeurs()
        return (f"CMP de {contrat.MOIS_FR[mois - 1]} {annee} non encore déposé "
                f"— aucun mois antérieur disponible, feuille vidée")

    # On garde au plus autant de mois que la feuille a de colonnes
    dates_retenues = dates_dispo[:NB_COLONNES]

    # Effacer d'abord les seules colonnes reecrites, puis reecrire.
    _effacer_valeurs(len(dates_retenues))

    # Ecrire les en-tetes de dates, sur la ligne reperee plus haut
    for j, dt in enumerate(dates_retenues):
        entete = feuille.cell(LIGNE_DATES, 3 + j)
        entete.value = dt.to_pydatetime()
        # CHANGE (21/10/2026) : on garde le format de date du modele s'il en
        # a deja un (ex. "mm-dd-yy" dans le modele de juin) -- on n'impose
        # "DD/MM/YYYY" qu'a une case qui n'avait pas de format de date.
        if not is_date_format(entete.number_format):
            entete.number_format = "DD/MM/YYYY"

    # Pivot pour acces rapide : index=code, colonnes=date_colonne
    idx = df.copy()
    idx["date_colonne"] = pd.to_datetime(idx["date_colonne"], errors="coerce")
    pivot = idx.pivot_table(
        index="code", columns="date_colonne", values="valeur", aggfunc="last"
    )

    # CORRIGE (30/08/2026) : deuxieme pivot, pour le BLOC DETAIL (Emprunts
    # Obligataires, Emprunts Bancaires, Immobilisations, Fonds propres...).
    # Ces lignes n'ont PAS de code (A-, B-...) dans le modele -- extraire_
    # cmp() leur donne "code": "" a TOUTES sans distinction, ce qui les
    # rendait invisibles a la boucle d'ecriture ci-dessous (qui ne
    # regardait QUE la colonne A, et sautait purement et simplement toute
    # ligne ou elle est vide -- le cas de tout le bloc detail). Avant ce
    # correctif : ces lignes etaient CORRECTEMENT EXTRAITES du fichier
    # depose (verifie directement, les vraies valeurs sont bien dans le
    # DataFrame), mais JAMAIS ECRITES dans l'archive -- un maillon manquant
    # entre l'extraction et l'ecriture, pas un souci de depot ou de donnee
    # source. On les identifie ici par leur LIBELLE (colonne B), normalise
    # pour tolerer les variations d'espaces/accents/casse -- exactement la
    # meme methode que l'extraction utilise deja pour les reperer en
    # lecture (voir index_libelles dans extraire_cmp(), data_source.py).
    #
    # CORRIGE (29/09/2026) : "code" == "" ne suffit plus des qu'on passe
    # par le CSV historique (magasin.lire_cmp()). extraire_cmp() donne bien
    # "" (chaine vide) directement apres lecture Excel, MAIS une fois ecrit
    # dans le CSV puis relu par pandas.read_csv(), une cellule vide devient
    # NaN (flottant), pas "". Or NaN == "" vaut toujours False en pandas :
    # le filtre ne retenait donc plus aucune ligne du bloc detail des que
    # les donnees venaient du CSV (au lieu du DataFrame fraichement extrait
    # d'un fichier depose, comme dans les tests initiaux du correctif du
    # 30/08). C'est ce qui expliquait que le bloc du bas restait vide meme
    # apres remplir_lld_cmp.py : l'ecriture directe marchait, mais le
    # chemin reel (CSV -> lire_cmp() -> _ecrire_cmp()) ne marchait pas.
    # On accepte donc ici "" ET NaN comme "pas de code".
    code_vide = idx["code"].isna() | (idx["code"].astype(str).str.strip() == "")
    idx_detail = idx[code_vide].copy()
    idx_detail["libelle_norm"] = idx_detail["indicateur"].map(ds._normaliser)
    pivot_detail = idx_detail.pivot_table(
        index="libelle_norm", columns="date_colonne", values="valeur", aggfunc="last"
    )

    for r in range(LIGNE_DEBUT_VALEURS, LIGNE_FIN_VALEURS + 1):
        code = feuille.cell(r, 1).value
        if code is not None:
            code_norm = str(code).rstrip("-").strip()
            if code_norm not in pivot.index:
                continue
            source, cle = pivot, code_norm
        else:
            # Pas de code en colonne A : bloc detail, on essaie par
            # libelle (colonne B) a la place.
            libelle_brut = feuille.cell(r, 2).value
            if not isinstance(libelle_brut, str) or not libelle_brut.strip():
                continue
            cle = ds._normaliser(libelle_brut)
            if cle not in pivot_detail.index:
                continue
            source = pivot_detail
        for j, dt in enumerate(dates_retenues):
            if dt not in source.columns:
                continue
            val = source.at[cle, dt]
            if pd.notna(val):
                feuille.cell(r, 3 + j).value = float(val)

    date_max = dates_retenues[0].strftime("%m/%Y")
    return (note_mois_absent + f"écrit jusqu'à {date_max} ({len(dates_retenues)} mois)"
            f"{ALERTE_STRUCTURE}")


def remplir_lld_cmp(classeur_ou_chemin, annee: int, mois: int) -> dict:
    """
    Remplit les feuilles LLD et CMP Ressources dans un classeur existant.

    Peut etre appele de deux facons :
      1. Pendant generer_archive_mensuelle() : passe le classeur deja ouvert
         (openpyxl.Workbook) -- pas de sauvegarde, generer_archive_mensuelle
         s'en charge.
      2. Apres la generation (rattrapage si le metier depose apres) :
         passe le chemin (str ou Path) du fichier xlsx -- ouverture,
         ecriture et sauvegarde faites ici.

    Retourne un dict {"lld": "message...", "cmp": "message..."}.
    """
    # Import ici pour eviter l'import circulaire (magasin importe data_source
    # qui est dans frontend/, alors que ce script vit dans backend/run/).
    # sys.path a deja ete configure par generer_archive_mensuelle.
    try:
        import sys as _sys
        import os as _os
        # frontend/ doit etre dans sys.path (ajoute par le point d'entree)
        _frontend = str(RACINE_PROJET / "frontend")
        if _frontend not in _sys.path:
            _sys.path.insert(0, _frontend)
        # IMPORTANT : magasin.py resout son dossier de donnees ("RACINE")
        # de facon RELATIVE au dossier de lancement du script (cwd), pas
        # a l'emplacement de magasin.py lui-meme. Lance depuis frontend/,
        # ca marche par coincidence ; lance d'ailleurs (tache planifiee,
        # double-clic, etc.), ca echoue SILENCIEUSEMENT (aucune erreur,
        # juste "aucune donnee disponible"). On fixe le chemin absolu ici,
        # sans ecraser un override deja pose par la personne.
        if "LEASECO_DONNEES" not in _os.environ:
            _os.environ["LEASECO_DONNEES"] = str(RACINE_PROJET / "frontend" / "donnees_metier")
        import magasin as _magasin
    except ImportError:
        return {"lld": "magasin.py non accessible (sys.path ?)",
                "cmp": "magasin.py non accessible (sys.path ?)"}

    fermer_apres = False
    if isinstance(classeur_ou_chemin, (str, Path)):
        import openpyxl as _opx
        classeur = _opx.load_workbook(str(classeur_ou_chemin), data_only=False)
        # AJOUTE (30/09/2026) : sans ca, la sauvegarde plus bas effacerait
        # toutes les valeurs memorisees par Excel -- voir figer_formules_lues()
        figer_formules_lues(classeur, classeur_ou_chemin, mois)
        fermer_apres = True
    else:
        classeur = classeur_ou_chemin

    infos = {}

    try:
        # --- LLD ---
        if "LLD" in classeur.sheetnames:
            df_lld = _magasin.lire_lld()
            infos["lld"] = _ecrire_lld(classeur["LLD"], annee, mois, df_lld)
        else:
            infos["lld"] = "feuille LLD absente du classeur"

        # --- CMP ---
        if "CMP Ressources" in classeur.sheetnames:
            df_cmp = _magasin.lire_cmp()
            infos["cmp"] = _ecrire_cmp(classeur["CMP Ressources"], df_cmp,
                                       annee, mois)
        else:
            infos["cmp"] = "feuille CMP Ressources absente du classeur"

        if fermer_apres:
            classeur.save(str(classeur_ou_chemin))
    finally:
        if fermer_apres:
            classeur.close()

    # CORRIGE le 26/08/2026 : ce recalcul n'etait declenche que depuis
    # generer_archive_mensuelle() -- pas ici. Consequence concrete : une
    # mise a jour immediate declenchee par un depot metier (voir app.py,
    # onglet Alimentation) laissait les cellules Cumul/Variation a nouveau
    # vides jusqu'au prochain recalcul manuel, meme apres avoir regle
    # LEASECO_RECALCUL. Seulement pour le cas "fichier deja existant" :
    # l'appel depuis generer_archive_mensuelle() (classeur encore ouvert,
    # fermer_apres=False) gere deja son propre recalcul juste apres sa
    # propre sauvegarde -- pas la peine de le faire deux fois.
    if fermer_apres:
        import recalculer_excel
        recalcul_ok, recalcul_message = recalculer_excel.recalculer_si_configure(
            Path(classeur_ou_chemin))
        infos["recalcul"] = recalcul_message
        # AJOUTE (09/11/2026) : le dashboard en a besoin pour signaler un
        # recalcul rate apres un depot (avant, seul le message etait garde,
        # et personne ne le lisait).
        infos["recalcul_ok"] = recalcul_ok

        # Controle automatique apres ecriture (ajoute le 30/09/2026)
        alertes = controler_archive(classeur_ou_chemin, mois)
        journaliser_controle(classeur_ou_chemin, alertes)
        infos["controle"] = (f"{len(alertes)} alerte(s) : " + " | ".join(alertes)
                             if alertes else "aucune anomalie")

    return infos