"""
================================================================================
 app.py  --  DASHBOARD REPORTING MENSUEL LeaseCo
================================================================================

 Lancement :   streamlit run app.py

 Ce fichier ne contient AUCUN acces aux donnees. Il consomme uniquement les
 tables canoniques fournies par data_source.py. Le jour ou la source passera
 d'Excel a SQL, ce fichier restera inchange.

 Organisation du code :
   1. Configuration et constantes visuelles (charte, icones)
   2. Feuille de style CSS
   3. Fonctions de formatage (nombres, montants, taux)
   4. Composants d'affichage (cartes KPI, bloc tableau, theme graphique)
   5. Chargement des donnees (avec cache)
   6. Barre laterale : tous les filtres
   7. Preparation des donnees filtrees
   8. Les 9 onglets du dashboard
================================================================================
"""

from __future__ import annotations

import io
import math
import calendar
import json
import os
import secrets
import sys
import time
from datetime import date, datetime
from pathlib import Path

import numpy as np
import pandas as pd
import plotly.graph_objects as go
import streamlit as st

# --- Acces aux paquets backend.* (cr_logic, config...) -----------------------
# Ce fichier vit dans frontend/ et est lance avec "streamlit run app.py"
# DEPUIS ce dossier (voir le docstring ci-dessus) -- son propre dossier est
# donc dans sys.path, mais PAS la racine du projet. Sans cet ajout,
# "from backend.logic import cr_logic" echouerait des que Streamlit n'est
# pas lance depuis la racine par coincidence. Meme piege deja rencontre et
# corrige une fois pour magasin.py (26/08/2026) : mieux vaut un chemin
# absolu explicite qu'une dependance implicite au dossier de lancement.
# --- Acces aux paquets backend.* (cr_logic, config...) -----------------------
# Ce fichier vit dans frontend/ et est lance avec "streamlit run app.py"
# DEPUIS ce dossier (voir le docstring ci-dessus) -- son propre dossier est
# donc dans sys.path, mais PAS la racine du projet. Sans cet ajout,
# "from backend.logic import cr_logic" echouerait des que Streamlit n'est
# pas lance depuis la racine par coincidence. Meme piege deja rencontre et
# corrige une fois pour magasin.py (26/08/2026) : mieux vaut un chemin
# absolu explicite qu'une dependance implicite au dossier de lancement.
_ICI = Path(__file__).resolve().parent               # frontend/
_RACINE_PROJET = _ICI.parent                          # racine du projet

# CORRIGE le 27/08/2026 : frontend/ lui-meme n'etait JAMAIS ajoute
# explicitement -- on comptait sur le comportement standard de Python qui
# ajoute automatiquement le dossier du script lance. Mais Streamlit ne
# garantit PAS ce meme comportement (son propre lanceur peut executer le
# script differemment d'un "python app.py" classique) : archive_
# mensuelle.py, generer_instantane_quotidien.py, et d'autres modules
# encore font tous des imports "bare" (import contrat, pas frontend.
# contrat), qui echouent silencieusement sous Streamlit si frontend/
# n'est pas explicitement present -- symptome observe : un import qui
# marche en ligne de commande directe mais pas depuis le dashboard.
for _dossier in (str(_ICI), str(_RACINE_PROJET),
                 str(_RACINE_PROJET / "backend" / "run")):
    if _dossier not in sys.path:
        sys.path.insert(0, _dossier)

# AJOUTE le 17/10/2026 (v2) : le .env est lu ICI, avant tout import de la
# connexion. Les reglages de l'Active Directory (LDAP_...) et des tentatives
# (LEASECO_LDAP_MAX_TENTATIVES...) sont lus par ces modules : charge plus tard,
# le .env arrivait trop tard pour eux.
try:
    from dotenv import load_dotenv
    load_dotenv(_RACINE_PROJET / ".env")
except ImportError:
    pass

import auth_config
import auth_ldap
import annuaire
import ecran_admin
import data_source as ds
import magasin
import archive_mensuelle
import generer_instantane_quotidien as giq
from backend.logic.cr_logic import (
    appliquer_derogations,
    controler_derogations,
    get_historique_cr,
)
from backend.config import get_mode_test

# ==============================================================================
# 1. CONFIGURATION ET CHARTE GRAPHIQUE
# ==============================================================================

st.set_page_config(
    page_title="LeaseCo One",
    page_icon=str(_ICI / "LOGO.png") if (_ICI / "LOGO.png").exists() else None,
    layout="wide",
    initial_sidebar_state="expanded",
)

# --- Chemin du fichier source ------------------------------------------------
# Modifiable sans toucher au code via une variable d'environnement :
#   Windows :  set LEASECO_REPORTING_XLSX=D:\reporting\fichier.xlsx
CHEMIN_DEFAUT = os.environ.get(
    "LEASECO_REPORTING_XLSX",
    "Reporting_Mensuel_LEASECO_Juillet_2026.xlsx",
)

# --- Thème : clair ou sombre -------------------------------------------------
# Le thème est lu AVANT l'injection du CSS. Il vient de st.session_state, que
# le sélecteur de la barre latérale alimente (clé "theme_choisi"). Streamlit
# relance le script à chaque changement : la lecture en haut voit donc
# toujours la valeur à jour.
# Trois choix possibles : Automatique, Clair, Sombre.
#
# "Automatique" suit le theme du NAVIGATEUR. Streamlit expose cette
# information via st.context.theme : quand le systeme d'exploitation ou le
# navigateur est en mode sombre, l'application le devient aussi, sans que
# l'utilisateur ait a le demander.
#
# La valeur peut etre absente (versions anciennes, navigateur qui ne
# transmet rien) : on retombe alors sur le theme clair, qui reste le plus
# sur pour une impression ou une projection en salle.
#
# CORRIGE le 18/10/2026 : le choix du theme est aussi ecrit dans l'adresse de
# la page (?theme=clair / ?theme=sombre). Une actualisation (F5) cree une
# session neuve, qui perdait le choix et revenait au theme du moment de la
# connexion ; l'adresse, elle, est conservee par le navigateur au F5. On
# relit donc le theme dans l'adresse quand la session ne le connait pas encore.
_THEMES_ADRESSE = {"clair": "Clair", "sombre": "Sombre"}
if "theme_choisi" not in st.session_state:
    _theme_adresse = str(st.query_params.get("theme", "")).lower()
    st.session_state["theme_choisi"] = _THEMES_ADRESSE.get(_theme_adresse, "Automatique")


def _memoriser_theme() -> None:
    """Appelee quand on change de theme : recopie le choix dans l'adresse."""
    choix = st.session_state.get("theme_choisi", "Automatique")
    if choix == "Automatique":
        st.query_params.pop("theme", None)
    else:
        st.query_params["theme"] = choix.lower()


_CHOIX_THEME = st.session_state.get("theme_choisi", "Automatique")

if _CHOIX_THEME == "Automatique":
    # CORRIGE le 29/08/2026, DEUXIEME PASSE : le premier correctif
    # (memoriser puis retomber sur la derniere lecture reussie) ne
    # suffisait pas dans un cas precis, observe par le metier : le rerun
    # declenche juste apres une connexion reussie pouvait A NOUVEAU
    # renvoyer une lecture ratee, et comme rien n'avait encore ete
    # memorise a ce stade tres precoce de la session, le repli tombait
    # sur Clair -- meme si la toute premiere lecture (avant meme l'ecran
    # de connexion) avait pourtant correctement detecte Sombre.
    #
    # Nouvelle regle, plus stricte : des qu'UNE lecture reussit, on la
    # VERROUILLE pour le reste de la session -- plus aucun rerun
    # ulterieur, quoi qu'il renvoie (y compris None, y compris une
    # valeur differente), ne peut plus la remettre en cause. Seul un
    # repli reste possible tant qu'aucune lecture n'a JAMAIS reussi
    # depuis l'ouverture de l'onglet.
    if "_dernier_theme_navigateur_connu" not in st.session_state:
        _lu = None
        try:
            _lu = st.context.theme.type
        except Exception:
            pass
        if _lu is not None:
            st.session_state["_dernier_theme_navigateur_connu"] = _lu
        # Si _lu est toujours None : on ne memorise rien, on retentera
        # simplement au prochain rerun -- pas de valeur fausse verrouillee.
    _theme_navigateur = st.session_state.get("_dernier_theme_navigateur_connu")
    THEME = "Sombre" if _theme_navigateur == "dark" else "Clair"
    THEME_AUTO = True
else:
    THEME = _CHOIX_THEME
    THEME_AUTO = False

SOMBRE = (THEME == "Sombre")

# --- Palette -----------------------------------------------------------------
# Bleu et jaune sont les couleurs de l'entreprise : ils portent l'identité
# (bandeau, accents, année courante). Les autres teintes servent à distinguer
# les séries entre elles -- un dashboard entièrement bleu/jaune devient
# illisible dès qu'on affiche 4 produits ou 14 agences.
#
# Le thème sombre n'est pas un simple inversement : les teintes de série sont
# ÉCLAIRCIES et légèrement désaturées. Un bleu #1B5EA8 choisi pour contraster
# sur blanc devient presque noir sur un fond sombre. Chaque couleur a donc sa
# variante, calibrée pour rester lisible sur son propre fond.

# CHANGE le 17/10/2026 (v2) : couleurs alignees sur la charte LeaseCo,
# reprise de l'application LeaseCo Atlas -- bleu LeaseCo #015488, jaune LeaseCo #FCC101,
# bleu acier #6083AD, creme #FFEDBF. Les NOMS des couleurs ne changent pas :
# le reste du code (graphiques, cartes) n'a pas ete touche.
PALETTES = {
    "Clair": {
        # Structure
        "FOND":        "#F5F7FA",   # fond de page        (charte : papier)
        "SURFACE":     "#FFFFFF",   # cartes, graphiques  (charte : feuille)
        "SURFACE_2":   "#FFFFFF",   # onglet actif, expandeurs
        "BORDURE":     "#D2DCE6",   # traits, grilles     (charte : reglure)
        "TEXTE":       "#0B2E4F",   # texte courant       (charte : encre)
        "TEXTE_DOUX":  "#4D6178",   # texte secondaire    (charte : encre-2)
        "TEXTE_FORT":  "#013F66",   # titres, valeurs     (charte : marque fonce)
        # Séries
        "BLEU_NUIT":   "#013F66",
        "BLEU":        "#015488",   # bleu LeaseCo
        "BLEU_CLAIR":  "#8FB3DA",   # bleu acier eclairci (annee N-1)
        "JAUNE":       "#FCC101",   # jaune LeaseCo
        "AMBRE":       "#E8871E",
        "TEAL":        "#0E8A7D",
        "POURPRE":     "#6B4E9B",
        "ROUGE":       "#A3262A",
        "VERT":        "#2D6A4F",
        "ARDOISE":     "#4D6178",
        # Fonds de pastilles
        "PUCE_BON":    "#E3F1EA",
        "PUCE_MAUVAIS": "#F8E4E4",
        "PUCE_NEUTRE": "#E4EEF6",
        "BADGE_ARRETE": "#E4EEF6",
        "BADGE_LIVE":  "#E3F1EA",
        "BADGE_METIER": "#FFF4D1",  # creme LeaseCo
        "BADGE_METIER_TEXTE": "#8A5A00",
        # Controles de saisie
        "CHAMP":         "#FFFFFF",
        "BORDURE_CHAMP": "#9DB1C6",   # charte : reglure forte
        "SURVOL":        "#E4EEF6",   # charte : voile de la marque
        # Bandeau
        "BANDEAU": "linear-gradient(96deg, #013F66 0%, #015488 60%, #0B5F96 100%)",
    },
    "Sombre": {
        # Structure
        "FOND":        "#0A1828",
        "SURFACE":     "#10233A",
        "SURFACE_2":   "#13293F",
        "BORDURE":     "#22374F",
        "TEXTE":       "#E6EDF5",
        "TEXTE_DOUX":  "#A7B8CC",
        "TEXTE_FORT":  "#F4F7FB",
        # Séries -- éclaircies pour rester lisibles sur fond sombre
        "BLEU_NUIT":   "#92BCE5",
        "BLEU":        "#6FA4D8",
        "BLEU_CLAIR":  "#3A6690",
        "JAUNE":       "#FCC101",
        "AMBRE":       "#F09B4A",
        "TEAL":        "#2FB5A5",
        "POURPRE":     "#9B7FC9",
        "ROUGE":       "#F08A8D",
        "VERT":        "#6CC59A",
        "ARDOISE":     "#A7B8CC",
        # Fonds de pastilles
        "PUCE_BON":    "#16362A",
        "PUCE_MAUVAIS": "#3A1C20",
        "PUCE_NEUTRE": "#22374F",
        "BADGE_ARRETE": "#13314F",
        "BADGE_LIVE":  "#16362A",
        "BADGE_METIER": "#2E2610",
        "BADGE_METIER_TEXTE": "#FCC101",
        # Controles de saisie -- volontairement PLUS CLAIRS que la surface :
        # sur fond sombre, un controle se signale en s'eclaircissant.
        "CHAMP":         "#152B44",
        "BORDURE_CHAMP": "#3A5470",
        "SURVOL":        "#1B3858",
        # Bandeau
        "BANDEAU": "linear-gradient(96deg, #071423 0%, #0D2540 55%, #13314F 100%)",
    },
}

P = PALETTES[THEME]

# On expose chaque couleur comme variable de module : le reste du code
# (2 600 lignes, 50 graphiques) continue d'écrire BLEU ou JAUNE sans savoir
# qu'un thème existe. Un seul point de bascule, aucune réécriture.
FOND        = P["FOND"]
SURFACE     = P["SURFACE"]
SURFACE_2   = P["SURFACE_2"]
BORDURE     = P["BORDURE"]
TEXTE       = P["TEXTE"]
TEXTE_DOUX  = P["TEXTE_DOUX"]
TEXTE_FORT  = P["TEXTE_FORT"]
BLEU_NUIT   = P["BLEU_NUIT"]
BLEU        = P["BLEU"]
BLEU_CLAIR  = P["BLEU_CLAIR"]
JAUNE       = P["JAUNE"]
AMBRE       = P["AMBRE"]
TEAL        = P["TEAL"]
POURPRE     = P["POURPRE"]
ROUGE       = P["ROUGE"]
VERT        = P["VERT"]
ARDOISE     = P["ARDOISE"]

# GRIS_CLAIR reste le nom historique de la couleur de grille et de bordure.
CHAMP         = P["CHAMP"]
BORDURE_CHAMP = P["BORDURE_CHAMP"]
SURVOL        = P["SURVOL"]

# --- Palette de la barre laterale --------------------------------------------
# Elle SUIT le theme choisi : clair quand le tableau de bord est clair, sombre
# quand il est sombre. Ce n'est pas une simple recopie de la palette du
# contenu : le menu est une zone de navigation, il se decale d'un cran pour
# rester distinct de la zone de lecture.
#
# En clair : fond gris tres pale, champs blancs -> les controles ressortent
#            en s'ECLAIRCISSANT sur leur fond.
# En sombre : fond le plus fonce, champs plus clairs -> meme principe,
#            applique dans l'autre sens.
# --- Palette de la barre laterale --------------------------------------------
# CHANGE le 17/10/2026 (v2) : comme dans LeaseCo Atlas, la barre laterale est en
# BLEU LeaseCo PLEIN avec du texte blanc en clair, et bleu nuit en sombre. Les
# controles s'y detachent en s'eclaircissant d'un cran ; l'accent est le jaune.
NAV = {
    # CHANGE le 09/11/2026 (demande) : nouveau bleu, en degrade du bleu nuit
    # (haut) vers le bleu LeaseCo (bas), legerement translucide pour l'effet
    # verre ; champs et survols en voiles blancs plutot qu'en aplats.
    "FOND":       ("linear-gradient(180deg, rgba(5,14,27,.94) 0%, rgba(9,26,46,.92) 55%, rgba(12,36,64,.90) 100%)"
                   if SOMBRE else
                   "linear-gradient(180deg, rgba(8,37,66,.96) 0%, rgba(10,55,96,.94) 52%, rgba(13,76,128,.92) 100%)"),
    "SURFACE":    "rgba(255,255,255,.07)" if SOMBRE else "rgba(255,255,255,.09)",
    "CHAMP":      "rgba(255,255,255,.06)" if SOMBRE else "rgba(255,255,255,.10)",
    "SURVOL":     "rgba(255,255,255,.12)" if SOMBRE else "rgba(255,255,255,.17)",
    "BORDURE":    "rgba(255,255,255,.14)" if SOMBRE else "rgba(255,255,255,.24)",
    "TEXTE":      "#E6EDF5" if SOMBRE else "#FFFFFF",
    "TEXTE_DOUX": "#9FB3C8" if SOMBRE else "#C9DBEC",
    "TEXTE_FORT": "#FFFFFF",
    "ACCENT":     JAUNE,
    # Etiquettes (agences, produits) : BLEU depuis le 09/11/2026 (avant :
    # jaune LeaseCo), texte blanc.
    "TAG_FOND":   "#2C6FB7" if SOMBRE else "#2F80D8",
    "TAG_TEXTE":  "#FFFFFF",
}

# --- Effet verre (AJOUTE le 09/11/2026) ---------------------------------------
# Cartes, graphiques et onglets en « verre depoli » : fond translucide + flou
# de ce qui est derriere (backdrop-filter, gere par Edge et Chrome). Le fond
# de page porte de grands halos tres doux (bleu LeaseCo, jaune LeaseCo) : sans eux,
# le verre ne se verrait pas. Un navigateur ancien affiche simplement des
# cartes legerement transparentes : rien ne casse.
VERRE = {
    "FOND":    "rgba(16,35,58,.58)" if SOMBRE else "rgba(255,255,255,.66)",
    "BORD":    "rgba(255,255,255,.09)" if SOMBRE else "rgba(255,255,255,.85)",
    "TRAIT":   "rgba(146,188,229,.16)" if SOMBRE else "rgba(1,84,136,.10)",
    "OMBRE":   "0 8px 26px rgba(0,0,0,.28)" if SOMBRE else "0 8px 26px rgba(1,46,82,.08)",
    "OMBRE_SURVOL": "0 12px 32px rgba(0,0,0,.36)" if SOMBRE else "0 12px 32px rgba(1,46,82,.13)",
    "REFLET":  "inset 0 1px 0 rgba(255,255,255,.06)" if SOMBRE else "inset 0 1px 0 rgba(255,255,255,.9)",
    "FLOU":    "blur(16px) saturate(160%)",
    "PAGE": (
        "radial-gradient(1100px 620px at 88% -8%, rgba(111,164,216,.16), transparent 62%),"
        "radial-gradient(900px 560px at 6% 104%, rgba(252,193,1,.07), transparent 60%),"
        "radial-gradient(700px 480px at 45% 55%, rgba(47,181,165,.06), transparent 65%),"
        "linear-gradient(180deg, #0A1828 0%, #0C1D31 100%)"
        if SOMBRE else
        "radial-gradient(1100px 620px at 88% -8%, rgba(1,84,136,.16), transparent 62%),"
        "radial-gradient(900px 560px at 6% 104%, rgba(252,193,1,.13), transparent 60%),"
        "radial-gradient(700px 480px at 45% 55%, rgba(14,138,125,.06), transparent 65%),"
        "linear-gradient(180deg, #F3F6FA 0%, #EAF0F7 100%)"),
}

# --- Etiquettes de selection multiple (agences, produits, tableaux) ----------
#
# Ces couleurs ne se deduisent PAS mecaniquement de la palette. Une etiquette
# est un petit aplat colore portant du texte : elle doit se detacher de son
# fond ET rester lisible a l'interieur. Le meme bleu ne peut pas remplir les
# deux roles sur fond clair et sur fond sombre.
#
# Contrastes mesures (seuil WCAG AA pour du texte : 4,5:1) :
#
#   clair  aplat DENSE #0A2C5A + texte blanc
#          texte 13,8:1  |  etiquette detachee du menu 12,8:1
#
#   sombre aplat MOYEN #2F6BAA + texte blanc
#          texte  5,5:1  |  etiquette detachee du menu 3,3:1
#
# En sombre, le bleu doit rester assez fonce pour porter du blanc, mais
# assez clair pour se detacher du menu. La bordure claire compense le
# detachement, plus faible que sur fond clair.
TAG_FOND    = "#2F6BAA" if SOMBRE else "#015488"
TAG_TEXTE   = "#FFFFFF"
TAG_BORDURE = "#6BA3D8" if SOMBRE else "#015488"

# --- Menu deroulant ouvert ---------------------------------------------------
# En clair il s'ouvre en blanc pur, en sombre il s'eclaircit d'un cran par
# rapport a la surface pour se detacher de la page.
MENU_FOND  = "#16304B" if SOMBRE else "#FFFFFF"
OMBRE_MENU = ".50" if SOMBRE else ".14"

# Indication donnee au navigateur sur la nature du fond. Elle pilote ses
# propres elements : barres de defilement, menus natifs, champs de saisie
# automatique. Sans elle, un navigateur en mode sombre dessine des barres de
# defilement sombres sur notre theme clair, et inversement.
SCHEMA = "dark" if SOMBRE else "light"


GRIS_CLAIR  = BORDURE

# Couleur fixe par produit : la meme partout dans l'application.
# Un lecteur qui a compris "ambre = immobilier" sur l'onglet 1 n'a pas a
# le reapprendre sur l'onglet 5.
COULEUR_PRODUIT = {
    "Leasing Auto": BLEU,
    "Leasing Mobilier": TEAL,
    "Leasing Immobilier": AMBRE,
    "Global": BLEU_NUIT,
}

# Couleur par categorie de risque : degrade du vert (sain) au rouge (perte).
# Le degrade sombre est eclairci : un "#5B1A12" (brun tres fonce) devient
# invisible sur un fond #18222E. On garde la meme progression perceptive.
COULEUR_RISQUE = {
    "Clients en règle (0j)":            "#4CAF6E" if SOMBRE else "#1E8449",
    "Clients avec retard de 1 à 30 j":  "#8FC65C" if SOMBRE else "#7DB33F",
    "Clients avec retard de 31 à 60 j": JAUNE,
    "Clients avec retard de 61 à 90 j": "#F09B4A" if SOMBRE else "#E8871E",
    "Clients avec retard > 90 J":       "#E37E5E" if SOMBRE else "#D0562B",
    "Contentieux":                      ROUGE,
    "Write off":                        "#A85A4E" if SOMBRE else "#5B1A12",
}

PALETTE_SERIES = [BLEU, JAUNE, TEAL, AMBRE, POURPRE, BLEU_CLAIR,
                  ROUGE, ARDOISE, VERT, "#B8860B", "#2E86C1", "#8E44AD",
                  "#16A085", "#D35400"]

# --- Variables d'affichage renseignees plus bas -------------------------------
# Elles sont declarees ici avec une valeur d'attente pour que les fonctions
# definies avant la barre laterale (les badges, notamment) puissent y faire
# reference sans planter si elles etaient appelees trop tot.
MOIS_REF_GLOBAL = 1
ANNEE_N_GLOBAL = date.today().year
DATE_REPORTING_GLOBAL = date.today()
ARRETE_CMP = None
ARRETE_LLD = None

# --- Icones metier (SVG en ligne, sans emoji) --------------------------------
# Chaque icone est un trace vectoriel simple qui herite de la couleur du texte
# (stroke="currentColor"). Aucune image externe : l'application reste
# 100 % hors ligne, ce qui est indispensable en environnement bancaire ferme.
_SVG = {
    # Voiture -> Leasing Auto / LLD
    "auto": "M5 17h14M5 17a2 2 0 1 1-4 0 2 2 0 0 1 4 0Zm18 0a2 2 0 1 1-4 0 2 2 0 0 1 4 0Z"
            "M3 17v-4l2-5h14l2 5v4M6 8V5h12v3",
    # Caisse / colis -> Leasing Mobilier
    "mobilier": "M21 8v11a1 1 0 0 1-1 1H4a1 1 0 0 1-1-1V8M2 8h20l-2-4H4L2 8Zm8 4h4",
    # Immeuble -> Leasing Immobilier
    "immobilier": "M4 21V5a1 1 0 0 1 1-1h9a1 1 0 0 1 1 1v16M15 10h4a1 1 0 0 1 1 1v10"
                  "M2 21h20M7 8h2M7 12h2M7 16h2M11 8h1M11 12h1M11 16h1",
    # Fronton de banque -> perimetre / consolide
    "banque": "M3 10h18M4 10V21M20 10V21M8 10v11M16 10v11M2 21h20M12 3 2.5 8h19L12 3Z",
    # Courbe croissante -> approbations / production
    "courbe": "m3 17 6-6 4 4 8-8M15 7h6v6",
    # Document signe -> mises en force
    "contrat": "M8 3H6a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V9l-6-6H8Z"
               "M14 3v6h6M8 15c1.5-2 3-2 4 0s2.5 2 4 0",
    # Horloge -> stock en attente
    "attente": "M12 21a9 9 0 1 0 0-18 9 9 0 0 0 0 18ZM12 7v5l3 2",
    # Pieces -> encours / recouvrement
    "monnaie": "M12 8c4.97 0 9-1.34 9-3s-4.03-3-9-3-9 1.34-9 3 4.03 3 9 3Z"
               "M3 5v14c0 1.66 4.03 3 9 3s9-1.34 9-3V5M3 12c0 1.66 4.03 3 9 3s9-1.34 9-3",
    # Bouclier -> qualite / risque
    "risque": "M12 22s8-4 8-10V5l-8-3-8 3v7c0 6 8 10 8 10Zm-2.5-10.5 2 2 4-4",
    # Cible -> budget
    "budget": "M12 22a10 10 0 1 0 0-20 10 10 0 0 0 0 20Zm0-4a6 6 0 1 0 0-12 6 6 0 0 0 0 12Z"
              "M12 14a2 2 0 1 0 0-4 2 2 0 0 0 0 4Z",
    # Balance -> ratio / equilibre
    "balance": "M12 3v18M7 21h10M3 8l4-5 4 5M13 8l4-5 4 5M3 8a4 4 0 0 0 8 0M13 8a4 4 0 0 0 8 0",
    # Alerte -> contentieux
    "alerte": "M12 3 2 20h20L12 3Zm0 6v5m0 3v.5",
}


def icone(nom: str, taille: int = 22) -> str:
    """Renvoie le code SVG d'une icone metier, dimensionne."""
    trace = _SVG.get(nom, _SVG["banque"])
    return (
        f'<svg width="{taille}" height="{taille}" viewBox="0 0 24 24" fill="none" '
        f'stroke="currentColor" stroke-width="1.6" stroke-linecap="round" '
        f'stroke-linejoin="round"><path d="{trace}"/></svg>'
    )


# --- Logo LeaseCo (v2) -------------------------------------------------------------
# Le logo est integre dans la page (encodage base64) plutot que servi comme
# fichier : il s'affiche donc meme si le service des fichiers statiques
# n'est pas active. Lu une seule fois, puis garde en memoire.
@st.cache_resource
def _logo_base64() -> str:
    import base64
    chemin = _ICI / "LOGO.png"
    try:
        return base64.b64encode(chemin.read_bytes()).decode("ascii")
    except OSError:
        return ""


def logo(taille: int) -> str:
    """Balise image du logo LeaseCo (ou l'icone banque si le fichier manque)."""
    donnees = _logo_base64()
    if not donnees:
        return icone("banque", taille)
    return (f'<img src="data:image/png;base64,{donnees}" width="{taille}" '
            f'height="{taille}" alt="LeaseCo">')


# ==============================================================================
# 2. FEUILLE DE STYLE
# ==============================================================================
# Streamlit ne propose pas de theme "banque" : on injecte donc notre propre CSS.
# Objectif : chiffres alignes (chiffres tabulaires), aplats sobres, un seul
# accent jaune, pas d'ombres marquees -- une esthetique de note de direction.

st.markdown(f"""
<style>
  /* CORRIGE le 29/08/2026 : sans cette declaration, certains navigateurs
     (Edge, Chrome) appliquent LEUR PROPRE rendu sombre automatique aux
     champs de formulaire quand l'OS/navigateur est en mode sombre --
     meme si notre CSS gere deja tout explicitement. Resultat observe :
     un fond clair herite du navigateur avec un texte a peine lisible sur
     les listes deroulantes (Mois/Jour notamment), incoherent avec le
     reste de l'appli. "light dark" dit au navigateur "cette page gere
     ses deux themes elle-meme, n'improvise rien". */
  :root {{ color-scheme: {"dark" if SOMBRE else "light"}; }}

  /* --- Structure générale ------------------------------------------------ */
  .stApp {{ background: {FOND}; color: {TEXTE}; }}
  /* Pas de marge negative ici : elle recouvrirait le bouton de reouverture
     du menu, place en haut a gauche. On garde une bande fine, c'est le prix
     a payer pour que la barre laterale reste toujours rouvrable. */
  .block-container {{ padding-top: .6rem; padding-bottom: 3rem;
                      max-width: 1600px; }}

  /* En thème sombre, Streamlit garde ses textes noirs par défaut : on force
     la couleur sur les conteneurs de contenu, sinon labels et paragraphes
     deviennent illisibles. */
  .stApp, .stMarkdown, .stMarkdown p, .stMarkdown li, .stCaption,
  label, .stRadio label, .stCheckbox label, .stSelectbox label,
  .stMultiSelect label, .stSlider label, div[data-testid="stWidgetLabel"] p
  {{ color: {TEXTE}; }}
  .stApp h1, .stApp h2, .stApp h3, .stApp h4 {{ color: {TEXTE_FORT}; }}
  hr {{ border-color: {BORDURE}; }}
  code {{ background: {SURFACE_2}; color: {TEXTE}; padding: 1px 5px;
          border-radius: 3px; }}

  /* --- Bouton de déconnexion, en haut à droite ---------------------------- */
  /* Marge negative pour coller visuellement ce petit bouton au bandeau
     juste en dessous, plutot que de laisser un espace qui le ferait
     paraitre comme une section separee. */
  .barre-deconnexion {{ margin-bottom: -10px; }}
  /* CORRIGE le 29/08/2026 : plus de st.columns() cote Python pour pousser
     ce bouton a droite (ca reservait une large colonne invisible, donc un
     grand vide horizontal avant le bouton). ".stButton" est par defaut un
     bloc qui prend toute la largeur disponible -- "width: fit-content"
     le retrecit a la largeur reelle du bouton, "margin-left: auto" pousse
     ce bloc retreci vers la droite. Resultat : plus aucun espace reserve
     au-dela de la largeur du bouton lui-meme. */
  .barre-deconnexion + div .stButton {{
      width: fit-content !important; margin-left: auto !important;
  }}
  .barre-deconnexion + div .stButton > button {{
      padding: 2px 14px !important; font-size: .78rem !important;
      font-weight: 600 !important; min-height: 0 !important;
      background: transparent !important; border: 1px solid {BORDURE_CHAMP} !important;
      color: {TEXTE_DOUX} !important;
      white-space: nowrap !important; width: fit-content !important;
  }}
  .barre-deconnexion + div .stButton > button:hover {{
      border-color: {JAUNE} !important; color: {TEXTE_FORT} !important;
  }}

  /* --- Bandeau d'en-tête -------------------------------------------------- */
  .bandeau {{
      background: {P["BANDEAU"]};
      border-radius: 3px; padding: 20px 26px; margin-bottom: 18px;
      border-left: 5px solid {JAUNE}; color: #FFFFFF;
      display: flex; justify-content: space-between; align-items: center;
      flex-wrap: wrap; gap: 14px;
  }}
  .bandeau-titre {{ font-size: 1.55rem; font-weight: 700; letter-spacing: .3px;
                    margin: 0; color: #FFFFFF; }}
  .bandeau-sous {{ font-size: .82rem; opacity: .82; margin-top: 4px;
                   letter-spacing: .5px; text-transform: uppercase; }}
  .bandeau-droite {{ text-align: right; font-size: .78rem; opacity: .9;
                     line-height: 1.7; }}
  .bandeau-perimetre {{
      display: inline-block; background: {JAUNE}; color: #0A2C5A;
      font-weight: 700; font-size: .8rem; padding: 3px 12px; border-radius: 3px;
      letter-spacing: .4px;
  }}
  .bandeau-metier {{ font-size: .72rem; opacity: .75; margin-top: 3px;
                     letter-spacing: .3px; }}

  /* --- Cartes indicateurs ------------------------------------------------- */
  .kpi {{
      background: {SURFACE}; border: 1px solid {BORDURE}; border-radius: 3px;
      border-left: 4px solid var(--accent, {BLEU});
      padding: 13px 15px; height: 100%;
      display: flex; gap: 12px; align-items: flex-start;
  }}
  .kpi-icone {{ color: var(--accent, {BLEU}); flex-shrink: 0; margin-top: 3px;
                opacity: .9; }}
  .kpi-titre {{ font-size: .70rem; text-transform: uppercase; letter-spacing: .6px;
                color: {TEXTE_DOUX}; font-weight: 600; line-height: 1.35; }}
  .kpi-valeur {{ font-size: 1.42rem; font-weight: 700; color: {TEXTE_FORT};
                 margin: 3px 0 2px; font-variant-numeric: tabular-nums; }}
  .kpi-pied {{ font-size: .74rem; color: {TEXTE_DOUX};
               font-variant-numeric: tabular-nums; }}
  .chip {{ font-weight: 700; padding: 1px 6px; border-radius: 3px;
           margin-right: 5px; font-size: .74rem; }}
  .chip-bon {{ background: {P["PUCE_BON"]}; color: {VERT}; }}
  .chip-mauvais {{ background: {P["PUCE_MAUVAIS"]}; color: {ROUGE}; }}
  .chip-neutre {{ background: {P["PUCE_NEUTRE"]}; color: {TEXTE_DOUX}; }}

  /* --- Titres de section -------------------------------------------------- */
  .section {{
      display: flex; align-items: center; gap: 9px; color: {TEXTE_FORT};
      font-size: 1.02rem; font-weight: 700; letter-spacing: .2px;
      margin: 22px 0 4px; padding-bottom: 7px;
      border-bottom: 2px solid {BORDURE};
  }}
  .section svg {{ color: {JAUNE}; }}
  .section-note {{ font-size: .76rem; color: {TEXTE_DOUX}; font-weight: 400;
                   margin: -2px 0 10px; }}

  /* --- Onglets ------------------------------------------------------------ */
  /* POINT CRITIQUE. Le libellé d'un onglet n'est pas un texte direct : il est
     enveloppé dans un <p> auquel Streamlit applique SA propre couleur de
     thème. Colorer le bouton ne suffit donc pas — le <p> gardait la couleur
     héritée du navigateur, et les onglets devenaient invisibles quand le
     poste était en mode sombre et le tableau de bord en clair.
     On cible donc explicitement le texte interne. */
  .stTabs [data-baseweb="tab-list"], .stTabs [role="tablist"] {{
      gap: 4px; border-bottom: 2px solid {BORDURE}; background: transparent;
  }}
  .stTabs [data-baseweb="tab"], .stTabs [role="tab"] {{
      height: 42px; padding: 0 16px; background: {SURFACE};
      font-size: .84rem; font-weight: 600;
      color: {TEXTE_DOUX} !important;
      border-radius: 3px 3px 0 0;
      border: 1.5px solid {BORDURE_CHAMP}; border-bottom: none;
      cursor: pointer !important;
      transition: background .12s ease, color .12s ease, box-shadow .12s ease;
  }}
  .stTabs [data-baseweb="tab"] p,
  .stTabs [data-baseweb="tab"] div,
  .stTabs [data-baseweb="tab"] span,
  .stTabs [role="tab"] p,
  .stTabs [role="tab"] div,
  .stTabs [role="tab"] span {{
      color: {TEXTE_DOUX} !important;
      font-size: .84rem !important; font-weight: 600 !important;
      cursor: pointer !important;
  }}
  /* Survol plus marque qu'avant (fond + texte + legere ombre, pas juste
     le texte) -- demande du metier : les onglets ne paraissaient pas
     assez cliquables. NOUVEAU (29/08/2026) : [role="tab"] ajoute en
     parallele de data-baseweb, au cas ou ce widget aurait lui aussi
     migre vers React Aria (voir la note sur les listes deroulantes,
     meme phenomene constate sur Streamlit 1.60). */
  .stTabs [data-baseweb="tab"]:hover,
  .stTabs [role="tab"]:hover {{
      background: {SURVOL} !important;
      box-shadow: 0 -2px 6px rgba(0,0,0,.10);
  }}
  .stTabs [data-baseweb="tab"]:hover p,
  .stTabs [data-baseweb="tab"]:hover div,
  .stTabs [data-baseweb="tab"]:hover span,
  .stTabs [role="tab"]:hover p,
  .stTabs [role="tab"]:hover div,
  .stTabs [role="tab"]:hover span {{ color: {TEXTE_FORT} !important; }}
  .stTabs [aria-selected="true"] {{
      background: {SURFACE_2} !important;
      border-bottom: 3px solid {JAUNE};
      border-color: {JAUNE};
  }}
  .stTabs [aria-selected="true"] p,
  .stTabs [aria-selected="true"] div,
  .stTabs [aria-selected="true"] span {{
      color: {TEXTE_FORT} !important; font-weight: 700 !important;
  }}
  /* Le trait de soulignement mobile de Streamlit ferait doublon. */
  .stTabs [data-baseweb="tab-highlight"],
  .stTabs [data-baseweb="tab-border"] {{ background: transparent !important; }}

  /* --- Barre latérale ------------------------------------------------------ */
  /* Zone de navigation. Elle suit le thème, en se décalant d'un cran par
     rapport à la zone de lecture pour rester distincte. */
  section[data-testid="stSidebar"] {{
      background: {NAV["FOND"]} !important;
      border-right: 1px solid {NAV["BORDURE"]};
  }}
  section[data-testid="stSidebar"] > div {{ background: transparent !important; }}
  section[data-testid="stSidebar"] *,
  section[data-testid="stSidebar"] p,
  section[data-testid="stSidebar"] label,
  section[data-testid="stSidebar"] span,
  section[data-testid="stSidebar"] div[data-testid="stWidgetLabel"] p,
  section[data-testid="stSidebar"] .stCaption {{
      color: {NAV["TEXTE"]} !important;
  }}
  section[data-testid="stSidebar"] .stMarkdown h3 {{
      font-size: .74rem; text-transform: uppercase; letter-spacing: .8px;
      color: {NAV["TEXTE_FORT"]} !important;
      border-bottom: 2px solid {NAV["ACCENT"]};
      padding-bottom: 5px; margin-top: 14px;
  }}
  section[data-testid="stSidebar"] small,
  section[data-testid="stSidebar"] div[data-testid="stCaptionContainer"] p {{
      color: {NAV["TEXTE_DOUX"]} !important;
  }}
  section[data-testid="stSidebar"] hr {{ border-color: {NAV["BORDURE"]}; }}

  /* Listes déroulantes du menu -- « Entité analysée », « Mois », « Jour »... */
  section[data-testid="stSidebar"] div[data-baseweb="select"] > div,
  section[data-testid="stSidebar"] div[data-baseweb="input"] > div,
  section[data-testid="stSidebar"] div[data-baseweb="base-input"] {{
      background: {NAV["CHAMP"]} !important;
      color: {NAV["TEXTE"]} !important;
      border: 1.5px solid {NAV["BORDURE"]} !important;
      cursor: pointer !important;
  }}
  /* Le champ de saisie interne d'une liste à sélection multiple sert à
     filtrer les options. Lui donner un fond opaque et une bordure le faisait
     passer PAR-DESSUS la première étiquette, qui apparaissait tronquée sur
     un rectangle blanc. Il doit rester transparent et sans largeur propre. */
  section[data-testid="stSidebar"] div[data-baseweb="select"] input,
  div[data-baseweb="select"] input {{
      background: transparent !important;
      border: none !important; box-shadow: none !important;
      min-width: 2px !important; flex: 0 1 auto !important;
  }}
  /* Seuls les vrais champs texte gardent un fond plein. */
  section[data-testid="stSidebar"] .stTextInput input,
  section[data-testid="stSidebar"] .stNumberInput input {{
      background: {NAV["CHAMP"]} !important;
      color: {NAV["TEXTE"]} !important;
      border: 1px solid {NAV["BORDURE"]} !important;
  }}
  /* Les étiquettes doivent rester au-dessus, jamais recouvertes. */
  span[data-baseweb="tag"] {{ z-index: 1; }}
  section[data-testid="stSidebar"] div[data-baseweb="select"] svg {{
      fill: {NAV["ACCENT"]} !important; opacity: .85;
  }}
  section[data-testid="stSidebar"] div[data-baseweb="select"] > div:hover {{
      border-color: {NAV["ACCENT"]} !important;
      box-shadow: 0 1px 6px rgba(0,0,0,.18);
  }}

  /* Étiquettes de sélection multiple (agences, produits, tableaux) */
  /* Étiquettes de sélection multiple.
     Le libellé est un élément IMBRIQUÉ dans l'étiquette : la règle générale
     de couleur du menu (« tout le texte en {NAV["TEXTE"]} ») l'emportait sur
     lui, et le texte restait sombre sur fond bleu en thème clair. On cible
     donc explicitement les descendants. */
  section[data-testid="stSidebar"] span[data-baseweb="tag"],
  section[data-testid="stSidebar"] span[data-baseweb="tag"] *,
  section[data-testid="stSidebar"] span[data-baseweb="tag"] span,
  section[data-testid="stSidebar"] span[data-baseweb="tag"] div {{
      color: {NAV["TAG_TEXTE"]} !important;
  }}
  section[data-testid="stSidebar"] span[data-baseweb="tag"] {{
      background: {NAV["TAG_FOND"]} !important;
      border: 1px solid {NAV["TAG_FOND"]} !important; font-weight: 600;
  }}
  section[data-testid="stSidebar"] span[data-baseweb="tag"] svg,
  section[data-testid="stSidebar"] span[data-baseweb="tag"] path {{
      fill: {NAV["TAG_TEXTE"]} !important; stroke: {NAV["TAG_TEXTE"]} !important;
  }}
  /* La croix de suppression, mieux détachée du fond de l'étiquette */
  section[data-testid="stSidebar"] span[data-baseweb="tag"] [role="presentation"] {{
      background: rgba(255,255,255,.20) !important; border-radius: 3px;
  }}

  /* Bouton « Se déconnecter » : c'était le moins visible de tous. */
  section[data-testid="stSidebar"] .stButton > button {{
      background: {NAV["CHAMP"]} !important;
      color: {NAV["TEXTE"]} !important;
      border: 1px solid {NAV["BORDURE"]} !important;
      font-weight: 600;
  }}
  section[data-testid="stSidebar"] .stButton > button:hover {{
      background: {NAV["SURVOL"]} !important;
      border-color: {NAV["ACCENT"]} !important;
      color: {NAV["TEXTE_FORT"]} !important;
  }}

  /* Boutons radio et interrupteurs du menu */
  section[data-testid="stSidebar"] div[data-baseweb="radio"] div,
  section[data-testid="stSidebar"] div[data-testid="stToggle"] span {{
      color: {NAV["TEXTE"]} !important;
  }}
  section[data-testid="stSidebar"] div[role="slider"] {{
      background: {NAV["ACCENT"]} !important;
      border-color: {NAV["ACCENT"]} !important;
  }}

  /* --- Champs de saisie et contrôles -------------------------------------- */
  /* Streamlit habille ses widgets avec BaseWeb, dont les couleurs par défaut
     supposent un fond clair. En thème sombre, il faut reprendre chaque
     élément : sans cela, les listes déroulantes et les boutons se fondent
     dans le fond et deviennent invisibles. */

  /* Listes déroulantes et champs texte */
  div[data-baseweb="select"] > div,
  div[data-baseweb="input"] > div,
  div[data-baseweb="base-input"],
  .stTextInput input, .stNumberInput input, .stDateInput input {{
      background: {CHAMP} !important; color: {TEXTE} !important;
      border: 1.5px solid {BORDURE_CHAMP} !important;
      cursor: pointer !important;
  }}
  /* Voir la note dans la barre latérale : le champ de filtre interne d'une
     liste à sélection multiple doit rester transparent. */
  div[data-baseweb="select"] input {{
      background: transparent !important; border: none !important;
      min-width: 2px !important;
  }}
  /* La valeur sélectionnée et le curseur de saisie */
  div[data-baseweb="select"] div[data-baseweb="base-input"] > div,
  div[data-baseweb="select"] span,
  div[data-baseweb="select"] input {{ color: {TEXTE} !important; }}
  /* Le chevron d'ouverture -- plus marqué qu'avant (demande du métier :
     les listes déroulantes ne se distinguaient pas assez d'un champ de
     texte normal). */
  div[data-baseweb="select"] svg {{
      fill: {JAUNE} !important; opacity: .85;
  }}
  /* Survol et focus : liseré jaune plus épais, legere ombre portee --
     signale sans ambiguite qu'il y a quelque chose a cliquer/ouvrir. */
  div[data-baseweb="select"] > div:hover,
  .stTextInput input:hover {{
      border-color: {JAUNE} !important;
      box-shadow: 0 1px 6px rgba(0,0,0,.12);
  }}

  /* --- NOUVEAU (29/08/2026) : Streamlit 1.60 a migre st.selectbox de
     BaseWeb vers React Aria -- l'attribut data-baseweb="select" n'existe
     PLUS sur ce widget dans cette version, d'ou l'echec de toutes les
     regles ci-dessus pour lui (elles restent utiles pour d'autres widgets,
     comme le multiselect, qui semble etre reste sur BaseWeb). Cible ici
     sur role="combobox" et [data-rac], des attributs ARIA/React Aria
     stables -- PAS les classes "st-emotion-cache-XXXXX" generees, qui
     changent de hash a chaque build et ne doivent jamais etre ciblees
     directement. */
  input[role="combobox"][data-rac] {{
      background: {CHAMP} !important; color: {TEXTE} !important;
      border: 1.5px solid {BORDURE_CHAMP} !important;
      border-radius: 3px !important;
      cursor: pointer !important;
      padding: 6px 32px 6px 10px !important;
      opacity: 1 !important;
      -webkit-text-fill-color: {TEXTE} !important;
  }}
  input[role="combobox"][data-rac]:hover {{
      border-color: {JAUNE} !important;
      box-shadow: 0 1px 6px rgba(0,0,0,.12);
  }}
  input[role="combobox"][data-rac]::placeholder {{
      color: {TEXTE_DOUX} !important; opacity: .8 !important;
  }}
  /* Le conteneur direct du champ (chevron, cadre visuel) : on remonte au
     parent avec :has(), supporte par les navigateurs recents (Edge/Chrome
     actuels). */
  div:has(> input[role="combobox"][data-rac]) {{
      background: {CHAMP} !important;
      border-radius: 3px !important;
  }}
  div:has(> input[role="combobox"][data-rac]) svg {{
      fill: {JAUNE} !important; opacity: .85;
  }}

  section[data-testid="stSidebar"] input[role="combobox"][data-rac] {{
      background: {NAV["CHAMP"]} !important; color: {NAV["TEXTE"]} !important;
      border-color: {NAV["BORDURE"]} !important;
      -webkit-text-fill-color: {NAV["TEXTE"]} !important;
  }}
  section[data-testid="stSidebar"] input[role="combobox"][data-rac]:hover {{
      border-color: {NAV["ACCENT"]} !important;
  }}
  section[data-testid="stSidebar"] div:has(> input[role="combobox"][data-rac]) {{
      background: {NAV["CHAMP"]} !important;
  }}
  section[data-testid="stSidebar"] div:has(> input[role="combobox"][data-rac]) svg {{
      fill: {NAV["ACCENT"]} !important;
  }}

  /* --- Menu déroulant ouvert ---------------------------------------------- */
  /* Attention : ce menu n'est PAS rendu à l'intérieur de la barre latérale.
     Streamlit le place à la racine de la page pour qu'il puisse déborder de
     son conteneur. Les règles portant sur la barre latérale ne l'atteignent
     donc jamais : il faut le styler globalement, ce qui explique qu'il soit
     resté illisible en thème sombre. */
  div[data-baseweb="popover"],
  div[data-baseweb="popover"] > div,
  div[data-baseweb="popover"] > div > div,
  ul[data-baseweb="menu"], div[data-baseweb="menu"],
  [role="listbox"] {{
      background: {MENU_FOND} !important;
      border: 1px solid {BORDURE_CHAMP} !important;
      box-shadow: 0 6px 18px rgba(0,0,0,{OMBRE_MENU}) !important;
  }}
  div[data-baseweb="popover"] *,
  ul[data-baseweb="menu"] *, [role="listbox"] * {{
      color: {TEXTE} !important;
  }}
  [role="option"] {{
      background: transparent !important; color: {TEXTE} !important;
      cursor: pointer !important;
  }}
  /* AJOUTE le 09/11/2026 : la liste elle-meme (et la ligne « Select all »
     des choix multiples) prenait le fond du theme Streamlit -- blanc quand
     le theme sombre est choisi dans l'application -- avec un texte clair :
     illisible (ecran des acces, « Rôle(s) à donner »). */
  div[data-baseweb="popover"] ul,
  [data-testid="stSelectboxVirtualDropdown"] {{
      background: {MENU_FOND} !important;
  }}
  div[data-baseweb="popover"] ul li,
  div[data-baseweb="popover"] ul li > div {{
      background-color: transparent !important;
  }}
  [role="option"]:hover,
  [role="option"][aria-selected="true"],
  [role="option"][data-selected="true"],
  [role="option"][data-focused="true"] {{
      background: {SURVOL} !important;
  }}
  [role="option"]:hover *,
  [role="option"][aria-selected="true"] *,
  [role="option"][data-selected="true"] *,
  [role="option"][data-focused="true"] * {{
      color: {TEXTE_FORT} !important;
  }}
  /* NOUVEAU (29/08/2026) : le popup React Aria (voir la note plus haut sur
     input[role="combobox"]) semble se rendre en dehors de toute classe
     BaseWeb -- [role="listbox"]/[role="option"] ci-dessus couvrent deja
     ce cas puisqu'ils ne restreignent plus la balise. On force en plus un
     fond opaque sur le premier parent direct, au cas ou le fond blanc
     viendrait d'un conteneur intermediaire non capte par les regles
     ci-dessus. */
  body > div:has([role="listbox"]) {{
      background: {MENU_FOND} !important;
  }}

  /* Étiquettes de sélection multiple (les agences, les produits) */
  span[data-baseweb="tag"], span[data-baseweb="tag"] * {{
      color: {TAG_TEXTE} !important;
  }}
  span[data-baseweb="tag"] {{
      background: {TAG_FOND} !important; border: none !important;
      font-weight: 600;
  }}
  span[data-baseweb="tag"] svg, span[data-baseweb="tag"] path {{
      fill: {TAG_TEXTE} !important; stroke: {TAG_TEXTE} !important;
  }}

  /* Boutons : le bouton « Se déconnecter » était le plus difficile à voir,
     Streamlit lui donnant un fond transparent et une bordure très pâle. */
  .stButton > button, .stDownloadButton > button, .stFormSubmitButton > button {{
      background: {CHAMP} !important; color: {TEXTE} !important;
      border: 1px solid {BORDURE_CHAMP} !important; font-weight: 600;
  }}
  .stButton > button:hover, .stDownloadButton > button:hover,
  .stFormSubmitButton > button:hover {{
      border-color: {JAUNE} !important; color: {TEXTE_FORT} !important;
      background: {SURVOL} !important;
  }}
  /* CHANGE le 17/10/2026 (v2, charte LeaseCo Atlas) : bouton principal en BLEU
     LeaseCo, boutons de telechargement en JAUNE LeaseCo avec texte bleu nuit. */
  .stButton > button[kind="primary"],
  .stFormSubmitButton > button[kind="primary"],
  .stFormSubmitButton > button[kind="primaryFormSubmit"] {{
      background: {BLEU} !important; color: {"#0A1828" if SOMBRE else "#FFFFFF"} !important;
      border: 1px solid {BLEU} !important; font-weight: 700;
  }}
  .stButton > button[kind="primary"] p,
  .stFormSubmitButton > button[kind="primary"] p,
  .stFormSubmitButton > button[kind="primaryFormSubmit"] p,
  .stFormSubmitButton > button[kind="primaryFormSubmit"] span {{
      color: {"#0A1828" if SOMBRE else "#FFFFFF"} !important;
  }}
  .stButton > button[kind="primary"]:hover,
  .stFormSubmitButton > button[kind="primary"]:hover,
  .stFormSubmitButton > button[kind="primaryFormSubmit"]:hover {{
      background: {"#92BCE5" if SOMBRE else "#013F66"} !important;
      border-color: {"#92BCE5" if SOMBRE else "#013F66"} !important;
  }}
  .stDownloadButton > button {{
      background: {JAUNE} !important; color: #0B2E4F !important;
      border: 1px solid {JAUNE} !important; font-weight: 700;
  }}
  .stDownloadButton > button p {{ color: #0B2E4F !important; }}
  .stDownloadButton > button:hover {{
      background: {JAUNE} !important; border-color: {JAUNE} !important;
      color: #0B2E4F !important; filter: brightness(.94);
  }}
  .stButton > button:disabled, .stFormSubmitButton > button:disabled {{
      opacity: .45 !important;
  }}

  /* Cases à cocher et interrupteurs */
  div[data-testid="stCheckbox"] label span,
  div[data-testid="stToggle"] label span {{ color: {TEXTE} !important; }}

  /* Dépôt de fichier */
  section[data-testid="stFileUploaderDropzone"] {{
      background: {CHAMP} !important; border: 1px dashed {BORDURE_CHAMP} !important;
      color: {TEXTE} !important;
  }}
  section[data-testid="stFileUploaderDropzone"] span,
  section[data-testid="stFileUploaderDropzone"] small {{ color: {TEXTE_DOUX} !important; }}
  div[data-testid="stExpander"] {{ border: 1px solid {BORDURE};
                                   border-radius: 3px; background: {SURFACE}; }}
  div[data-testid="stExpander"] summary {{ color: {TEXTE_FORT}; }}
  div[data-testid="stDataFrame"] {{ border: 1px solid {BORDURE};
                                    border-radius: 3px; }}

  /* --- Barre supérieure de Streamlit -------------------------------------- */
  /* On neutralise le bandeau natif (bouton Deploy, menu, barre de progression
     colorée) : il chevauchait le bandeau du reporting et n'a aucune utilité
     pour un utilisateur métier, l'application n'étant pas déployée depuis
     l'interface.

     MAIS on ne le supprime plus : il contient le bouton qui rouvre la barre
     latérale. En le masquant entièrement, un utilisateur qui refermait le
     menu n'avait plus aucun moyen de le rouvrir sans recharger la page.
     On rend donc l'en-tête transparent et sans hauteur, tout en gardant ses
     commandes cliquables. */
  /* On garde l'en-tete AFFICHE, simplement transparent.
     Le forcer a une hauteur nulle rognait son contenu : le bouton de
     reouverture du menu devenait inatteignable, et une barre laterale
     refermee ne pouvait plus etre rouverte sans recharger la page.
     On se contente donc de le rendre invisible, sans le supprimer. */
  header[data-testid="stHeader"] {{
      background: transparent !important;
      box-shadow: none !important;
      overflow: visible !important;
  }}

  /* On ne masque PLUS la barre d'outils entière : selon la version de
     Streamlit, le bouton de réouverture de la barre latérale y est logé.
     La masquer emportait ce bouton avec elle, et une barre refermée ne
     pouvait plus être rouverte. On ne retire donc que les éléments dont on
     est certain qu'ils ne servent pas ici. */
  div[data-testid="stDecoration"] {{ display: none !important; }}
  div[data-testid="stStatusWidget"] {{ display: none !important; }}
  .stAppDeployButton, .stActionButton {{ display: none !important; }}
  div[data-testid="stMainMenu"], #MainMenu {{ display: none !important; }}
  footer {{ visibility: hidden; display: none; }}
  div[data-testid="stToolbar"] {{ background: transparent !important; }}
  div[data-testid="stAppViewContainer"] > .main {{ padding-top: 0 !important; }}

  /* --- Bouton de réouverture du menu -------------------------------------- */
  /* On ne le REPOSITIONNE pas : Streamlit le place correctement de lui-même
     dès lors que l'en-tête n'est plus masqué. On se contente de garantir sa
     visibilité et de l'habiller aux couleurs du thème.

     Les deux identifiants correspondent à des versions différentes de
     Streamlit ; les traiter tous les deux évite d'avoir à figer la version. */
  [data-testid="stSidebarCollapsedControl"],
  [data-testid="collapsedControl"] {{
      display: flex !important; visibility: visible !important;
      opacity: 1 !important; pointer-events: auto !important;
      z-index: 999990 !important;
      background: {NAV["CHAMP"]} !important;
      border: 1px solid {NAV["BORDURE"]} !important;
      border-radius: 3px !important;
  }}
  [data-testid="stSidebarCollapsedControl"]:hover,
  [data-testid="collapsedControl"]:hover {{
      border-color: {NAV["ACCENT"]} !important;
      background: {NAV["SURVOL"]} !important;
  }}
  [data-testid="stSidebarCollapsedControl"] svg,
  [data-testid="collapsedControl"] svg {{
      fill: {NAV["TEXTE"]} !important; color: {NAV["TEXTE"]} !important;
  }}

  /* Bouton de fermeture, à l'intérieur du menu : visible sur fond sombre */
  [data-testid="stSidebarCollapseButton"] svg,
  section[data-testid="stSidebar"] button[kind="header"] svg {{
      fill: {NAV["TEXTE_DOUX"]} !important; color: {NAV["TEXTE_DOUX"]} !important;
  }}
  [data-testid="stSidebarCollapseButton"]:hover svg {{
      fill: {NAV["ACCENT"]} !important;
  }}

  /* --- Badges de fraîcheur ------------------------------------------------ */
  .badge {{
      display: inline-flex; align-items: center; gap: 5px;
      font-size: .66rem; font-weight: 700; letter-spacing: .4px;
      text-transform: uppercase; padding: 2px 8px; border-radius: 3px;
      margin-left: 10px; vertical-align: middle;
  }}
  .badge-arrete {{ background: {P["BADGE_ARRETE"]}; color: {TEXTE_FORT}; }}
  .badge-live {{ background: {P["BADGE_LIVE"]}; color: {VERT}; }}
  .badge-metier {{ background: {P["BADGE_METIER"]};
                   color: {P["BADGE_METIER_TEXTE"]}; }}
  .badge-indispo {{ background: {P["PUCE_NEUTRE"]}; color: {TEXTE_DOUX}; }}

  /* --- Encart d'alimentation ---------------------------------------------- */
  .encart {{
      background: {SURFACE}; border: 1px solid {BORDURE};
      border-left: 4px solid {JAUNE}; border-radius: 3px;
      padding: 14px 18px; margin-bottom: 14px;
  }}
  .encart-titre {{ font-weight: 700; color: {TEXTE_FORT}; font-size: .95rem;
                   margin-bottom: 4px; }}
  .encart-texte {{ font-size: .82rem; color: {TEXTE_DOUX}; line-height: 1.55; }}

  /* --- Écran de connexion (v2, charte LeaseCo Atlas) --------------------------
     Grand logo et nom de l'application, puis une carte blanche de 420 px
     au plus, bordee, avec un liseré jaune LeaseCo en haut. */
  .connexion-tete {{ max-width: 420px; margin: 7vh auto 1.2rem; }}
  .connexion-tete .marque {{ margin: 0; }}
  .connexion-tete .marque img {{ width: 64px; height: 64px; }}
  .connexion-tete .marque-titre {{ color: {TEXTE_FORT}; font-size: 2rem; }}
  .connexion-tete .marque-sous {{ color: {TEXTE_DOUX}; font-size: .95rem; }}
  .st-key-connexion {{
      max-width: 420px; margin: 0 auto; background: {SURFACE};
      border: 1px solid {BORDURE}; border-top: 4px solid {JAUNE};
      border-radius: 3px; padding: 1.1rem 1.3rem 1.2rem;
  }}
  .st-key-connexion [data-testid="stForm"] {{ border: 0; padding: 0; }}
  .connexion-texte {{ margin: 0 0 .4rem; color: {TEXTE_DOUX}; font-size: .92rem; }}
  .connexion-pied {{ font-size: .72rem; color: {TEXTE_DOUX}; text-align: center;
                     margin: 18px auto 0; max-width: 420px; line-height: 1.6; }}

  /* ==========================================================================
     NEUTRALISATION DU THEME DU NAVIGATEUR
     ==========================================================================
     Streamlit habille ses composants selon le theme du poste (clair ou
     sombre sous Windows). Ses couleurs de texte se superposaient donc a
     notre palette de facon imprevisible : sur un poste en mode sombre, les
     libelles restaient pales et disparaissaient sur nos fonds clairs.

     Les regles ci-dessous reprennent la main sur chaque composant qui porte
     du texte, pour que l'apparence ne depende QUE du selecteur de theme de
     l'application. Elles font doublon avec .streamlit/config.toml, et c'est
     voulu : le fichier de configuration peut etre oublie lors d'un
     deploiement, ces regles restent alors la seule garantie. */

  /* Indique au navigateur la nature du fond, pour ses propres controles
     (barres de defilement, menus natifs, saisie automatique). */
  .stApp {{ color-scheme: {SCHEMA}; }}

  /* Messages d'information, d'alerte, de succes et d'erreur */
  div[data-testid="stAlert"], div[data-testid="stNotification"] {{
      background: {SURFACE_2} !important;
      border: 1px solid {BORDURE} !important;
      color: {TEXTE} !important;
  }}
  div[data-testid="stAlert"] p, div[data-testid="stAlert"] div,
  div[data-testid="stAlert"] li, div[data-testid="stAlert"] strong {{
      color: {TEXTE} !important;
  }}

  /* Titres, paragraphes et listes de la zone de contenu */
  div[data-testid="stMain"] p, div[data-testid="stMain"] li,
  div[data-testid="stMain"] label, div[data-testid="stMain"] span,
  div[data-testid="stMarkdownContainer"] p,
  div[data-testid="stMarkdownContainer"] li {{
      color: {TEXTE};
  }}
  div[data-testid="stMain"] h1, div[data-testid="stMain"] h2,
  div[data-testid="stMain"] h3, div[data-testid="stMain"] h4,
  div[data-testid="stMarkdownContainer"] h1,
  div[data-testid="stMarkdownContainer"] h2,
  div[data-testid="stMarkdownContainer"] h3 {{
      color: {TEXTE_FORT} !important;
  }}
  div[data-testid="stCaptionContainer"] p, .stCaption, small {{
      color: {TEXTE_DOUX} !important;
  }}

  /* Tableaux de donnees.
     Ils sont dessines sur un canevas, hors de portee du CSS classique.
     Streamlit expose heureusement des variables dediees : ce sont elles
     qu'il faut redefinir pour que le tableau suive le theme. */
  div[data-testid="stDataFrame"], div[data-testid="stDataFrameResizable"] {{
      --gdg-bg-cell: {SURFACE};
      --gdg-bg-cell-medium: {SURFACE_2};
      --gdg-bg-header: {SURFACE_2};
      --gdg-bg-header-hovered: {SURVOL};
      --gdg-bg-header-has-focus: {SURVOL};
      --gdg-bg-icon-header: {SURFACE_2};
      --gdg-bg-bubble: {SURFACE_2};
      --gdg-bg-bubble-selected: {SURVOL};
      --gdg-bg-search-result: {SURVOL};
      --gdg-bg-group-header: {SURFACE_2};
      --gdg-bg-group-header-hovered: {SURVOL};
      --gdg-text-dark: {TEXTE};
      --gdg-text-medium: {TEXTE_DOUX};
      --gdg-text-light: {TEXTE_DOUX};
      --gdg-text-header: {TEXTE_FORT};
      --gdg-text-header-selected: {TEXTE_FORT};
      --gdg-text-group-header: {TEXTE_FORT};
      --gdg-text-bubble: {TEXTE};
      --gdg-fg-icon-header: {TEXTE_DOUX};
      --gdg-border-color: {BORDURE};
      --gdg-horizontal-border-color: {BORDURE};
      --gdg-header-bottom-border-color: {BORDURE};
      --gdg-drilldown-border: {BORDURE};
      --gdg-accent-color: {BLEU};
      --gdg-accent-light: {SURVOL};
      --gdg-accent-fg: {TEXTE_FORT};
      --gdg-link-color: {BLEU_CLAIR};
      --gdg-resize-indicator-color: {JAUNE};
      border: 1px solid {BORDURE} !important; border-radius: 3px;
  }}

  /* Volets repliables */
  div[data-testid="stExpander"] details {{
      background: {SURFACE} !important; border-color: {BORDURE} !important;
  }}
  div[data-testid="stExpander"] summary p,
  div[data-testid="stExpander"] summary span {{
      color: {TEXTE_FORT} !important;
  }}
  div[data-testid="stExpander"] svg {{ fill: {TEXTE_DOUX} !important; }}

  /* Boutons radio et interrupteurs de la zone de contenu */
  div[data-testid="stMain"] div[data-baseweb="radio"] div,
  div[data-testid="stMain"] div[data-testid="stCheckbox"] p,
  div[data-testid="stMain"] div[data-testid="stToggle"] p {{
      color: {TEXTE} !important;
  }}

  /* Info-bulles d'aide (le point d'interrogation des filtres) */
  div[data-testid="stTooltipContent"], div[role="tooltip"] {{
      background: {MENU_FOND} !important; color: {TEXTE} !important;
      border: 1px solid {BORDURE_CHAMP} !important;
  }}
  div[data-testid="stTooltipContent"] p {{ color: {TEXTE} !important; }}

  /* Liens */
  div[data-testid="stMain"] a {{ color: {BLEU} !important; }}

  /* Barre de defilement, pour qu'elle ne reste pas claire sur fond sombre */
  ::-webkit-scrollbar {{ width: 10px; height: 10px; }}
  ::-webkit-scrollbar-track {{ background: {FOND}; }}
  ::-webkit-scrollbar-thumb {{
      background: {BORDURE_CHAMP}; border-radius: 3px;
      border: 2px solid {FOND};
  }}
  ::-webkit-scrollbar-thumb:hover {{ background: {TEXTE_DOUX}; }}

  /* --- Bloc identité dans la barre latérale ------------------------------- */
  .identite {{
      background: {NAV["SURFACE"]}; border: 0;
      border-left: 3px solid {NAV["ACCENT"]}; border-radius: 3px;
      padding: 9px 12px; margin-bottom: 6px;
  }}
  .identite-nom {{ font-weight: 700; color: {NAV["TEXTE_FORT"]} !important;
                   font-size: .86rem; }}
  .identite-role {{ font-size: .71rem; color: {NAV["TEXTE_DOUX"]} !important;
                    margin-top: 2px; line-height: 1.4; }}

  /* ==========================================================================
     CHARTE LeaseCo (v2, 17/10/2026) -- reprise de l'application LeaseCo Atlas
     ==========================================================================
     Polices auto-hebergees (frontend/static/fonts, declarees dans
     .streamlit/config.toml) : aucun appel a Internet.
       - Familjen Grotesk : texte courant, chiffres tabulaires ;
       - Archivo etroitise : titres, nom de l'application, gros chiffres.
     Si les polices ne sont pas trouvees, le navigateur prend Segoe UI :
     l'affichage reste correct, seule la typographie change. */
  .stApp, .stApp input, .stApp textarea, .stApp button {{
      font-family: "Familjen Grotesk", "Segoe UI", system-ui, sans-serif;
      font-variant-numeric: tabular-nums;
  }}
  .stApp h1, .stApp h2, .stApp h3, .bandeau-titre, .section, .kpi-valeur,
  .marque-titre, .encart-titre {{
      font-family: "Archivo", "Arial Narrow", "Segoe UI", sans-serif;
      font-stretch: 78%; letter-spacing: -0.005em;
  }}
  .bandeau-titre {{ font-weight: 650; font-size: 1.75rem; }}
  .section {{ font-weight: 650; font-size: 1.12rem; }}
  .kpi-valeur {{ font-weight: 700; font-stretch: 75%; font-size: 1.6rem; }}

  /* Marque : logo + nom de l'application (barre laterale, connexion) */
  .marque {{ display: flex; gap: .65rem; align-items: center; }}
  .marque img {{ flex: none; border-radius: 2px; display: block; }}
  .marque-titre {{ font-stretch: 72%; font-weight: 650; font-size: 1.32rem;
                   line-height: 1.05; color: {TEXTE_FORT}; }}
  .marque-sous {{ font-size: .8rem; color: {TEXTE_DOUX}; }}
  section[data-testid="stSidebar"] .marque {{
      margin: -.4rem 0 .9rem; padding-bottom: .8rem;
      border-bottom: 3px solid {NAV["ACCENT"]};
  }}
  section[data-testid="stSidebar"] .marque-titre {{ color: {NAV["TEXTE_FORT"]} !important; }}
  section[data-testid="stSidebar"] .marque-sous {{
      color: {NAV["ACCENT"]} !important; font-weight: 600; letter-spacing: .02em;
  }}

  /* Messages poses dans la barre laterale bleue : voile translucide plutot
     qu'un rectangle blanc. */
  section[data-testid="stSidebar"] div[data-testid="stAlert"] {{
      background: transparent !important; border: 0 !important;
  }}
  section[data-testid="stSidebar"] [data-testid="stAlertContainer"] {{
      background: {NAV["SURFACE"]} !important;
      border-left: 3px solid {NAV["ACCENT"]} !important;
      border-radius: 3px !important;
  }}
  section[data-testid="stSidebar"] div[data-testid="stAlert"] p,
  section[data-testid="stSidebar"] div[data-testid="stAlert"] div {{
      color: {NAV["TEXTE"]} !important;
  }}
  section[data-testid="stSidebar"] {{ border-right: 0 !important; }}

  /* Petit trait jaune devant les notes de section, comme les surtitres
     de LeaseCo Atlas. */
  .section-note::before {{
      content: ""; display: inline-block; width: 22px; height: 3px;
      background: {JAUNE}; vertical-align: middle; margin-right: .5rem;
  }}

  /* Bouton actif : un leger enfoncement, pas d'ombre decorative */
  [data-testid^="stBaseButton"] {{ transition: transform 90ms ease; }}
  [data-testid^="stBaseButton"]:active {{ transform: translateY(1px); }}
  :focus-visible {{ outline: 2px solid {BLEU} !important; outline-offset: 2px !important; }}

  /* Etiquettes des listes a choix multiples de la zone de contenu : la
     regle generale des listes (texte fonce) masquait leur libelle blanc. */
  div[data-baseweb="select"] span[data-baseweb="tag"] span {{
      color: {TAG_TEXTE} !important;
  }}
  section[data-testid="stSidebar"] div[data-baseweb="select"] span[data-baseweb="tag"] span {{
      color: {NAV["TAG_TEXTE"]} !important;
  }}
  /* Le « ? » d'aide place dans un volet repliable restait rempli par la
     regle des chevrons de volet : on le garde en simple contour. */
  div[data-testid="stExpander"] [data-testid="stTooltipIcon"] svg,
  div[data-testid="stExpander"] [data-testid="stTooltipIcon"] svg * {{
      fill: none !important;
  }}

  /* En-tete d'un volet repliable ouvert : Streamlit lui donnait un fond
     clair, illisible en theme sombre. */
  div[data-testid="stExpander"] summary {{ background: transparent !important; }}
  div[data-testid="stExpander"] summary:hover {{ background: {SURVOL} !important; }}

  /* ==========================================================================
     EFFET VERRE (09/11/2026) -- pose en dernier pour l'emporter sur le reste
     ========================================================================== */
  .stApp {{ background: {VERRE["PAGE"]} !important; }}
  [data-testid="stHeader"] {{ background: transparent !important; }}

  section[data-testid="stSidebar"] {{
      background: {NAV["FOND"]} !important;
      -webkit-backdrop-filter: blur(20px) saturate(150%);
      backdrop-filter: blur(20px) saturate(150%);
      box-shadow: 1px 0 0 rgba(255,255,255,.06), 10px 0 34px rgba(1,30,60,.16);
  }}
  section[data-testid="stSidebar"] [data-testid="stAlertContainer"] {{
      -webkit-backdrop-filter: blur(8px); backdrop-filter: blur(8px);
      border-radius: 8px !important;
  }}
  section[data-testid="stSidebar"] div[data-baseweb="select"] > div {{
      border-radius: 8px !important;
  }}
  section[data-testid="stSidebar"] span[data-baseweb="tag"] {{
      border-radius: 6px !important;
      box-shadow: 0 1px 0 rgba(255,255,255,.18) inset, 0 2px 6px rgba(0,0,0,.18);
  }}

  /* Bandeau : coins adoucis, reflet et ombre portee */
  .bandeau {{
      position: relative; overflow: hidden; border-radius: 12px;
      box-shadow: 0 14px 34px rgba(1,46,82,.24);
  }}
  .bandeau::after {{
      content: ""; position: absolute; inset: 0; pointer-events: none;
      background: linear-gradient(115deg, rgba(255,255,255,.16) 0%,
                  rgba(255,255,255,.04) 32%, rgba(255,255,255,0) 55%);
  }}
  .bandeau > * {{ position: relative; z-index: 1; }}

  /* Cartes indicateurs */
  .kpi {{
      background: {VERRE["FOND"]} !important;
      -webkit-backdrop-filter: {VERRE["FLOU"]}; backdrop-filter: {VERRE["FLOU"]};
      border: 1px solid {VERRE["BORD"]} !important;
      border-left: 4px solid var(--accent, {BLEU}) !important;
      border-radius: 10px !important;
      box-shadow: {VERRE["OMBRE"]}, {VERRE["REFLET"]};
      transition: transform 140ms ease, box-shadow 140ms ease;
  }}
  .kpi:hover {{ transform: translateY(-2px); box-shadow: {VERRE["OMBRE_SURVOL"]}, {VERRE["REFLET"]}; }}

  /* Cadres des graphiques, des tableaux et des volets */
  div[data-testid="stPlotlyChart"],
  div[data-testid="stDataFrame"],
  div[data-testid="stExpander"] details {{
      background: {VERRE["FOND"]} !important;
      -webkit-backdrop-filter: {VERRE["FLOU"]}; backdrop-filter: {VERRE["FLOU"]};
      border: 1px solid {VERRE["BORD"]} !important;
      border-radius: 10px !important;
      box-shadow: {VERRE["OMBRE"]}, {VERRE["REFLET"]};
  }}
  div[data-testid="stPlotlyChart"] {{ padding: 6px 4px; }}

  /* Onglets en pastilles de verre */
  .stTabs [data-baseweb="tab"], .stTabs [role="tab"] {{
      background: {VERRE["FOND"]} !important;
      -webkit-backdrop-filter: blur(10px); backdrop-filter: blur(10px);
      border: 1px solid {VERRE["BORD"]} !important;
      border-radius: 8px 8px 0 0 !important;
  }}
  .stTabs [aria-selected="true"] {{
      border-bottom: 3px solid {JAUNE} !important;
      box-shadow: {VERRE["OMBRE"]};
  }}

  /* Ecran de connexion : carte en verre */
  .st-key-connexion {{
      background: {VERRE["FOND"]} !important;
      -webkit-backdrop-filter: {VERRE["FLOU"]}; backdrop-filter: {VERRE["FLOU"]};
      border: 1px solid {VERRE["BORD"]} !important;
      border-top: 4px solid {JAUNE} !important;
      border-radius: 12px !important;
      box-shadow: {VERRE["OMBRE_SURVOL"]}, {VERRE["REFLET"]};
  }}

  /* Messages d'information de la zone de contenu */
  .stApp div[data-testid="stAlertContainer"] {{
      -webkit-backdrop-filter: blur(10px); backdrop-filter: blur(10px);
      border-radius: 8px !important;
  }}

  @media (prefers-reduced-motion: reduce) {{
      *, *::before, *::after {{ animation-duration: 1ms !important;
          transition-duration: 1ms !important; }}
  }}
</style>
""", unsafe_allow_html=True)


# ------------------------------------------------------------------------------
# Filet de sécurité : garantir que la barre latérale reste rouvrable
# ------------------------------------------------------------------------------
# Le CSS ci-dessus rend visible le bouton de réouverture du menu, mais son
# identifiant change selon la version de Streamlit, et certaines versions le
# masquent par un style en ligne que le CSS ne peut pas surcharger.
#
# Ce petit script force sa visibilité toutes les demi-secondes. S'il ne
# trouve rien, il ne fait rien : aucun risque de casser l'affichage. C'est
# une ceinture en plus des bretelles, pour qu'un utilisateur qui referme le
# menu puisse toujours le rouvrir sans recharger la page.

_SCRIPT_MENU = """
<script>
(function () {
  const doc = window.parent && window.parent.document;
  if (!doc) return;

  const SELECTEURS = [
    '[data-testid="stSidebarCollapsedControl"]',
    '[data-testid="collapsedControl"]',
    '[data-testid="stSidebarCollapseButton"]'
  ].join(',');

  function forcerVisibilite() {
    try {
      doc.querySelectorAll(SELECTEURS).forEach(function (element) {
        element.style.setProperty('display', 'flex', 'important');
        element.style.setProperty('visibility', 'visible', 'important');
        element.style.setProperty('opacity', '1', 'important');
        element.style.setProperty('pointer-events', 'auto', 'important');
        element.style.setProperty('z-index', '999999', 'important');
      });
      // L'en-tete ne doit jamais rogner ce bouton.
      const entete = doc.querySelector('header[data-testid="stHeader"]');
      if (entete) {
        entete.style.setProperty('display', 'block', 'important');
        entete.style.setProperty('overflow', 'visible', 'important');
      }
    } catch (e) { /* sans effet si la structure change */ }
  }

  forcerVisibilite();
  setInterval(forcerVisibilite, 500);
})();
</script>
"""


def _injecter_script(html: str) -> None:
    """
    Insère un script dans la page, quelle que soit la version de Streamlit.

    st.components.v1.html est déprécié au profit de st.iframe, mais st.iframe
    n'accepte qu'une URL, pas du HTML. On passe donc le script sous forme
    d'URL de données. On garde l'ancienne fonction en secours pour les
    versions antérieures : le serveur de production n'a pas forcément la
    même version que le poste de développement.
    """
    try:
        import base64
        donnees = base64.b64encode(html.encode("utf-8")).decode("ascii")
        # width doit valoir au moins 1 pixel : 0 est refusé.
        st.iframe(f"data:text/html;base64,{donnees}", height=1, width=1)
    except Exception:
        try:
            st.components.v1.html(html, height=0)
        except Exception:
            pass                       # sans effet : le CSS reste en place


_injecter_script(_SCRIPT_MENU)


# ==============================================================================
# 3. FORMATAGE DES NOMBRES
# ==============================================================================
# Convention francaise : espace insecable fine pour les milliers, virgule
# decimale. C'est ce qu'attend un lecteur de reporting financier algerien.

ESPACE = "\u202f"   # espace fine insecable
VIDE = "—"          # tiret cadratin pour "donnee absente"


def _est_vide(v) -> bool:
    """Teste si une valeur est absente (None, NaN, chaine vide)."""
    if v is None:
        return True
    if isinstance(v, float) and math.isnan(v):
        return True
    if isinstance(v, str) and not v.strip():
        return True
    return False


def fr(v, decimales: int = 0) -> str:
    """Nombre au format francais : 19 817 015,25"""
    if _est_vide(v):
        return VIDE
    texte = f"{float(v):,.{decimales}f}"
    return texte.replace(",", ESPACE).replace(".", ",")


def montant(v, compact: bool = True) -> str:
    """
    Montant en KDA.

    compact=True : passe automatiquement en M DA / Md DA pour les grands
    nombres, plus lisible sur une carte indicateur.
    Rappel : 1 KDA = 1 000 DA, donc 1 000 KDA = 1 M DA et 1 000 000 KDA = 1 Md DA.
    """
    if _est_vide(v):
        return VIDE
    v = float(v)
    if not compact:
        return f"{fr(v, 0)}{ESPACE}KDA"
    a = abs(v)
    if a >= 1_000_000:
        return f"{fr(v / 1_000_000, 2)}{ESPACE}Md DA"
    if a >= 1_000:
        return f"{fr(v / 1_000, 1)}{ESPACE}M DA"
    return f"{fr(v, 0)}{ESPACE}KDA"


def pct(v, decimales: int = 1, signe: bool = False) -> str:
    """Fraction -> pourcentage. 0.152 -> '15,2 %'"""
    if _est_vide(v):
        return VIDE
    valeur = float(v) * 100
    prefixe = "+" if (signe and valeur > 0) else ""
    return f"{prefixe}{fr(valeur, decimales)}{ESPACE}%"


def points(v, decimales: int = 2) -> str:
    """Ecart de taux exprime en points. -0.53 -> '-0,53 pt'"""
    if _est_vide(v):
        return VIDE
    prefixe = "+" if float(v) > 0 else ""
    return f"{prefixe}{fr(v, decimales)}{ESPACE}pt"


def entier(v) -> str:
    return VIDE if _est_vide(v) else fr(v, 0)


# ==============================================================================
# 4. COMPOSANTS D'AFFICHAGE
# ==============================================================================

def carte_kpi(titre: str, valeur: str, pied: str = "",
              delta=None, delta_texte: str | None = None,
              sens: str = "positif", icone_nom: str = "banque",
              accent: str = BLEU) -> str:
    """
    Fabrique le HTML d'une carte indicateur.

    sens = 'positif'  -> une hausse est une bonne nouvelle (production, encaissements)
    sens = 'negatif'  -> une hausse est une mauvaise nouvelle (impayes, contentieux)
    sens = 'neutre'   -> pas de jugement de valeur (effectifs, stock)

    C'est ce parametre qui decide de la couleur de la pastille : sans lui,
    un dashboard felicite l'utilisateur quand les impayes progressent.
    """
    puce = ""
    if delta is not None and not _est_vide(delta):
        if sens == "neutre":
            classe = "chip-neutre"
        elif (float(delta) >= 0) == (sens == "positif"):
            classe = "chip-bon"
        else:
            classe = "chip-mauvais"
        fleche = "▲" if float(delta) > 0 else ("▼" if float(delta) < 0 else "=")
        texte = delta_texte if delta_texte is not None else pct(delta, 1, signe=True)
        puce = f'<span class="chip {classe}">{fleche}{ESPACE}{texte}</span>'

    return f"""
    <div class="kpi" style="--accent:{accent}">
      <div class="kpi-icone">{icone(icone_nom)}</div>
      <div class="kpi-corps">
        <div class="kpi-titre">{titre}</div>
        <div class="kpi-valeur">{valeur}</div>
        <div class="kpi-pied">{puce}{pied}</div>
      </div>
    </div>"""


def ligne_kpi(cartes: list[str]) -> None:
    """Affiche une rangee de cartes indicateurs de largeur egale."""
    colonnes = st.columns(len(cartes), gap="small")
    for col, html in zip(colonnes, cartes):
        col.markdown(html, unsafe_allow_html=True)


def badge_fraicheur(cle: str) -> str:
    """
    Petite pastille indiquant a quelle date se rapporte un bloc.

    Deux etats possibles :
      * METIER jj/mm       -> donnee deposee par le metier (CMP, LLD),
                              arretee a sa propre date de depot
      * INSTANTANE jj/mm   -> le cas general : la date de l'instantane
                              quotidien affiche, quelle qu'elle soit

    Avant la bascule vers les instantanes quotidiens, ce badge distinguait
    "Arrete mensuel" et "Temps reel". Ce n'est plus necessaire : chaque
    instantane quotidien EST deja le direct du jour ou il a ete genere --
    il n'y a plus deux mondes a distinguer, un seul, date.
    """
    if cle in ("CMP Ressources", "LLD"):
        arrete = ARRETE_CMP if cle == "CMP Ressources" else ARRETE_LLD
        return (f'<span class="badge badge-metier" title="Donnée déposée par le métier">'
                f'Métier · arrêté {jj_mm_aaaa(arrete)}</span>')

    return (f'<span class="badge badge-arrete">'
            f'Instantané du {DATE_REPORTING_GLOBAL.strftime("%d/%m/%Y")}</span>')


def titre_section(texte: str, icone_nom: str = "banque", note: str = "",
                  fraicheur: str | None = None) -> None:
    """
    Titre de bloc, reprenant le libelle exact du tableau Excel d'origine.

    'fraicheur' est la cle du bloc (par exemple "CMP Ressources", "LLD").
    Quand elle est fournie, un badge indique a quelle date la donnee
    affichee se rapporte. Sans ce badge, un lecteur qui voit deux chiffres
    cote a cote suppose naturellement qu'ils sont arretes au meme jour —
    ce qui est faux des que le CMP est en retard d'un mois sur
    l'instantane quotidien.
    """
    badge = badge_fraicheur(fraicheur) if fraicheur else ""
    st.markdown(f'<div class="section">{icone(icone_nom, 18)}{texte}{badge}</div>',
                unsafe_allow_html=True)
    if note:
        st.markdown(f'<div class="section-note">{note}</div>', unsafe_allow_html=True)


# Compteur global : garantit un identifiant UNIQUE a chaque appel de
# afficher(), quel que soit le contenu du graphique. Sans lui, Streamlit
# deduit l'identifiant d'un plotly_chart a partir de son contenu ; deux
# graphiques strictement identiques (par exemple deux blocs "Approbations"
# et "Mises en force" affiches sans donnees, toutes agences a zero ou a
# NaN) produisent alors le MEME identifiant et Streamlit refuse le second
# avec StreamlitDuplicateElementId. Vu en test reel le 21/08/2026, sur le
# tableau de bord ouvert sans classeur Excel charge (donc sans aucune
# donnee, le cas exact ou deux graphiques vides se ressemblent).
_COMPTEUR_GRAPHIQUES = {"valeur": 0}


def afficher(fig: go.Figure) -> None:
    """
    Affiche un graphique en pleine largeur.

    CHANGE le 09/11/2026 : width="stretch" seul (ancien parametre
    use_container_width retire de Streamlit ; version figee a 1.60 dans
    requirements.txt, qui accepte width).
    """
    _COMPTEUR_GRAPHIQUES["valeur"] += 1
    cle = f"graphique_{_COMPTEUR_GRAPHIQUES['valeur']}"
    st.plotly_chart(fig, width="stretch", key=cle)


def afficher_table(df: pd.DataFrame) -> None:
    """Affiche un tableau en pleine largeur (width="stretch", voir afficher)."""
    st.dataframe(df, width="stretch", hide_index=True)


def vers_excel(tables: dict[str, pd.DataFrame]) -> bytes:
    """
    Fabrique un classeur Excel en memoire (une feuille par tableau).

    io.BytesIO = un fichier qui vit en RAM. On evite ainsi d'ecrire sur le
    disque du serveur, ce qui simplifie les droits NTFS et ne laisse aucun
    fichier temporaire derriere soi.
    """
    tampon = io.BytesIO()
    with pd.ExcelWriter(tampon, engine="openpyxl") as writeur:
        for nom, table in tables.items():
            table.to_excel(writeur, sheet_name=nom[:31], index=False)
    return tampon.getvalue()


def bloc_donnees(df: pd.DataFrame, nom: str, cle: str) -> None:
    """
    Le tableau de chiffres sous un graphique : masque par defaut, disponible
    en un clic. Un dashboard montre des formes ; un tableau sert a controler
    une valeur precise ou a la recopier dans une note.
    """
    if df is None or df.empty:
        return
    with st.expander(f"Données détaillées — {nom}", expanded=False):
        afficher_table(df)
        col1, col2 = st.columns([1, 1])
        col1.download_button(
            "Télécharger en CSV", df.to_csv(index=False, sep=";", decimal=",").encode("utf-8-sig"),
            file_name=f"{cle}.csv", mime="text/csv", key=f"csv_{cle}")
        col2.download_button(
            "Télécharger en Excel", vers_excel({nom[:31]: df}),
            file_name=f"{cle}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key=f"xls_{cle}")


def styler(fig: go.Figure, hauteur: int = 380, titre_y: str = "",
           legende: bool = True, pct_y: bool = False) -> go.Figure:
    """
    Applique la charte a un graphique Plotly.

    Un theme central plutot que des options recopiees sur chaque figure :
    changer la police ou la couleur de grille se fait ici, une seule fois.

    Point d'attention : le mode de survol n'est impose QUE si le graphique
    n'en a pas deja choisi un. Les cascades, entonnoirs, camemberts et cartes
    de chaleur ne savent pas repondre en mode "x unified" et y affichent la
    mention 'undefined'. Comme styler() est appele APRES la construction du
    graphique, ecraser ce reglage revenait a annuler tous les choix faits en
    amont — c'etait la cause des 'undefined' dans les infobulles.
    """
    # --- Correction des infobulles "undefined" -------------------------------
    #
    # Plotly affiche TOUJOURS le nom de la serie dans l'infobulle : en ligne
    # d'en-tete en mode groupe, dans une boite laterale en mode "au plus
    # proche". Une trace sans nom y apparait litteralement "undefined".
    #
    # Une dizaine de graphiques a serie unique (ecarts de taux, classements,
    # impaye moyen, variations) n'avaient pas de nom : leur legende etant
    # masquee, en donner un semblait inutile. C'etait la cause du probleme.
    #
    # On garantit donc ici qu'AUCUNE trace n'est anonyme. Le libelle de repli
    # est le titre de l'axe des ordonnees ("KDA", "Points", "Clients"...),
    # qui est precisement ce que le lecteur veut voir. Ce filet vaut aussi
    # pour les graphiques ajoutes plus tard.
    repli = titre_y.strip() or "Valeur"

    def _format_axe(nom_axe: str) -> str:
        """Recupere le format de l'axe pour l'appliquer dans l'infobulle."""
        axe = getattr(fig.layout, nom_axe, None)
        modele = getattr(axe, "tickformat", None) if axe else None
        if modele and "%" in modele:
            return modele              # taux : on garde le format pourcent
        return ",.0f"                  # montants : separateur de milliers

    for trace in fig.data:
        # 1) Aucune trace anonyme.
        try:
            if not getattr(trace, "name", None):
                trace.name = repli
        except (AttributeError, ValueError):
            pass

        # 2) Une infobulle EXPLICITE sur chaque barre et chaque courbe.
        #
        #    Sans hovertemplate, Plotly compose l'infobulle lui-meme, et
        #    plusieurs configurations le font echouer : serie portee par un
        #    second axe, trace de liaison sans donnee propre, type composite.
        #    Il ecrit alors "undefined" a la place du libelle.
        #
        #    Plutot que de traiter ces cas un par un, on ne lui laisse plus
        #    la main : le libelle et le format sont imposes. Les graphiques
        #    qui definissent deja leur propre hovertemplate ne sont pas
        #    touches.
        if trace.type not in ("bar", "scatter", "scattergl",
                              "waterfall", "funnel"):
            continue
        if getattr(trace, "hovertemplate", None):
            continue
        if getattr(trace, "hoverinfo", None) == "skip":
            continue                   # traits de liaison : volontairement muets

        # Sur quel axe se lit la VALEUR ?
        #
        # L'attribut 'orientation' ne renseigne que les barres. Pour un nuage
        # de points ou un graphique en halteres, l'axe des ordonnees porte
        # des noms d'agences et l'axe des abscisses les montants. Formater
        # "Alger" avec un separateur de milliers donnerait n'importe quoi.
        # On regarde donc la NATURE des donnees, pas le type de graphique.
        if getattr(trace, "orientation", None) == "h":
            horizontale = True
        else:
            valeurs_y = getattr(trace, "y", None)
            horizontale = (valeurs_y is not None and len(valeurs_y) > 0
                           and isinstance(valeurs_y[0], str))

        champ = "x" if horizontale else "y"
        # Une serie portee par le second axe suit le format de CE second axe.
        suffixe = "2" if getattr(trace, "yaxis", None) == "y2" else ""
        nom_axe = ("xaxis" if horizontale else "yaxis") + suffixe
        modele = _format_axe(nom_axe)

        if trace.type in ("waterfall", "funnel"):
            # Ces types portent une etape par point : le libelle utile est
            # celui de l'etape, pas le nom de la serie.
            categorie = "y" if horizontale else "x"
            trace.hovertemplate = (
                f"<b>%{{{categorie}}}</b> : %{{{champ}:{modele}}}"
                f"<extra></extra>")
        else:
            trace.hovertemplate = (
                f"<b>{trace.name}</b> : %{{{champ}:{modele}}}<extra></extra>")

    if fig.layout.hovermode is None:
        # On ne regroupe les series sous une infobulle unique que si elles
        # sont plusieurs. Sur une serie seule, le regroupement n'apporte rien.
        fig.update_layout(
            hovermode="x unified" if len(fig.data) > 1 else "closest")

    # Titre deja pose par le graphique, s'il y en a un.
    _titre_existant = ""
    try:
        _titre_existant = fig.layout.title.text or ""
    except AttributeError:
        pass

    fig.update_layout(
        height=hauteur,
        # Sans titre, la marge haute peut etre reduite : on recupere
        # l'espace que reservait le titre fantome.
        margin=dict(l=10, r=10, t=34 if _titre_existant else 14, b=10),
        # Les fonds et les textes suivent le theme : c'est ici, et nulle part
        # ailleurs, que les 50 graphiques basculent en sombre.
        # CHANGE le 09/11/2026 : fonds transparents, le cadre en verre
        # (voir VERRE) apparait derriere le graphique.
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        font=dict(family="Familjen Grotesk, Segoe UI, Arial, sans-serif", size=12,
                  color=TEXTE),
        # Le titre n'est mis en forme QUE s'il porte un texte.
        #
        # Poser une police et une position sur un titre inexistant laissait
        # son texte indefini, et Plotly affichait litteralement "undefined"
        # en haut a gauche des graphiques sans titre. C'etait la cause du
        # probleme -- rien a voir avec les infobulles.
        title=(dict(text=_titre_existant, font=dict(size=13.5,
                                                    color=TEXTE_FORT),
                    x=0.005, xanchor="left")
               if _titre_existant else dict(text="")),
        hoverlabel=dict(bgcolor=SURFACE_2, bordercolor=BORDURE,
                        font=dict(size=12, color=TEXTE)),
        # La legende n'heritait pas de la couleur du theme : ses libelles
        # restaient sombres sur fond sombre. On impose la couleur.
        legend=dict(orientation="h", yanchor="bottom", y=1.02,
                    xanchor="right", x=1,
                    font=dict(size=11.5, color=TEXTE),
                    bgcolor="rgba(0,0,0,0)") if legende else dict(),
        showlegend=legende,
        bargap=0.22, bargroupgap=0.06,
    )
    fig.update_xaxes(showgrid=False, linecolor=BORDURE, ticks="outside",
                     tickcolor=BORDURE, tickfont=dict(size=11.5, color=TEXTE))
    fig.update_yaxes(showgrid=True, gridcolor=BORDURE, zeroline=True,
                     zerolinecolor=TEXTE_DOUX, linecolor="rgba(0,0,0,0)",
                     title=dict(text=titre_y, font=dict(size=11,
                                                        color=TEXTE_DOUX)),
                     tickfont=dict(size=11.5, color=TEXTE),
                     separatethousands=True)
    if pct_y:
        fig.update_yaxes(tickformat=".1%")
    return fig


def graphe_vide(message: str = "Aucune donnée pour cette sélection") -> None:
    """Message d'etat vide : dire quoi faire, pas seulement qu'il n'y a rien."""
    st.info(f"{message}. Élargissez la période ou modifiez les filtres "
            f"dans la barre latérale.")


# ==============================================================================
# 5. AUTHENTIFICATION
# ==============================================================================
# Rien n'est charge ni affiche tant que l'utilisateur n'est pas identifie.
# La porte est ici, avant la lecture des donnees : un utilisateur non
# authentifie ne declenche meme pas l'ouverture du classeur.

# ==============================================================================
# 5 bis. SESSIONS PERSISTANTES (survivent a un F5 et a un redemarrage serveur)
# ==============================================================================
# AJOUTE le 29/08/2026 : jusqu'ici, la connexion ne vivait QUE dans
# st.session_state -- qui ne survit ni a un rechargement de page (F5,
# nouvelle connexion WebSocket = nouvelle session vide), ni evidemment a
# un redemarrage du serveur Streamlit (la memoire du processus est
# perdue). Constate par le metier : une actualisation de page deconnectait
# sans prevenir.
#
# Principe : au moment de la connexion, un jeton aleatoire est genere et
# place dans l'URL (st.query_params) -- LUI survit a un F5, puisque
# l'URL est renvoyee telle quelle par le navigateur au rechargement.
# Le jeton pointe vers l'identite complete, stockee sur disque (pas
# seulement en memoire) : un redemarrage du serveur ne perd donc plus
# rien non plus, tant que le jeton dans l'URL reste valide.
#
# Le jeton reste soumis a la MEME expiration par inactivite que la
# session normale (DUREE_SESSION_MINUTES plus bas) : un onglet oublie
# ouvert ne donne pas un acces permanent.
_FICHIER_SESSIONS = _RACINE_PROJET / "data" / "sessions_actives.json"


def _lire_sessions() -> dict:
    if not _FICHIER_SESSIONS.exists():
        return {}
    try:
        return json.loads(_FICHIER_SESSIONS.read_text(encoding="utf-8"))
    except Exception:
        # Fichier corrompu ou illisible : on repart d'un stock vide plutot
        # que de faire planter tout le dashboard pour un probleme de cache.
        return {}


def _ecrire_sessions(sessions: dict) -> None:
    try:
        _FICHIER_SESSIONS.parent.mkdir(parents=True, exist_ok=True)
        _FICHIER_SESSIONS.write_text(json.dumps(sessions), encoding="utf-8")
    except Exception:
        pass  # une session non persistee retombe simplement sur le F5 qui deconnecte -- pas pire qu'avant


def _creer_session_persistante(utilisateur: dict) -> str:
    jeton = secrets.token_urlsafe(32)
    sessions = _lire_sessions()
    sessions[jeton] = {"utilisateur": utilisateur, "derniere_activite": time.time()}
    _ecrire_sessions(sessions)
    return jeton


def _lire_session_persistante(jeton: str, duree_max_minutes: int) -> dict | None:
    sessions = _lire_sessions()
    session = sessions.get(jeton)
    if session is None:
        return None
    if time.time() - session["derniere_activite"] > duree_max_minutes * 60:
        sessions.pop(jeton, None)
        _ecrire_sessions(sessions)
        return None
    return session["utilisateur"]


def _rafraichir_session_persistante(jeton: str) -> None:
    sessions = _lire_sessions()
    if jeton in sessions:
        sessions[jeton]["derniere_activite"] = time.time()
        _ecrire_sessions(sessions)


def _supprimer_session_persistante(jeton: str | None) -> None:
    if not jeton:
        return
    sessions = _lire_sessions()
    sessions.pop(jeton, None)
    _ecrire_sessions(sessions)


# Tentative de restauration AVANT la porte : si un jeton valide est present
# dans l'URL et que la session correspondante existe encore sur disque,
# l'identite est reinjectee dans st.session_state -- exactement comme si
# la personne ne s'etait jamais deconnectee.
if "utilisateur" not in st.session_state:
    _jeton_url = st.query_params.get("s")
    if _jeton_url:
        _utilisateur_restaure = _lire_session_persistante(
            _jeton_url, int(os.environ.get("LEASECO_SESSION_MINUTES", "30")))
        if _utilisateur_restaure is not None:
            st.session_state["utilisateur"] = _utilisateur_restaure
            st.session_state["derniere_activite"] = time.time()
            st.session_state["_jeton_session"] = _jeton_url
            _rafraichir_session_persistante(_jeton_url)


def _se_connecter() -> None:
    """
    Appelee au clic sur « Se connecter », AVANT le reaffichage de la page.

    Le champ du mot de passe est vide des sa lecture : le mot de passe
    n'est ni conserve, ni ecrit nulle part. En cas de succes, l'identite est
    posee dans la session ; le reaffichage qui suit ouvre alors directement
    le tableau de bord.
    """
    login = st.session_state.get("connexion_identifiant", "")
    mot_de_passe = st.session_state.get("connexion_mot_de_passe", "")
    # On vide le champ (et sa valeur memorisee) aussitot lu.
    st.session_state["connexion_mot_de_passe"] = ""
    resultat = auth_ldap.authentifier(login, mot_de_passe)
    mot_de_passe = ""
    if resultat["ok"]:
        st.session_state.pop("connexion_erreur", None)
        st.session_state["utilisateur"] = resultat["utilisateur"]
        st.session_state["derniere_activite"] = time.time()
        _jeton = _creer_session_persistante(resultat["utilisateur"])
        st.session_state["_jeton_session"] = _jeton
        st.query_params["s"] = _jeton
    else:
        st.session_state["connexion_erreur"] = resultat["message"]


def ecran_connexion() -> None:
    """
    Affiche le formulaire de connexion et arrete le script.

    Choix d'architecture : l'authentification se fait DANS l'application,
    pas par un reverse proxy. Cela evite toute intervention de l'IT pour
    demarrer. Si un proxy IIS avec authentification Windows integree est
    monte plus tard, seule cette fonction disparait : le reste du code lit
    st.session_state["utilisateur"] et ne sait pas d'ou il vient.
    """
    # CHANGE le 17/10/2026 (v2) : ecran aux couleurs de LeaseCo Atlas (logo,
    # carte a liseré jaune) et connexion par mot de passe Windows quand
    # l'Active Directory est actif. La verification se fait dans une fonction
    # appelee AU CLIC (_se_connecter) : le mot de passe est retire de la
    # memoire de la session des qu'il a ete lu, il n'y reste jamais.
    windows = annuaire.actif()
    st.markdown(f"""
    <div class="connexion-tete">
      <div class="marque">{logo(64)}
        <div><div class="marque-titre">LeaseCo One</div>
        <div class="marque-sous">Voir clair, décider juste.</div></div>
      </div>
    </div>""", unsafe_allow_html=True)

    with st.container(key="connexion"):
        if st.session_state.pop("session_expiree", False):
            st.info(
                f"**Session expirée** après "
                f"{int(os.environ.get('LEASECO_SESSION_MINUTES', '30'))} minutes "
                f"d'inactivité. Reconnectez-vous pour continuer.")
        st.markdown(
            '<p class="connexion-texte">'
            + ("Connectez-vous avec votre identifiant et votre mot de passe "
               "Windows." if windows else
               "Connectez-vous avec l'identifiant qui vous a été communiqué.")
            + '</p>', unsafe_allow_html=True)

        with st.form("connexion", border=False, clear_on_submit=False):
            st.text_input(
                "Identifiant", key="connexion_identifiant",
                placeholder="ex. prenom.nom",
                help="Votre identifiant de session Windows, sans le domaine."
                     if windows else None)
            st.text_input(
                "Mot de passe Windows" if windows else "Mot de passe",
                type="password", key="connexion_mot_de_passe")
            st.form_submit_button("Se connecter", type="primary",
                                  on_click=_se_connecter,
                                  icon=":material/login:",
                                  width="stretch")

        if erreur := st.session_state.get("connexion_erreur"):
            st.error(erreur, icon=":material/error:")

    st.markdown("""
    <div class="connexion-pied">
      Direction des Systèmes d'Information — LeaseCo
    </div>""", unsafe_allow_html=True)

    st.stop()


# --- Expiration de session ----------------------------------------------------
# Une session ouverte indefiniment est un risque concret : un poste laisse
# ouvert en agence reste accessible a qui passe devant.
#
# LIMITE A CONNAITRE ET A ASSUMER : Streamlit ne relance le script que lorsque
# l'utilisateur interagit. L'expiration est donc constatee AU PROCHAIN CLIC,
# pas en temps reel. La page deja affichee reste visible a l'ecran jusque-la.
# Cette mesure reduit le risque, elle ne le supprime pas : le verrouillage de
# session Windows reste la vraie protection du poste.
DUREE_SESSION_MINUTES = int(os.environ.get("LEASECO_SESSION_MINUTES", "30"))

if ("utilisateur" in st.session_state
        and st.session_state["utilisateur"].get("source") != "desactivee"):
    _maintenant = time.time()
    _derniere = st.session_state.get("derniere_activite", _maintenant)
    if _maintenant - _derniere > DUREE_SESSION_MINUTES * 60:
        # On efface l'identite, pas tout st.session_state : les preferences
        # d'affichage (theme, filtres) survivent a la reconnexion.
        _supprimer_session_persistante(st.session_state.get("_jeton_session"))
        st.session_state.pop("utilisateur", None)
        st.session_state.pop("derniere_activite", None)
        st.session_state.pop("_jeton_session", None)
        st.query_params.pop("s", None)
        st.session_state["session_expiree"] = True
    else:
        st.session_state["derniere_activite"] = _maintenant
        if _jeton_actif := st.session_state.get("_jeton_session"):
            _rafraichir_session_persistante(_jeton_actif)


# --- INTERRUPTEUR : desactiver completement l'authentification ----------------
#
# Mettre AUTHENTIFICATION = False donne un tableau de bord SANS connexion :
# pas d'ecran de login, pas d'expiration de session, tous les onglets et tous
# les droits ouverts. C'est le mode a utiliser pour :
#   - travailler sur la liaison avec le backend sans se reconnecter sans arret
#   - faire une demonstration rapide
#   - depanner si l'annuaire est indisponible
#
# On ne SUPPRIME pas le code d'authentification : on le contourne. Le
# reactiver est alors une seule ligne a changer, et non un fichier a
# restaurer depuis une sauvegarde.
#
# Pilotable aussi sans toucher au code :   set LEASECO_AUTH=0
AUTHENTIFICATION = os.environ.get("LEASECO_AUTH", "1") not in ("0", "false", "False")

if not AUTHENTIFICATION:
    # Utilisateur fictif disposant de tous les droits. Il a exactement la
    # meme forme que celui produit par auth_ldap.authentifier(), pour que le
    # reste du code ne voie aucune difference.
    st.session_state["utilisateur"] = {
        "login": "local", "nom": "Mode sans authentification", "mail": "",
        "groupes": [], "roles": ["ADMIN"],
        "droits": auth_config.droits_de(["ADMIN"]),
        "source": "desactivee",
    }

# --- La porte ----------------------------------------------------------------
if "utilisateur" not in st.session_state:
    ecran_connexion()

# --- Droits relus a chaque clic (v2) ------------------------------------------
# AJOUTE le 17/10/2026 : les roles ne sont plus figes au moment de la
# connexion. Ils sont relus a chaque reaffichage dans la liste des acces :
# un acces retire ou suspendu par l'administrateur s'applique tout de suite,
# meme a une personne deja connectee (et meme via un lien ?s= conserve).
_utilisateur_a_jour = auth_ldap.relire_droits(st.session_state["utilisateur"])
# AJOUTE le 18/10/2026 : une session fermee par l'administrateur (onglet
# Administration > Sessions en cours) est traitee comme un acces retire.
_session_fermee = auth_ldap.session_fermee(st.session_state.get("_jeton_session"))
if _session_fermee:
    _utilisateur_a_jour = None
if _utilisateur_a_jour is None:
    auth_ldap.journaliser_connexion(
        st.session_state["utilisateur"].get("login", ""), False,
        "deconnecte : session fermee par l'administrateur" if _session_fermee
        else "deconnecte : acces retire ou suspendu", None,
        st.session_state["utilisateur"].get("source", ""))
    _supprimer_session_persistante(st.session_state.get("_jeton_session"))
    st.session_state.pop("utilisateur", None)
    st.session_state.pop("derniere_activite", None)
    st.session_state.pop("_jeton_session", None)
    st.query_params.pop("s", None)
    st.session_state["connexion_erreur"] = (
        "Votre session a été fermée, ou votre accès retiré, par "
        "l'administrateur de l'application.")
    ecran_connexion()
st.session_state["utilisateur"] = _utilisateur_a_jour

UTILISATEUR = st.session_state["utilisateur"]
DROITS = UTILISATEUR["droits"]
ONGLETS_AUTORISES = DROITS["onglets"]

# Un utilisateur authentifie mais sans aucun onglet accessible ne doit pas
# se retrouver devant une page blanche sans explication.
if not ONGLETS_AUTORISES:
    st.error(
        f"**Aucun accès attribué.** Votre compte ({UTILISATEUR['login']}) est "
        f"authentifié mais aucun de ses rôles ne donne accès à un onglet. "
        f"Contactez l'administrateur de l'application.")
    if st.button("Se déconnecter"):
        _supprimer_session_persistante(st.session_state.get("_jeton_session"))
        del st.session_state["utilisateur"]
        st.session_state.pop("_jeton_session", None)
        st.query_params.pop("s", None)
        st.rerun()
    st.stop()


# ==============================================================================
# 6. CHARGEMENT DES DONNEES
# ==============================================================================

@st.cache_data(show_spinner="Chargement du reporting…")
def charger(chemin: str, signature: float) -> ds.ReportingData:
    """
    Charge et met en cache le reporting.

    'signature' est la date de modification du fichier : elle ne sert pas au
    calcul mais fait partie de la cle de cache. Si le fichier change, la
    signature change, et Streamlit relit automatiquement le classeur.
    Quand la source deviendra SQL, on remplacera cet argument par la date
    d'arrete du snapshot.
    """
    return ds.charger_depuis_excel(chemin)


def _signature_sources(date_cible) -> tuple:
    """
    AJOUTE le 09/11/2026. Empreinte des fichiers lus pour une date : la
    photo du jour et les classeurs mensuels (pour le N-1), avec leur date de
    modification. Si un fichier change (depot, regeneration, fin de mois),
    l'empreinte change et le dashboard relit les fichiers ; sinon il reprend
    ce qu'il a deja en memoire. Ne coute que quelques lectures de dates.
    """
    elements = [date.today().isoformat()]
    chemin_photo = ds.chemin_instantane(date_cible, ds.DOSSIER_INSTANTANES_DEFAUT)
    elements.append(os.path.getmtime(chemin_photo)
                    if os.path.exists(chemin_photo) else None)
    dossier = str(ds.DOSSIER_ARCHIVES_DEFAUT)
    if os.path.isdir(dossier):
        for nom in sorted(os.listdir(dossier)):
            chemin = os.path.join(dossier, nom)
            if os.path.isfile(chemin):
                elements.append((nom, os.path.getmtime(chemin)))
    return tuple(elements)


@st.cache_data(show_spinner="Chargement du reporting…", max_entries=24)
def _charger_pour_date(date_cible, signature: tuple) -> ds.ReportingData:
    """
    AJOUTE le 09/11/2026. Meme chargement qu'avant (photo du jour + N-1
    depuis l'archive + colonnes derivees), mais en cache : 'signature' ne
    sert qu'a la cle de cache (voir _signature_sources).
    """
    donnees_date = ds.resoudre_source_pour_date(date_cible)
    return ds.calculer_colonnes_derivees(donnees_date)


# --- Resolution de la source --------------------------------------------------
# LE CHARGEMENT REEL SE FAIT PLUS BAS, DANS LA BARRE LATERALE, juste apres
# le nouveau selecteur "Date du reporting" -- puisque c'est cette date,
# choisie par l'utilisateur, qui determine QUEL instantane charger.
#
# Ce que l'on pose ici n'est qu'un ETAT DE DEPART : une structure vide mais
# correctement typee, pour que les widgets de la barre laterale qui
# s'affichent AVANT le chargement reel (l'identite de connexion, notamment)
# ne plantent pas en lisant META une fraction de seconde trop tot.
import contrat as _contrat

_aujourdhui = date.today()
_tables_vides = {nom: _contrat.dataframe_vide(nom) for nom in _contrat.SCHEMAS}
donnees = ds.ReportingData(**_tables_vides, meta={
    "annee_n": _aujourdhui.year, "annee_n1": _aujourdhui.year - 1,
    "mois_reporting": _aujourdhui.month, "libelle_mois_reporting": "",
    "agences": ds.AGENCES, "perimetres": [ds.PERIMETRE_GLOBAL] + ds.AGENCES,
    "unite": "KDA", "source": "(chargement en attente)",
})
donnees = ds.calculer_colonnes_derivees(donnees)

META = donnees.meta
ANNEE_N = META["annee_n"]
ANNEE_N1 = META["annee_n1"]
MOIS_MAX = META["mois_reporting"]


# 5 bis. DONNEES METIER DEPOSEES  (CMP Ressources et LLD)
# ==============================================================================
# Ces deux blocs ne viennent pas de Cassiopae : ils sont deposes chaque mois
# par le metier. Le module magasin.py conserve l'historique de tous les
# depots ; le dashboard lit toujours la version consolidee.

magasin.preparer_dossiers()

# Premier lancement : on amorce l'historique avec les feuilles du classeur de
# reporting, pour ne pas afficher deux onglets vides en attendant le premier
# depot. Sans effet une fois l'historique constitue.
messages_amorcage = magasin.amorcer(CHEMIN_DEFAUT)

# Ramassage : tout classeur pose dans le dossier surveille est avale au
# demarrage. C'est la solution d'attente avant l'ouverture du depot au metier.
rapports_ramassage = magasin.ramasser_dossier()


@st.cache_data(ttl=60, show_spinner=False)
def charger_metier(signature: str):
    """
    Lit les tables CMP et LLD consolidees.

    'signature' change des qu'un depot est enregistre : c'est ce qui force
    le rafraichissement apres un import, sans avoir a vider tout le cache.
    """
    cmp_table = magasin.lire_cmp()
    lld_long = magasin.lire_lld()
    return cmp_table, lld_long


def signature_metier() -> str:
    """Empreinte de l'etat du magasin : nombre de depots et date du dernier."""
    j = magasin.journal()
    if j.empty:
        return "vide"
    return f"{len(j)}|{j['date_depot'].max()}"


CMP, LLD_LONG = charger_metier(signature_metier())

# NOTE (26/08/2026) : LLD n'est PLUS converti/assigne ici -- 'donnees' est
# entierement REMPLACE juste apres (voir 'donnees = ds.resoudre_source_
# pour_date(...)' plus bas, dans la barre laterale) : toute assignation
# faite ICI sur 'donnees.lld_flotte' etc. serait perdue avant meme
# d'atteindre les onglets. LLD est desormais alimente par l'instantane
# quotidien lui-meme (voir generer_instantane_quotidien.py, qui relit le
# meme CSV magasin.py et ecrit les 3 feuilles lld_* dans le classeur du
# jour) -- charger_instantane_quotidien() les lit normalement, comme
# n'importe quelle autre table du contrat.

ARRETE_CMP = magasin.date_arrete("cmp")
ARRETE_LLD = magasin.date_arrete("lld")


def jj_mm_aaaa(valeur) -> str:
    """Date au format francais, ou un tiret si elle est absente."""
    if valeur is None or pd.isna(valeur):
        return "—"
    return pd.Timestamp(valeur).strftime("%d/%m/%Y")


# ==============================================================================
# 7. BARRE LATERALE : LES FILTRES
# ==============================================================================

with st.sidebar:
    # CHANGE le 17/10/2026 (v2) : en-tete de LeaseCo repoting -- logo, nom de
    # l'application en Archivo etroit, ligne jaune LeaseCo dessous.
    st.markdown(
        f'<div class="marque">{logo(46)}<div>'
        f'<div class="marque-titre">LeaseCo One</div>'
        f'</div></div>',
        unsafe_allow_html=True)

    # --- Identite de l'utilisateur --------------------------------------------
    # Affichee en permanence et non repliee : savoir sous quelle identite on
    # consulte evite les malentendus quand plusieurs personnes se relaient sur
    # un meme poste, ce qui est frequent en agence.
    st.markdown(
        f'<div class="identite" style="margin-top:12px;">'
        f'<div class="identite-nom">{UTILISATEUR["nom"]}</div>'
        f'<div class="identite-role">'
        f'{auth_config.libelle_roles(UTILISATEUR["roles"])}</div>'
        f'</div>', unsafe_allow_html=True)

    if UTILISATEUR.get("source") == "desactivee":
        st.warning("Authentification désactivée. Tous les droits sont ouverts.")

    # Bouton de déconnexion : déplacé en haut à droite de la page
    # principale (voir juste avant le bandeau d'en-tête) -- convention la
    # plus courante, demandée par le métier.

    # --- Date du reporting ------------------------------------------------
    # Remplace l'ancien couple "Mois de reporting" + "Fraîcheur des
    # données (Arrêté mensuel / Temps réel)". Un seul geste desormais :
    # l'utilisateur choisit un JOUR, et le dashboard charge l'instantane
    # quotidien correspondant (voir data_source.resoudre_source_pour_date).
    #
    # Le N-1 ne s'active JAMAIS par un bouton : il apparait tout seul
    # quand -- et seulement quand -- la date choisie est le dernier jour
    # d'un mois deja clos. C'est la seule date ou l'instantane du jour
    # (mois en cours) et l'archive de l'an dernier (granularite mensuelle
    # uniquement) se recoupent proprement. Voir est_fin_de_mois_clos().
    st.markdown("### Date du reporting")

    # CORRIGE le 26/08/2026 : remplace st.date_input (calendrier natif) par
    # deux listes deroulantes -- le calendrier natif de Streamlit n'est pas
    # traduit en francais (limite confirmee de la bibliotheque, version
    # installee ici : 1.60.0, anterieure au correctif fusionne le 12/08/2026
    # cote Streamlit, meme la derniere version stable publiee a cette date
    # ne l'a pas). Solution independante de toute mise a jour : on construit
    # la date nous-memes, avec les noms de mois deja utilises partout
    # ailleurs dans l'app (_contrat.MOIS_FR).
    #
    # Memes bornes que l'ancien widget : uniquement l'annee en cours,
    # jusqu'a aujourd'hui -- pas besoin de liste deroulante pour l'annee,
    # elle n'a jamais qu'une seule valeur possible avec ces bornes.
    _aujourdhui = date.today()
    _annee_courante = _aujourdhui.year

    # CHANGE le 26/08/2026 : par defaut, le dashboard ouvre desormais sur
    # le DERNIER REPORTING MENSUEL ARCHIVE (mois deja clos, donnees
    # completes et N-1 disponible), plutot que sur la date du jour --
    # qui peut n'avoir qu'un instantane partiel ou vide (ex. base de
    # test figee sur un mois anterieur a aujourd'hui). Repli sur
    # aujourd'hui si aucune archive n'est trouvee, ou si la plus recente
    # n'est pas dans l'annee en cours (le selecteur ne couvre que
    # l'annee en cours, voir plus haut).
    _archive_recente = archive_mensuelle.archive_la_plus_recente(
        str(ds.DOSSIER_ARCHIVES_DEFAUT))
    if _archive_recente is not None and _archive_recente[0] == _annee_courante:
        _defaut_mois = _archive_recente[1]
    else:
        _defaut_mois = _aujourdhui.month

    mois_choisi = st.selectbox(
        "Mois", options=list(range(1, _aujourdhui.month + 1)),
        format_func=lambda m: _contrat.MOIS_FR[m - 1],
        index=_defaut_mois - 1, label_visibility="collapsed",
        key="mois_reporting_choisi")

    # CHANGE le 29/08/2026 : retrait du selecteur "Jour" -- le metier ne
    # doit plus choisir un jour precis dans le mois, uniquement le mois.
    # Le jour est desormais calcule automatiquement : le dernier jour
    # calendaire du mois choisi, SAUF si ce mois est le mois EN COURS
    # (pas encore termine), auquel cas on plafonne a aujourd'hui -- exact-
    # ement la meme regle de plafonnement qui existait deja pour borner le
    # widget "Jour", simplement plus besoin de widget pour l'exposer.
    _dernier_jour_mois = calendar.monthrange(_annee_courante, mois_choisi)[1]
    jour_choisi = (_aujourdhui.day if mois_choisi == _aujourdhui.month
                   else _dernier_jour_mois)

    date_choisie = date(_annee_courante, mois_choisi, jour_choisi)

    # CHANGE le 09/11/2026 (lenteur) : ce chargement etait refait a CHAQUE
    # clic (photo du jour + archive N-1 relue par openpyxl : ~1,5 s a chaque
    # fois). Il est maintenant garde en memoire tant que les fichiers ne
    # changent pas (voir _charger_pour_date et _signature_sources).
    donnees = _charger_pour_date(date_choisie, _signature_sources(date_choisie))

    META = donnees.meta
    ANNEE_N = META["annee_n"]
    ANNEE_N1 = META["annee_n1"]
    MOIS_MAX = META["mois_reporting"]
    AUCUNE_DONNEE = META.get("aucune_donnee", False)
    N1_DISPONIBLE = META.get("comparaison_n1_disponible", False)
    date_reelle = META.get("date_reporting_reelle") or date_choisie

    # CHANGE le 26/08/2026 : plus de repli sur un autre jour -- une date
    # sans instantane s'arrete ici, avec un message clair, plutot que de
    # continuer a afficher tous les onglets vides section par section.
    if AUCUNE_DONNEE:
        st.error(
            f"**Aucune donnée pour le {date_choisie.strftime('%d/%m/%Y')}.**\n\n"
            f"L'instantané quotidien n'a pas encore été généré pour cette "
            f"date, ou la tâche planifiée ne l'a pas produit ce jour-là. "
            f"Choisissez une autre date dans la barre latérale.")
        st.stop()

    if N1_DISPONIBLE:
        st.success("Fin de mois clos : comparatif " + str(ANNEE_N1) + " disponible.")
    else:
        st.caption(
            f"Comparatif {ANNEE_N1} indisponible pour cette date — "
            f"réservé au dernier jour d'un mois déjà clos.")

    # --- Perimetre ------------------------------------------------------------
    st.markdown("### Périmètre")
    perimetres = META["perimetres"]                      # ['LeaseCo', 'ALGER', ...]
    perimetre = st.selectbox(
        "Entité analysée",
        options=perimetres,
        format_func=ds.libelle,
        index=0,
        help="LeaseCo = consolidé des 14 agences. Les agences sont toujours "
             "visibles dans les graphiques comparatifs.",
    )

    agences_comparees = st.multiselect(
        "Agences des comparatifs",
        options=META["agences"],
        default=META["agences"],
        format_func=ds.libelle,
        help="Restreint les classements et les cartes de chaleur.",
    )
    if not agences_comparees:
        agences_comparees = META["agences"]

    # --- Fenetre d'analyse et Granularite ---------------------------------------
    # RETIRES DE L'INTERFACE le 26/08/2026 (juges peu utiles a l'usage) --
    # valeurs fixees au comportement par defaut qu'avaient ces deux
    # controles, pour ne rien casser dans le reste du fichier (filtrer_
    # temps() et agreger() en dependent a plusieurs endroits).
    mois_ref = MOIS_MAX
    mois_debut, mois_fin = 1, mois_ref
    granularite = "Mensuel"

    # --- Produits -------------------------------------------------------------
    st.markdown("### Produits")
    produits = st.multiselect(
        "Familles de produits",
        options=ds.PRODUITS, default=ds.PRODUITS,
        help="Le total « Global » reste calculé sur les trois familles.",
    )
    if not produits:
        produits = ds.PRODUITS


    # --- Affichage ------------------------------------------------------------
    st.markdown("### Affichage")
    comparer_n1 = st.toggle(
        f"Comparer à {ANNEE_N1}", value=N1_DISPONIBLE, disabled=not N1_DISPONIBLE,
        help="Activable uniquement quand la date choisie est le dernier "
             "jour d'un mois clos — c'est la seule où l'an dernier est "
             "connu avec la même granularité.")
    montrer_tables = st.toggle("Tableaux sous les graphiques", value=False,
                               help="Les tableaux restent accessibles par "
                                    "l'onglet « Données » et par export.")

    tableaux_actifs = st.multiselect(
        "Tableaux du reporting",
        options=ds.TITRES_TABLEAUX,
        default=ds.TITRES_TABLEAUX,
        help="Masque les blocs dont vous n'avez pas besoin, avec les libellés "
             "exacts du classeur.",
    )
    if not tableaux_actifs:
        tableaux_actifs = ds.TITRES_TABLEAUX

    # --- Theme ----------------------------------------------------------------
    # La cle "theme_choisi" est lue tout en haut du script, avant l'injection
    # du CSS. Streamlit relance le script a chaque changement de widget : le
    # nouveau theme est donc pris en compte immediatement, sans bouton de
    # validation ni rechargement de page.
    st.radio(
        "Thème d'affichage",
        options=["Automatique", "Clair", "Sombre"],
        key="theme_choisi",
        on_change=_memoriser_theme,
        horizontal=True,
        help="Automatique suit le réglage de votre navigateur ou de Windows. "
             "Le thème sombre repose les yeux en consultation prolongée ; "
             "préférez le clair pour les impressions et les projections en "
             "salle, où un fond sombre passe mal.",
    )

    st.markdown("---")
    # On affiche les DATES D'ARRETE, jamais le nom du fichier source.
    # Deux raisons : un utilisateur metier n'a que faire d'un nom de classeur,
    # et cette mention deviendra fausse le jour ou la source sera SQL. Ce qui
    # compte pour lire un chiffre, c'est sa date d'arrete.
    st.caption(f"CMP Ressources : {jj_mm_aaaa(ARRETE_CMP)}  \n"
               f"LLD : {jj_mm_aaaa(ARRETE_LLD)}  \n"
               f"Unité : montants en KDA")


# Les fonctions definies plus haut (badges) lisent ces variables globales.
MOIS_REF_GLOBAL = mois_ref
ANNEE_N_GLOBAL = ANNEE_N


def actif(titre: str) -> bool:
    """Le bloc doit-il etre affiche ? (filtre « Tableaux du reporting »)"""
    return titre in tableaux_actifs


# ==============================================================================
# 8. PREPARATION DES DONNEES FILTREES
# ==============================================================================

def filtrer_temps(df: pd.DataFrame) -> pd.DataFrame:
    """Restreint une table a la fenetre de mois choisie."""
    if df.empty or "mois_num" not in df.columns:
        return df
    return df[(df["mois_num"] >= mois_debut) & (df["mois_num"] <= mois_fin)].copy()


def agreger(df: pd.DataFrame, cles: list[str],
            somme: tuple = (), moyenne: tuple = ()) -> pd.DataFrame:
    """
    Applique la granularite choisie a une table mensuelle.

    - Mensuel     : rien a faire, on ajoute juste un libelle d'axe
    - Cumulé      : somme glissante depuis janvier (moyenne glissante pour les taux)
    - Trimestriel : regroupement par trimestre

    Les montants se somment, les taux se moyennent : cumuler des pourcentages
    n'a aucun sens et produirait des ratios de 700 %.
    """
    if df.empty:
        # Un DataFrame vide n'a jamais rencontre ce chemin tant que la
        # source etait toujours l'Excel (au moins une ligne partout).
        # Depuis que l'application peut demarrer sans aucune source
        # chargee (voir le repli sans classeur), il faut renvoyer un
        # DataFrame vide qui porte quand meme les colonnes "periode" et
        # "ordre" : sans elles, un .sort_values("ordre") en aval leve un
        # KeyError meme sur zero ligne.
        vide = df.copy()
        vide["periode"] = pd.Series(dtype="object")
        vide["ordre"] = pd.Series(dtype="float")
        return vide
    d = df.sort_values(list(cles) + ["mois_num"]).copy()

    if granularite == "Mensuel":
        d["periode"] = d["mois_num"].map(lambda m: ds.MOIS_COURT[m - 1])
        d["ordre"] = d["mois_num"]
        return d

    if granularite == "Cumulé":
        for col in somme:
            d[col] = d.groupby(list(cles), dropna=False)[col].cumsum()
        for col in moyenne:
            d[col] = (d.groupby(list(cles), dropna=False)[col]
                        .transform(lambda s: s.expanding().mean()))
        d["periode"] = d["mois_num"].map(lambda m: f"→{ds.MOIS_COURT[m - 1]}")
        d["ordre"] = d["mois_num"]
        return d

    # Trimestriel
    d["trimestre"] = ((d["mois_num"] - 1) // 3) + 1
    regles = {c: "sum" for c in somme}
    regles.update({c: "mean" for c in moyenne})
    res = d.groupby(list(cles) + ["trimestre"], as_index=False, dropna=False).agg(regles)
    res["periode"] = "T" + res["trimestre"].astype(str)
    res["ordre"] = res["trimestre"]
    return res


# --- Sous-ensembles utilises partout -----------------------------------------
COM = donnees.commercial
BUD = donnees.budget

PORTE = donnees.portefeuille

com_per = COM[COM["agence"] == perimetre].copy()          # perimetre selectionne
com_per_f = filtrer_temps(com_per)

stock_per = filtrer_temps(donnees.stock[donnees.stock["agence"] == perimetre])
enc_per = filtrer_temps(donnees.encours[donnees.encours["agence"] == perimetre])
rec_per = filtrer_temps(donnees.recouvrement[donnees.recouvrement["agence"] == perimetre])
ctx_per = filtrer_temps(donnees.contentieux[donnees.contentieux["agence"] == perimetre])
porte_per = PORTE[PORTE["agence"] == perimetre].sort_values("ordre")


def cumul_bloc(agence: str, bloc: str, produit: str = "Global",
               jusqua: int | None = None) -> tuple[float, float]:
    """
    Realise cumule (annee N, annee N-1) d'un bloc, du mois 1 au mois choisi.

    Renvoie un couple (N, N-1). On recalcule systematiquement plutot que de
    lire la ligne « Cumul » d'Excel : c'est la garantie que le chiffre affiche
    correspond exactement a la periode selectionnee par l'utilisateur.
    """
    borne = jusqua if jusqua is not None else mois_ref
    sel = COM[(COM["agence"] == agence) & (COM["bloc"] == bloc)
              & (COM["produit"] == produit) & (COM["mois_num"] <= borne)]
    return float(sel["valeur_n"].sum()), float(sel["valeur_n1"].sum())


def valeur_mois(df: pd.DataFrame, colonne: str, mois: int | None = None):
    """Valeur d'une colonne pour un mois donne (NaN si absente)."""
    m = mois if mois is not None else mois_ref
    sel = df[df["mois_num"] == m]
    if sel.empty:
        return np.nan
    return float(sel[colonne].iloc[0])


# ==============================================================================
# 9. BANDEAU D'EN-TETE
# ==============================================================================

# Bouton de deconnexion, en haut a droite -- convention la plus courante
# (demandee par le metier), plutot que dans la barre laterale comme avant.
# Le bandeau ci-dessous est du HTML pur (st.markdown) : un vrai bouton
# Streamlit ne peut pas y etre injecte directement, d'ou ce petit "en-tete"
# separe juste au-dessus, avec une colonne etroite alignee a droite -- une
# marge negative (voir le CSS ".barre-deconnexion") le colle visuellement
# au bandeau plutot que de laisser un espace entre les deux.
# Le bandeau ci-dessous est du HTML pur (st.markdown) : un vrai bouton
# Streamlit ne peut pas y etre injecte directement, d'ou ce petit "en-tete"
# separe juste au-dessus. CORRIGE le 29/08/2026 : plus de st.columns()
# pour le pousser a droite (ca reservait une large colonne invisible,
# donc un grand vide horizontal) -- l'alignement a droite se fait
# desormais uniquement en CSS (margin-left: auto sur un bloc de largeur
# "fit-content"), qui n'occupe que la largeur reelle du bouton.
if UTILISATEUR.get("source") != "desactivee":
    col1, col2 = st.columns([4, 1])  # 80% vide, 20% à droite

    with col2:
        if st.button("Se déconnecter", key="deconnexion", width="stretch"):
            auth_ldap.journaliser_connexion(
                UTILISATEUR["login"], True, "deconnexion volontaire",
                UTILISATEUR["roles"], UTILISATEUR.get("source", "")
            )
            _supprimer_session_persistante(st.session_state.get("_jeton_session"))
            st.session_state.pop("utilisateur", None)
            st.session_state.pop("derniere_activite", None)
            st.session_state.pop("_jeton_session", None)
            st.query_params.pop("s", None)
            st.rerun()

st.markdown(f"""
<div class="bandeau">
  <div>
    <div class="bandeau-titre">Reporting Mensuel</div>
    <div class="bandeau-sous">Arrêté au {ds.MOIS_FR[mois_ref - 1]} {ANNEE_N}
        &nbsp;·&nbsp; Comparatif {ANNEE_N1} &nbsp;·&nbsp; Montants en KDA</div>
  </div>
  <div class="bandeau-droite">
    <span class="bandeau-perimetre">{ds.libelle(perimetre)}</span><br>
    Fenêtre : {ds.MOIS_FR[mois_debut - 1]} → {ds.MOIS_FR[mois_fin - 1]}<br>
    Granularité : {granularite}<br>
    <span style="opacity:.72;font-size:.74rem">
      CMP Ressources arrêté au {jj_mm_aaaa(ARRETE_CMP)}
      &nbsp;·&nbsp; LLD arrêté au {jj_mm_aaaa(ARRETE_LLD)}
    </span>
  </div>
</div>
""", unsafe_allow_html=True)

# Retour visible des versements automatiques faits au demarrage.
for message in messages_amorcage:
    st.caption(f"Initialisation : {message}")
for rapport in rapports_ramassage:
    if rapport["domaines"]:
        noms = ", ".join(d["domaine"] for d in rapport["domaines"])
        st.success(f"Fichier « {rapport['fichier']} » intégré automatiquement "
                   f"({noms}).")
    for erreur in rapport["erreurs"]:
        st.warning(f"« {rapport['fichier']} » : {erreur}")


# --- Onglets et droits d'acces ------------------------------------------------
# Les 11 onglets sont toujours créés, pour que la barre d'onglets garde la même
# forme d'un utilisateur à l'autre et que les index du code restent stables.
# Ce qui change, c'est leur CONTENU : un onglet non autorisé affiche un message
# et ne déclenche aucun calcul.
#
# Choix assumé : montrer qu'un onglet existe sans y donner accès est plus
# honnête que de le faire disparaître. Un utilisateur qui a besoin du CMP sait
# alors qu'il doit demander un droit, au lieu de croire que la fonction
# n'existe pas.
NOMS_ONGLETS = [
    "Vue d'ensemble", "Approbations", "Mises en force", "Stock & Encours",
    "Recouvrement", "Qualité d'acceptation", "CMP Ressources", "LLD",
    "Budget & Écarts", "Données", "Alimentation",
]

ONGLETS_VISIBLES = {i for i, nom in enumerate(NOMS_ONGLETS)
                    if nom in ONGLETS_AUTORISES}


def acces_refuse() -> None:
    """Message affiché à la place du contenu d'un onglet non autorisé."""
    st.info(
        f"**Accès non autorisé.** Cet onglet n'est pas accessible avec votre "
        f"rôle ({auth_config.libelle_roles(UTILISATEUR['roles'])}). "
        f"Adressez-vous à la DSI si vous avez besoin de cette information.")


# AJOUTE le 18/10/2026 : onglet « Administration », en DERNIERE position.
# Contrairement aux autres onglets, il n'est meme pas affiche aux personnes
# qui n'y ont pas droit (droits "administrer" ou "voir_audit" dans
# auth_config.py) : il n'a rien a montrer au metier.
ONGLET_ADMIN = DROITS.get("administrer", False) or DROITS.get("voir_audit", False)

# CHANGE le 09/11/2026 (lenteur) : avant, CHAQUE clic recalculait les 12
# onglets (une cinquantaine de graphiques), meme invisibles. Avec
# on_change="rerun", Streamlit ne calcule que l'onglet ouvert : changer
# d'onglet relance la page, et chaque bloc ci-dessous commence par
# « if _onglet_ouvert(n): ». key= garde l'onglet choisi d'un clic a l'autre.
onglets = st.tabs(NOMS_ONGLETS + (["Administration"] if ONGLET_ADMIN else []),
                  key="onglet_actif", on_change="rerun")


def _onglet_ouvert(numero: int) -> bool:
    """Vrai si l'onglet numero 'numero' est celui affiche."""
    return bool(onglets[numero].open)


# ==============================================================================
# ONGLET 1 — VUE D'ENSEMBLE
# ==============================================================================
with onglets[0]:
    if _onglet_ouvert(0):
        # Les onglets sont crees pour tout le monde, mais leur contenu
        # n'est calcule que si le role de l'utilisateur y donne droit.
        # Le test est ici, avant tout calcul : un onglet interdit ne
        # declenche aucune lecture de donnees.
        if 0 not in ONGLETS_VISIBLES:
            acces_refuse()
        else:

            # ---- Rangee 1 : la production ------------------------------------------
            appro_n, appro_n1 = cumul_bloc(perimetre, "Approbations")
            mef_n, mef_n1 = cumul_bloc(perimetre, "Mises en force")
            transfo = mef_n / appro_n if appro_n else np.nan
            transfo_n1 = mef_n1 / appro_n1 if appro_n1 else np.nan

            bud = BUD[(BUD["agence"] == perimetre) & (BUD["produit"] == "Global")]
            bud_appro = float(bud[bud["bloc"] == "Approbations"]["budget_annuel"].sum())
            bud_appro_cumul = bud_appro * mois_ref / 12 if bud_appro else np.nan
            real_appro = appro_n / bud_appro_cumul if bud_appro_cumul else np.nan

            ligne_kpi([
                carte_kpi("Approbations cumulées", montant(appro_n),
                          f"contre {montant(appro_n1)} en {ANNEE_N1}",
                          delta=ds.variation(appro_n, appro_n1), sens="positif",
                          icone_nom="courbe", accent=BLEU),
                carte_kpi("Mises en force cumulées", montant(mef_n),
                          f"contre {montant(mef_n1)} en {ANNEE_N1}",
                          delta=ds.variation(mef_n, mef_n1), sens="positif",
                          icone_nom="contrat", accent=TEAL),
                carte_kpi("Taux de transformation", pct(transfo),
                          f"MEF / approbations · {pct(transfo_n1)} en {ANNEE_N1}",
                          delta=transfo - transfo_n1 if not _est_vide(transfo_n1) else None,
                          delta_texte=points((transfo - transfo_n1) * 100)
                          if not _est_vide(transfo_n1) else None,
                          sens="positif", icone_nom="balance", accent=POURPRE),
                carte_kpi("Réalisation du budget", pct(real_appro),
                          f"budget prorata {mois_ref}/12 : {montant(bud_appro_cumul)}",
                          delta=(real_appro - 1) if not _est_vide(real_appro) else None,
                          sens="positif", icone_nom="budget", accent=JAUNE),
            ])

            st.write("")

            # ---- Rangee 2 : le risque et l'encours ----------------------------------
            encours_n = valeur_mois(donnees.encours[donnees.encours["agence"] == perimetre],
                                    "encours_n")
            encours_n1 = valeur_mois(donnees.encours[donnees.encours["agence"] == perimetre],
                                     "encours_n1")

            risque_total = float(porte_per["risque_total"].sum())
            part_saine = (float(porte_per[porte_per["sain"]]["risque_total"].sum()) / risque_total
                          if risque_total else np.nan)
            impayes = float(porte_per["impayes"].sum())
            nb_clients = float(porte_per["nb_clients"].sum())

            rec_cumul = donnees.recouvrement[
                (donnees.recouvrement["agence"] == perimetre)
                & (donnees.recouvrement["mois_num"] <= mois_ref)]
            ratio_rec = (rec_cumul["encaissements"].sum() / rec_cumul["facturation"].sum()
                         if rec_cumul["facturation"].sum() else np.nan)

            q_glob = donnees.qualite[(donnees.qualite["agence"] == perimetre)
                                     & (donnees.qualite["produit"] == "Tous Produits")
                                     & (donnees.qualite["mois_num"] == mois_ref)]
            q_t = float(q_glob["t"].iloc[0]) if not q_glob.empty else np.nan
            q_t1 = float(q_glob["t_1"].iloc[0]) if not q_glob.empty else np.nan

            ligne_kpi([
                carte_kpi("Encours productif", montant(encours_n),
                          f"{ds.MOIS_FR[mois_ref - 1]} · {montant(encours_n1)} en {ANNEE_N1}",
                          delta=ds.variation(encours_n, encours_n1), sens="positif",
                          icone_nom="monnaie", accent=BLEU_NUIT),
                carte_kpi("Portefeuille sain", pct(part_saine),
                          f"{entier(nb_clients)} clients · risque {montant(risque_total)}",
                          delta=None, sens="positif", icone_nom="risque", accent=VERT),
                carte_kpi("Impayés du portefeuille", montant(impayes),
                          f"{pct(impayes / risque_total if risque_total else np.nan)} du risque total",
                          delta=None, sens="negatif", icone_nom="alerte", accent=ROUGE),
                carte_kpi("Recouvrement amiable", pct(ratio_rec),
                          f"encaissements / facturation cumulés",
                          delta=(ratio_rec - 1) if not _est_vide(ratio_rec) else None,
                          sens="positif", icone_nom="balance", accent=AMBRE),
            ])

            # ---- Production mensuelle : approbations vs mises en force ---------------
            titre_section("Production mensuelle et transformation", "courbe",
                          "Barres : volumes approuvés et mis en force. "
                          "Ligne : part des approbations effectivement mise en force.")

            base = com_per_f[(com_per_f["produit"] == "Global")
                             & (com_per_f["bloc"].isin(["Approbations", "Mises en force"]))]
            if base.empty:
                graphe_vide()
            else:
                pivot = base.pivot_table(index="mois_num", columns="bloc",
                                         values="valeur_n", aggfunc="sum")
                pivot_n1 = base.pivot_table(index="mois_num", columns="bloc",
                                            values="valeur_n1", aggfunc="sum")
                etiquettes = [ds.MOIS_COURT[m - 1] for m in pivot.index]
                # ds.ratio() convertit d'abord en numerique (pd.to_numeric) avant de
                # diviser : indispensable des qu'une colonne provient du SQL, ou un
                # None Python (plutot qu'un NaN numpy) suffit a faire garder a
                # pandas un dtype 'object'. Sur ce dtype, une division au hasard
                # tombe sur un 0/0 traite en Python pur -> ZeroDivisionError, la
                # ou un dtype float aurait proprement renvoye inf. Vu en test reel
                # le 21/08/2026 des le premier branchement SQL.
                taux_transfo = ds.ratio(pivot.get("Mises en force"),
                                        pivot.get("Approbations"))

                fig = go.Figure()
                if comparer_n1:
                    fig.add_bar(x=etiquettes, y=pivot_n1.get("Approbations"),
                                name=f"Approbations {ANNEE_N1}", marker_color=BLEU_CLAIR,
                                marker_line_width=0, opacity=.75)
                fig.add_bar(x=etiquettes, y=pivot.get("Approbations"),
                            name=f"Approbations {ANNEE_N}", marker_color=BLEU)
                fig.add_bar(x=etiquettes, y=pivot.get("Mises en force"),
                            name=f"Mises en force {ANNEE_N}", marker_color=TEAL)
                fig.add_scatter(x=etiquettes, y=taux_transfo, name="Taux de transformation",
                                yaxis="y2", mode="lines+markers",
                                line=dict(color=JAUNE, width=3),
                                marker=dict(size=8, symbol="diamond",
                                            line=dict(color=SURFACE, width=1.5)))
                fig.update_layout(
                    barmode="group",
                    yaxis2=dict(overlaying="y", side="right", tickformat=".0%",
                                showgrid=False, range=[0, 1.4],
                                title=dict(text="Taux de transformation",
                                           font=dict(size=11, color=ARDOISE))),
                )
                afficher(styler(fig, 400, "KDA"))

            # ---- Décomposition de la variation --------------------------------------
            colg, cold = st.columns([1, 1], gap="medium")

            with colg:
                # CHANGE le 30/08/2026, a la demande du metier : ce graphique ne
                # montrait que les Approbations decomposees par produit. Le metier
                # veut desormais voir Approbations ET Mises en force ensemble,
                # chacune en N-1 et N -- un graphique en barres groupees convient
                # mieux qu'une cascade pour ce type de comparaison a deux blocs.
                titre_section("Approbations et Mises en force — N-1 vs N", "balance",
                              f"Comparaison {ANNEE_N1} / {ANNEE_N}, cumulé depuis janvier, "
                              f"périmètre {ds.libelle(perimetre)}.")
                appro_n, appro_n1 = cumul_bloc(perimetre, "Approbations")
                mef_n, mef_n1 = cumul_bloc(perimetre, "Mises en force")

                fig = go.Figure()
                fig.add_bar(name=str(ANNEE_N1), x=["Approbations", "Mises en force"],
                           y=[appro_n1, mef_n1], marker_color=BLEU_CLAIR,
                           text=[montant(appro_n1), montant(mef_n1)], textposition="outside")
                fig.add_bar(name=str(ANNEE_N), x=["Approbations", "Mises en force"],
                           y=[appro_n, mef_n], marker_color=BLEU_NUIT,
                           text=[montant(appro_n), montant(mef_n)], textposition="outside")
                fig.update_layout(barmode="group", hovermode="closest")
                fig.update_yaxes(title=dict(text="KDA"))
                afficher(styler(fig, 360, "KDA", legende=True))

            with cold:
                titre_section("Structure du risque", "risque",
                              f"Répartition du risque total au {ds.MOIS_FR[mois_ref - 1]}.")
                if porte_per.empty or not actif("Structure du portefeuille"):
                    graphe_vide()
                else:
                    total_risque = porte_per["risque_total"].sum()
                    # CHANGE le 30/08/2026 : le pourcentage de "Write off" (une part
                    # generalement minuscule) encombrait le graphique a la demande du
                    # metier -- on passe d'un texte automatique ("percent") a un
                    # texte manuel par part, vide pour Write off specifiquement, tout
                    # en gardant la part elle-meme visible dans le donut.
                    textes_parts = [
                        "" if cat == "Write off" else pct(v / total_risque, 1)
                        for cat, v in zip(porte_per["categorie"], porte_per["risque_total"])
                    ]
                    fig = go.Figure(go.Pie(
                        labels=porte_per["categorie"], values=porte_per["risque_total"],
                        hole=.58, sort=False, direction="clockwise",
                        marker=dict(colors=[COULEUR_RISQUE.get(c, ARDOISE)
                                            for c in porte_per["categorie"]],
                                    line=dict(color=SURFACE, width=2)),
                        # CHANGE le 30/08/2026 : "textinfo=percent" seul, avec le texte
                        # A L'INTERIEUR de chaque part, faisait disparaitre silencieusement
                        # le pourcentage des petites parts (Contentieux notamment) -- Plotly
                        # omet le texte quand la part est trop fine pour qu'il y tienne. En
                        # placant le texte A L'EXTERIEUR (ligne de rappel), meme les parts
                        # les plus fines restent lisibles.
                        text=textes_parts, textinfo="text", textposition="outside",
                        textfont=dict(size=11, color=TEXTE_FORT),
                        hovertemplate="%{label}<br>%{value:,.0f} KDA — %{percent}<extra></extra>",
                    ))
                    fig.add_annotation(text=f"<b>{pct(part_saine, 1)}</b><br>"
                                            f"<span style='font-size:10px'>sain</span>",
                                       showarrow=False, font=dict(size=20, color=BLEU_NUIT))
                    fig.update_layout(hovermode=False,
                                      legend=dict(orientation="v", x=1.0, y=.5,
                                                  xanchor="left", yanchor="middle",
                                                  font=dict(size=10.5)))
                    afficher(styler(fig, 360, legende=True))

            # ---- Positionnement des agences -----------------------------------------
            if perimetre == ds.PERIMETRE_GLOBAL:
                titre_section("Positionnement des agences", "banque",
                              "Chaque bulle est une agence, positionnée selon 3 indicateurs "
                              "distincts — le détail de chacun est expliqué juste en dessous.")

                pts = []
                for ag in agences_comparees:
                    # CHANGE le 30/08/2026, a la demande du metier : la variation
                    # horizontale se base desormais sur les Mises en force, pas les
                    # Approbations.
                    n, n1 = cumul_bloc(ag, "Mises en force")
                    r = donnees.recouvrement[(donnees.recouvrement["agence"] == ag)
                                             & (donnees.recouvrement["mois_num"] <= mois_ref)]
                    ratio = (r["encaissements"].sum() / r["facturation"].sum()
                             if r["facturation"].sum() else np.nan)
                    e = donnees.encours[(donnees.encours["agence"] == ag)
                                        & (donnees.encours["mois_num"] == mois_ref)]
                    enc = float(e["encours_n"].iloc[0]) if not e.empty else np.nan
                    pts.append({"agence": ds.libelle(ag), "var": ds.variation(n, n1),
                                "ratio": ratio, "encours": enc, "mef": n})

                dfp = pd.DataFrame(pts).dropna(subset=["var", "ratio", "encours"])
                if dfp.empty:
                    graphe_vide()
                else:
                    fig = go.Figure(go.Scatter(
                        x=dfp["var"], y=dfp["ratio"], mode="markers+text",
                        text=dfp["agence"], textposition="top center",
                        textfont=dict(size=10, color=BLEU_NUIT),
                        marker=dict(size=dfp["encours"], sizemode="area",
                                    sizeref=2. * dfp["encours"].max() / (48 ** 2), sizemin=6,
                                    color=dfp["var"], colorscale=[[0, ROUGE], [.5, JAUNE], [1, TEAL]],
                                    line=dict(color=SURFACE, width=1.5),
                                    colorbar=dict(title=dict(text="Var. N/N-1", side="right",
                                                             font=dict(size=10)),
                                                  tickformat=".0%", thickness=12, len=.7)),
                        customdata=np.stack([dfp["encours"], dfp["mef"]], axis=-1),
                        hovertemplate=("<b>%{text}</b><br>① Variation mises en force : %{x:.1%}"
                                       "<br>② Ratio recouvrement : %{y:.1%}"
                                       "<br>③ Encours : %{customdata[0]:,.0f} KDA"
                                       "<br>Mises en force : %{customdata[1]:,.0f} KDA<extra></extra>"),
                    ))
                    fig.add_vline(x=0, line=dict(color=ARDOISE, width=1, dash="dot"))
                    fig.add_hline(y=1, line=dict(color=ARDOISE, width=1, dash="dot"))
                    fig.update_xaxes(tickformat=".0%",
                                     title=dict(text="① Variation des mises en force N / N-1"))
                    fig.update_yaxes(tickformat=".0%",
                                     title=dict(text="② Ratio de recouvrement cumulé"))
                    fig.update_layout(hovermode="closest")
                    afficher(styler(fig, 470, legende=False))
                    # AJOUTE le 30/08/2026 : le metier n'arrivait pas a deviner ce que
                    # chaque axe representait a partir de la seule legende courte du
                    # titre -- explication numerotee, visible par defaut (pas cachee
                    # dans un menu depliant), avec les VRAIS calculs en clair.
                    st.markdown(f"""
                <div style="background:{SURFACE_2}; border:1px solid {BORDURE};
                            border-radius:6px; padding:12px 16px; margin-top:-6px;
                            font-size:.82rem; color:{TEXTE_DOUX}; line-height:1.7;">
                <b style="color:{TEXTE_FORT};">Comment lire ce graphique :</b><br>
                <b>① Horizontal — Dynamique commerciale</b> : évolution des
                Mises en force de l'agence par rapport à l'an dernier, cumulée
                depuis janvier. À droite du trait pointillé vertical = plus de
                dossiers mis en force qu'il y a un an.<br>
                <b>② Vertical — Performance de recouvrement</b> : part de ce qui a
                été facturé et qui a été réellement encaissé, cumulé depuis
                janvier (encaissements ÷ facturation). Au-dessus du trait
                pointillé horizontal (100%) = l'agence encaisse plus qu'elle ne
                facture sur la période.<br>
                <b>③ Taille de la bulle — Encours productif</b> du mois en cours :
                plus la bulle est grosse, plus l'agence pèse en volume
                financier.<br>
                <b>Couleur</b> : reprend l'indicateur ① (rouge = en baisse,
                vert = en hausse), pour le voir d'un coup d'œil en plus de la
                position.<br>
                <b>Zone en haut à droite ("zone de performance")</b> : agences qui
                développent leur activité commerciale <i>et</i> qui recouvrent
                plus qu'elles ne facturent, les deux en même temps.
                </div>
                """, unsafe_allow_html=True)
                    if montrer_tables:
                        bloc_donnees(dfp, "Positionnement des agences", "positionnement")


# ==============================================================================
# ONGLET 2 — APPROBATIONS
# ==============================================================================
with onglets[1]:
    if _onglet_ouvert(1):
        # Les onglets sont crees pour tout le monde, mais leur contenu
        # n'est calcule que si le role de l'utilisateur y donne droit.
        # Le test est ici, avant tout calcul : un onglet interdit ne
        # declenche aucune lecture de donnees.
        if 1 not in ONGLETS_VISIBLES:
            acces_refuse()
        else:
            if not actif("Approbations"):
                st.info("Le tableau « Approbations » est masqué dans les filtres.")
            else:
                titre_section("Approbations", "courbe")

                cartes = []
                for p in produits + ["Global"]:
                    n, n1 = cumul_bloc(perimetre, "Approbations", p)
                    nom_icone = {"Leasing Auto": "auto", "Leasing Mobilier": "mobilier",
                                 "Leasing Immobilier": "immobilier"}.get(p, "banque")
                    cartes.append(carte_kpi(
                        p, montant(n), f"{ANNEE_N1} : {montant(n1)}",
                        delta=ds.variation(n, n1) if comparer_n1 else None,
                        sens="positif", icone_nom=nom_icone,
                        accent=COULEUR_PRODUIT.get(p, BLEU)))
                ligne_kpi(cartes)

                # --- Evolution mensuelle N vs N-1 -----------------------------------
                st.write("")
                base = com_per_f[(com_per_f["bloc"] == "Approbations")
                                 & (com_per_f["produit"] == "Global")]
                agg = agreger(base, ["agence"], somme=("valeur_n", "valeur_n1"))

                if agg.empty:
                    graphe_vide()
                else:
                    agg = agg.sort_values("ordre")
                    var = ds.variation(agg["valeur_n"], agg["valeur_n1"])
                    fig = go.Figure()
                    if comparer_n1:
                        fig.add_bar(x=agg["periode"], y=agg["valeur_n1"], name=str(ANNEE_N1),
                                    marker_color=BLEU_CLAIR, marker_line_width=0)
                    fig.add_bar(x=agg["periode"], y=agg["valeur_n"], name=str(ANNEE_N),
                                marker_color=BLEU)
                    if comparer_n1:
                        fig.add_scatter(x=agg["periode"], y=var, name="Variation N/N-1",
                                        yaxis="y2", mode="lines+markers",
                                        line=dict(color=JAUNE, width=2.5, dash="dot"),
                                        marker=dict(size=7))
                        fig.update_layout(yaxis2=dict(overlaying="y", side="right",
                                                      tickformat=".0%", showgrid=False,
                                                      zeroline=True, zerolinecolor="#C7D0DA"))
                    fig.update_layout(barmode="group",
                                      title=f"Approbations — évolution {granularite.lower()}")
                    afficher(styler(fig, 400, "KDA"))
                    if montrer_tables:
                        bloc_donnees(agg[["periode", "valeur_n", "valeur_n1"]]
                                     .rename(columns={"periode": "Période",
                                                      "valeur_n": f"{ANNEE_N} (KDA)",
                                                      "valeur_n1": f"{ANNEE_N1} (KDA)"}),
                                     "Approbations", "appro_evolution")

                # --- Mix produits ----------------------------------------------------
                # CHANGE le 30/08/2026, a la demande du metier : "Composition par
                # famille de produits" (aires empilees) retiree, jugee redondante
                # avec d'autres vues du produit. "Poids relatif au mois arrete"
                # prend desormais toute la largeur a la place.
                titre_section("Poids relatif au mois arrêté", "balance",
                              f"Répartition des approbations de {ds.MOIS_FR[mois_ref - 1]}.")
                part = com_per[(com_per["bloc"] == "Approbations")
                               & (com_per["produit"].isin(produits))
                               & (com_per["mois_num"] == mois_ref)]
                if part.empty or part["valeur_n"].sum() == 0:
                    graphe_vide()
                else:
                    total_part = part["valeur_n"].sum()
                    # AJOUTE le 30/08/2026 : le pourcentage de chaque produit dans le
                    # total du mois, en plus du montant brut deja affiche.
                    fig = go.Figure(go.Bar(
                        x=part["valeur_n"], y=[p.replace("Leasing ", "") for p in part["produit"]],
                        orientation="h",
                        marker=dict(color=[COULEUR_PRODUIT[p] for p in part["produit"]]),
                        text=[f"{montant(v)} ({pct(v / total_part, 1)})" for v in part["valeur_n"]],
                        textposition="auto", textfont=dict(size=11, color="#FFFFFF"),
                    ))
                    fig.update_layout(hovermode="y")
                    afficher(styler(fig, 380, "KDA", legende=False))

                # --- Comparatif agences ---------------------------------------------
                if perimetre == ds.PERIMETRE_GLOBAL:
                    titre_section("Classement des agences", "banque",
                                  f"Approbations cumulées. Point clair : {ANNEE_N1}. "
                                  f"Point foncé : {ANNEE_N}. La longueur du trait est l'écart.")
                    lignes = []
                    for ag in agences_comparees:
                        n = sum(cumul_bloc(ag, "Approbations", p)[0] for p in produits)
                        n1 = sum(cumul_bloc(ag, "Approbations", p)[1] for p in produits)
                        lignes.append({"agence": ds.libelle(ag), "n": n, "n1": n1,
                                       "var": ds.variation(n, n1)})
                    dfa = pd.DataFrame(lignes).sort_values("n")
                    # CORRIGE le 30/08/2026 : les points N-1 etaient conditionnes
                    # par "comparer_n1" (le bouton) -- desormais bases sur la
                    # presence reelle de la donnee, comme pour Encours par agence.
                    n1_disponible = dfa["n1"].notna().any()

                    fig = go.Figure()
                    for _, r in dfa.iterrows():
                        fig.add_scatter(x=[r["n1"], r["n"]], y=[r["agence"], r["agence"]],
                                        mode="lines", showlegend=False,
                                        line=dict(color=TEAL if r["n"] >= r["n1"] else ROUGE,
                                                  width=3), hoverinfo="skip")
                    if n1_disponible:
                        fig.add_scatter(x=dfa["n1"], y=dfa["agence"], mode="markers",
                                        name=str(ANNEE_N1),
                                        marker=dict(size=11, color=BLEU_CLAIR,
                                                    line=dict(color=SURFACE, width=1.5)),
                                        hovertemplate="%{y} — %{x:,.0f} KDA<extra>"
                                                      + str(ANNEE_N1) + "</extra>")
                    fig.add_scatter(x=dfa["n"], y=dfa["agence"], mode="markers",
                                    name=str(ANNEE_N),
                                    marker=dict(size=13, color=BLEU_NUIT,
                                                line=dict(color=SURFACE, width=1.5)),
                                    hovertemplate="%{y} — %{x:,.0f} KDA<extra>"
                                                  + str(ANNEE_N) + "</extra>")
                    if n1_disponible:
                        # CORRIGE le 30/08/2026 : meme correctif que Encours par
                        # agence -- le pourcentage se colle desormais au point le
                        # PLUS A DROITE (max des deux valeurs), pas toujours au
                        # point N, pour rester lisible meme quand N < N-1.
                        x_texte = np.maximum(dfa["n"], dfa["n1"])
                        fig.add_scatter(x=x_texte, y=dfa["agence"], mode="text",
                                        text=[pct(v, 1, signe=True) for v in dfa["var"]],
                                        textposition="middle right",
                                        textfont=dict(size=10,
                                                      color=[TEAL if v >= 0 else ROUGE
                                                             for v in dfa["var"]]),
                                        showlegend=False, hoverinfo="skip")
                    fig.update_layout(hovermode="closest")
                    afficher(styler(fig, 30 * len(dfa) + 120, "KDA"))
                    if montrer_tables:
                        bloc_donnees(dfa.rename(columns={"agence": "Agence", "n": f"{ANNEE_N}",
                                                         "n1": f"{ANNEE_N1}",
                                                         "var": "Variation"}),
                                     "Approbations par agence", "appro_agences")

                # --- Carte de chaleur mois x produit ---------------------------------
                if comparer_n1:
                    titre_section("Variation N / N-1 par mois et par produit", "courbe",
                                  "Vert : progression. Rouge : recul. Une case vide signifie "
                                  f"une base {ANNEE_N1} nulle, où la variation n'a pas de sens.")
                    hm = com_per_f[(com_per_f["bloc"] == "Approbations")
                                   & (com_per_f["produit"].isin(produits))].copy()
                    hm["var"] = ds.variation(hm["valeur_n"], hm["valeur_n1"])
                    grille = hm.pivot_table(index="produit", columns="mois_num", values="var")
                    if grille.empty:
                        graphe_vide()
                    else:
                        fig = go.Figure(go.Heatmap(
                            z=grille.values,
                            x=[ds.MOIS_COURT[m - 1] for m in grille.columns],
                            y=[p.replace("Leasing ", "") for p in grille.index],
                            # CHANGE le 09/11/2026 : le centre (0 %) etait la
                            # couleur de fond des cartes -- en theme sombre, les
                            # cases proches de 0 disparaissaient. Centre gris
                            # ardoise bien visible, et un liseré entre les cases.
                            colorscale=[[0, ROUGE],
                                        [.5, "#46586E" if SOMBRE else "#EEF2F6"],
                                        [1, TEAL]],
                            zmid=0, zmin=-1, zmax=1, xgap=2, ygap=2,
                            text=[[pct(v, 0, True) if not _est_vide(v) else ""
                                   for v in ligne] for ligne in grille.values],
                            texttemplate="%{text}", textfont=dict(size=10.5),
                            hovertemplate="%{y} — %{x} : %{z:.1%}<extra></extra>",
                            colorbar=dict(tickformat=".0%", thickness=12, len=.85),
                        ))
                        fig.update_layout(hovermode="closest")
                        afficher(styler(fig, 60 * len(grille) + 130, legende=False))


# ==============================================================================
# ONGLET 3 — MISES EN FORCE
# ==============================================================================
with onglets[2]:
    if _onglet_ouvert(2):
        # Les onglets sont crees pour tout le monde, mais leur contenu
        # n'est calcule que si le role de l'utilisateur y donne droit.
        # Le test est ici, avant tout calcul : un onglet interdit ne
        # declenche aucune lecture de donnees.
        if 2 not in ONGLETS_VISIBLES:
            acces_refuse()
        else:
            if not actif("Mises en force"):
                st.info("Le tableau « Mises en force » est masqué dans les filtres.")
            else:
                titre_section("Mises en force", "contrat",
                              "Contrats effectivement mis en force, en KDA.")

                cartes = []
                for p in produits + ["Global"]:
                    n, n1 = cumul_bloc(perimetre, "Mises en force", p)
                    nom_icone = {"Leasing Auto": "auto", "Leasing Mobilier": "mobilier",
                                 "Leasing Immobilier": "immobilier"}.get(p, "banque")
                    cartes.append(carte_kpi(
                        p, montant(n), f"{ANNEE_N1} : {montant(n1)}",
                        delta=ds.variation(n, n1) if comparer_n1 else None,
                        sens="positif", icone_nom=nom_icone,
                        accent=COULEUR_PRODUIT.get(p, BLEU)))
                ligne_kpi(cartes)

                st.write("")
                base = com_per_f[(com_per_f["bloc"] == "Mises en force")
                                 & (com_per_f["produit"] == "Global")]
                agg = agreger(base, ["agence"], somme=("valeur_n", "valeur_n1")).sort_values("ordre")
                if agg.empty:
                    graphe_vide()
                else:
                    # AJOUTE le 29/09/2026 : la ligne pointillee "Variation N/N-1"
                    # existait deja sur le graphe Approbations (juste au-dessus,
                    # onglet precedent) mais avait ete oubliee ici -- signale par
                    # le metier. Meme logique, transposee : difference relative
                    # entre le mois N et le meme mois N-1, sur un second axe a
                    # droite en pourcentage.
                    var = ds.variation(agg["valeur_n"], agg["valeur_n1"])
                    fig = go.Figure()
                    if comparer_n1:
                        fig.add_bar(x=agg["periode"], y=agg["valeur_n1"], name=str(ANNEE_N1),
                                    marker_color="#A8D5CE", marker_line_width=0)
                    fig.add_bar(x=agg["periode"], y=agg["valeur_n"], name=str(ANNEE_N),
                                marker_color=TEAL)
                    if comparer_n1:
                        fig.add_scatter(x=agg["periode"], y=var, name="Variation N/N-1",
                                        yaxis="y2", mode="lines+markers",
                                        line=dict(color=JAUNE, width=2.5, dash="dot"),
                                        marker=dict(size=7))
                        fig.update_layout(yaxis2=dict(overlaying="y", side="right",
                                                      tickformat=".0%", showgrid=False,
                                                      zeroline=True, zerolinecolor="#C7D0DA"))
                    fig.update_layout(barmode="group",
                                      title=f"Mises en force — évolution {granularite.lower()}")
                    afficher(styler(fig, 400, "KDA"))

                # --- Taux de transformation -------------------------------------------
                # CHANGE le 30/08/2026, a la demande du metier : "De l'approbation a
                # la mise en force" (entonnoir) retire. "Taux de transformation
                # mensuel" prend desormais toute la largeur a la place.
                titre_section("Taux de transformation mensuel", "courbe",
                              "Mises en force rapportées aux approbations du même mois.")
                t = com_per_f[com_per_f["produit"] == "Global"]
                piv = t.pivot_table(index="mois_num", columns="bloc",
                                    values="valeur_n", aggfunc="sum")
                piv_n1 = t.pivot_table(index="mois_num", columns="bloc",
                                       values="valeur_n1", aggfunc="sum")
                if piv.empty or "Approbations" not in piv:
                    graphe_vide()
                else:
                    # Voir la note sur ds.ratio() plus haut dans le fichier :
                    # meme protection necessaire ici contre un dtype 'object'
                    # herite d'une colonne SQL.
                    tx = ds.ratio(piv["Mises en force"], piv["Approbations"])
                    tx1 = ds.ratio(piv_n1["Mises en force"], piv_n1["Approbations"])
                    x = [ds.MOIS_COURT[m - 1] for m in piv.index]
                    fig = go.Figure()
                    if comparer_n1:
                        fig.add_scatter(x=x, y=tx1, name=str(ANNEE_N1), mode="lines+markers",
                                        line=dict(color=BLEU_CLAIR, width=2, dash="dash"),
                                        marker=dict(size=7))
                    fig.add_scatter(x=x, y=tx, name=str(ANNEE_N), mode="lines+markers",
                                    line=dict(color=TEAL, width=3),
                                    marker=dict(size=9), fill="tozeroy",
                                    fillcolor=("rgba(47,181,165,.16)" if SOMBRE else "rgba(14,138,125,.10)"))
                    fig.add_hline(y=1, line=dict(color=ARDOISE, width=1, dash="dot"),
                                  annotation_text="parité", annotation_position="top left",
                                  annotation_font=dict(size=10, color=ARDOISE))
                    afficher(styler(fig, 300, "Taux", pct_y=True))

                # --- Taux (%) des contrats mis en force ------------------------------
                if actif("Taux (%) des contrats mis en force"):
                    titre_section("Taux (%) des contrats mis en force", "monnaie",
                                  "Taux moyen appliqué aux contrats mis en force. "
                                  "L'écart N/N-1 se lit en points, jamais en pourcentage.")
                    tmef = com_per_f[(com_per_f["bloc"] == "Taux MEF")
                                     & (com_per_f["produit"].isin(produits + ["Global"]))]
                    if tmef.empty or tmef["valeur_n"].isna().all():
                        graphe_vide()
                    else:
                        fig = go.Figure()
                        for p in produits + ["Global"]:
                            s = tmef[tmef["produit"] == p].sort_values("mois_num")
                            if s["valeur_n"].isna().all():
                                continue
                            x = [ds.MOIS_COURT[m - 1] for m in s["mois_num"]]
                            fig.add_scatter(x=x, y=s["valeur_n"], name=f"{p} {ANNEE_N}",
                                            mode="lines+markers",
                                            line=dict(color=COULEUR_PRODUIT[p],
                                                      width=3 if p == "Global" else 2),
                                            marker=dict(size=7))
                            if comparer_n1:
                                fig.add_scatter(x=x, y=s["valeur_n1"], name=f"{p} {ANNEE_N1}",
                                                mode="lines",
                                                line=dict(color=COULEUR_PRODUIT[p], width=1.5,
                                                          dash="dot"), opacity=.6,
                                                showlegend=(p == "Global"))
                        fig.update_yaxes(ticksuffix=" %")
                        afficher(styler(fig, 380, "Taux appliqué (%)"))

                        # CHANGE le 30/08/2026 : graphique "Ecart de taux en points"
                        # retire a la demande du metier.
                        if montrer_tables:
                            bloc_donnees(tmef, "Taux des contrats mis en force", "taux_mef")


# ==============================================================================
# ONGLET 4 — STOCK & ENCOURS
# ==============================================================================
with onglets[3]:
    if _onglet_ouvert(3):
        # Les onglets sont crees pour tout le monde, mais leur contenu
        # n'est calcule que si le role de l'utilisateur y donne droit.
        # Le test est ici, avant tout calcul : un onglet interdit ne
        # declenche aucune lecture de donnees.
        if 3 not in ONGLETS_VISIBLES:
            acces_refuse()
        else:

            # ---- Stock des contrats en attente --------------------------------------
            if actif("Stock des contrats en attente de mise en force"):
                titre_section("Stock des contrats en attente de mise en force", "attente")

                s = stock_per.sort_values("mois_num")
                if s.empty:
                    graphe_vide()
                else:
                    derniere = s[s["mois_num"] == mois_ref]
                    eng = float(derniere["engages_n"].iloc[0]) if not derniere.empty else np.nan
                    neng = float(derniere["non_engages_n"].iloc[0]) if not derniere.empty else np.nan
                    glob = float(derniere["global_n"].iloc[0]) if not derniere.empty else np.nan
                    glob1 = float(derniere["global_n1"].iloc[0]) if not derniere.empty else np.nan

                    ligne_kpi([
                        carte_kpi("Stock total en attente", montant(glob),
                                  f"{ANNEE_N1} : {montant(glob1)}",
                                  delta=ds.variation(glob, glob1), sens="neutre",
                                  icone_nom="attente", accent=JAUNE),
                        carte_kpi("Contrats engagés", montant(eng),
                                  f"{pct(eng / glob if glob else np.nan)} du stock",
                                  icone_nom="contrat", accent=BLEU),
                        carte_kpi("Contrats non engagés", montant(neng),
                                  f"{pct(neng / glob if glob else np.nan)} du stock",
                                  icone_nom="attente", accent=ARDOISE),
                        carte_kpi("Couverture en mois de MEF",
                                  fr(glob / (cumul_bloc(perimetre, "Mises en force")[0] / mois_ref)
                                     if cumul_bloc(perimetre, "Mises en force")[0] else np.nan, 1),
                                  "mois de production au rythme actuel",
                                  icone_nom="balance", accent=POURPRE),
                    ])

                    st.write("")
                    x = [ds.MOIS_COURT[m - 1] for m in s["mois_num"]]
                    fig = go.Figure()
                    fig.add_bar(x=x, y=s["engages_n"], name=f"Engagés {ANNEE_N}",
                                marker_color=BLEU)
                    fig.add_bar(x=x, y=s["non_engages_n"], name=f"Non engagés {ANNEE_N}",
                                marker_color=JAUNE)
                    if comparer_n1:
                        fig.add_scatter(x=x, y=s["global_n1"], name=f"Stock total {ANNEE_N1}",
                                        mode="lines+markers",
                                        line=dict(color=ARDOISE, width=2.5, dash="dash"),
                                        marker=dict(size=8, symbol="square"))
                    fig.update_layout(barmode="stack", title="Composition du stock en attente")
                    afficher(styler(fig, 390, "KDA"))

                    # Part des engages : indicateur de maturite du stock
                    s = s.copy()
                    s["part_engages"] = ds.ratio(s["engages_n"], s["global_n"])
                    fig = go.Figure(go.Scatter(
                        x=x, y=s["part_engages"], mode="lines+markers",
                        line=dict(color=BLEU_NUIT, width=3), marker=dict(size=8),
                        fill="tozeroy", fillcolor=("rgba(78,150,220,.16)" if SOMBRE else "rgba(27,94,168,.10)"), name="Part engagée"))
                    fig.update_layout(title="Part des contrats engagés dans le stock")
                    afficher(styler(fig, 280, "Part du stock", legende=False, pct_y=True))
                    if montrer_tables:
                        bloc_donnees(s, "Stock en attente", "stock")

            # ---- Encours productif ---------------------------------------------------
            if actif("Encours productif"):
                titre_section("Encours productif", "monnaie",
                              "Capital restant dû productif d'intérêts, et taux moyen appliqué.")
                e = enc_per.sort_values("mois_num")
                if e.empty:
                    graphe_vide()
                else:
                    x = [ds.MOIS_COURT[m - 1] for m in e["mois_num"]]
                    e = e.copy()
                    e["var"] = ds.variation(e["encours_n"], e["encours_n1"])
                    e["ecart_taux"] = ds.ecart_points(e["taux_n"], e["taux_n1"])

                    colg, cold = st.columns([3, 2], gap="medium")
                    with colg:
                        fig = go.Figure()
                        if comparer_n1:
                            fig.add_scatter(x=x, y=e["encours_n1"], name=str(ANNEE_N1),
                                            mode="lines", line=dict(color=BLEU_CLAIR, width=2,
                                                                    dash="dash"),
                                            fill="tozeroy", fillcolor=("rgba(44,92,134,.30)" if SOMBRE else "rgba(127,179,224,.16)"))
                        fig.add_scatter(x=x, y=e["encours_n"], name=str(ANNEE_N),
                                        mode="lines+markers",
                                        line=dict(color=BLEU_NUIT, width=3.2),
                                        marker=dict(size=8),
                                        fill="tozeroy", fillcolor=("rgba(156,196,232,.14)" if SOMBRE else "rgba(10,44,90,.10)"))
                        fig.update_layout(title="Évolution de l'encours productif")
                        afficher(styler(fig, 370, "KDA"))
                    with cold:
                        fig = go.Figure(go.Bar(
                            x=x, y=e["var"],
                            marker_color=[TEAL if v >= 0 else ROUGE for v in e["var"].fillna(0)],
                            text=[pct(v, 1, True) for v in e["var"]],
                            textposition="outside", textfont=dict(size=10)))
                        fig.update_layout(title="Variation N / N-1")
                        afficher(styler(fig, 370, "Variation", legende=False, pct_y=True))

                    # Taux de l'encours productif
                    fig = go.Figure()
                    fig.add_scatter(x=x, y=e["taux_n"], name=f"Taux {ANNEE_N}",
                                    mode="lines+markers", line=dict(color=JAUNE, width=3),
                                    marker=dict(size=8))
                    if comparer_n1:
                        fig.add_scatter(x=x, y=e["taux_n1"], name=f"Taux {ANNEE_N1}",
                                        mode="lines+markers",
                                        line=dict(color=AMBRE, width=2, dash="dash"),
                                        marker=dict(size=7, symbol="square"))
                    fig.add_bar(x=x, y=e["ecart_taux"], name="Écart (points)", yaxis="y2",
                                marker_color=ARDOISE, opacity=.35)
                    fig.update_layout(
                        title="Taux de l'encours productif",
                        yaxis2=dict(overlaying="y", side="right", showgrid=False,
                                    title=dict(text="Écart (pt)", font=dict(size=11,
                                                                           color=ARDOISE))))
                    # Le suffixe est pose directement sur l'axe principal : passer par
                    # update_yaxes(secondary_y=...) exigerait une grille make_subplots.
                    fig.update_layout(yaxis=dict(ticksuffix=" %"))
                    afficher(styler(fig, 340, "Taux (%)"))

                    if perimetre == ds.PERIMETRE_GLOBAL:
                        titre_section("Encours par agence", "banque",
                                      f"Encours productif au {ds.MOIS_FR[mois_ref - 1]}, "
                                      f"trié par volume. Comparatif {ANNEE_N1} / {ANNEE_N}.")
                        ea = donnees.encours[(donnees.encours["agence"].isin(agences_comparees))
                                             & (donnees.encours["mois_num"] == mois_ref)].copy()
                        ea["libelle"] = ea["agence"].map(ds.libelle)
                        ea["var"] = ds.variation(ea["encours_n"], ea["encours_n1"])
                        ea = ea.sort_values("encours_n", ascending=True)
                        # CHANGE le 30/08/2026, a la demande du metier : les barres
                        # groupees (une N-1 + une N par agence, 28 barres au total)
                        # etaient jugees trop denses visuellement. Remplace par un
                        # graphique "en halteres" : un point par annee, relie par un
                        # trait -- meme information (les deux valeurs, l'ecart entre
                        # elles), beaucoup moins charge a l'œil sur autant d'agences.
                        #
                        # CORRIGE le 30/08/2026 : la ligne et les points N-1
                        # etaient conditionnes par "comparer_n1" (le bouton, actif
                        # seulement sur un dernier jour de mois deja clos) -- alors
                        # que la donnee encours_n1 peut tres bien exister en dehors
                        # de ce cas precis. Desormais, on se base directement sur la
                        # PRESENCE REELLE de la donnee, pas sur ce bouton.
                        n1_disponible = ea["encours_n1"].notna().any()
                        fig = go.Figure()
                        if n1_disponible:
                            # CORRIGE le 30/08/2026 : un seul trace gris clair pour
                            # tous les segments -- se fondait dans le fond/les
                            # grilles du graphique, rendant la ligne quasi invisible
                            # (contrairement a "Classement des agences", qui colore
                            # chaque segment individuellement). Meme logique reprise
                            # ici : une ligne par agence, coloree selon le sens.
                            for _, ligne in ea.iterrows():
                                fig.add_scatter(
                                    x=[ligne["encours_n1"], ligne["encours_n"]],
                                    y=[ligne["libelle"], ligne["libelle"]],
                                    mode="lines", showlegend=False, hoverinfo="skip",
                                    line=dict(color=TEAL if ligne["encours_n"] >= ligne["encours_n1"]
                                              else ROUGE, width=3))
                            fig.add_scatter(x=ea["encours_n1"], y=ea["libelle"], mode="markers",
                                            name=str(ANNEE_N1),
                                            marker=dict(size=11, color=BLEU_CLAIR,
                                                       line=dict(color=SURFACE, width=1)),
                                            hovertemplate="%{y} — " + str(ANNEE_N1) +
                                                         " : %{x:,.0f} KDA<extra></extra>")
                        fig.add_scatter(x=ea["encours_n"], y=ea["libelle"], mode="markers",
                                        name=str(ANNEE_N),
                                        marker=dict(size=13, color=BLEU_NUIT,
                                                   line=dict(color=SURFACE, width=1)),
                                        hovertemplate="%{y} — " + str(ANNEE_N) +
                                                     " : %{x:,.0f} KDA<extra></extra>")
                        if n1_disponible:
                            # CORRIGE le 30/08/2026 : le pourcentage etait toujours
                            # colle au point N -- illisible quand N < N-1 (le point N
                            # se retrouve alors A GAUCHE du point N-1, et le texte
                            # "a droite du point N" tombe au milieu des deux, pas
                            # clairement lisible). Trace de texte separee, positionnee
                            # au MAXIMUM des deux valeurs pour chaque agence -- toujours
                            # sur le point le plus a droite, quel que soit le sens.
                            x_texte = np.maximum(ea["encours_n"], ea["encours_n1"])
                            fig.add_scatter(x=x_texte, y=ea["libelle"], mode="text",
                                            text=[pct(v, 1, signe=True) for v in ea["var"]],
                                            textposition="middle right",
                                            textfont=dict(size=10,
                                                          color=[TEAL if v >= 0 else ROUGE
                                                                 for v in ea["var"]]),
                                            showlegend=False, hoverinfo="skip")
                        fig.update_layout(hovermode="closest")
                        fig.update_xaxes(title=dict(text="KDA"))
                        afficher(styler(fig, 30 * len(ea) + 130, "KDA", legende=True))
                    if montrer_tables:
                        bloc_donnees(e, "Encours productif", "encours")


# ==============================================================================
# ONGLET 5 — RECOUVREMENT
# ==============================================================================
with onglets[4]:
    if _onglet_ouvert(4):
        # Les onglets sont crees pour tout le monde, mais leur contenu
        # n'est calcule que si le role de l'utilisateur y donne droit.
        # Le test est ici, avant tout calcul : un onglet interdit ne
        # declenche aucune lecture de donnees.
        if 4 not in ONGLETS_VISIBLES:
            acces_refuse()
        else:

            # ---- Structure du portefeuille ------------------------------------------
            if actif("Structure du portefeuille"):
                titre_section("Structure du portefeuille", "risque",
                              f"Photographie du risque au {ds.MOIS_FR[mois_ref - 1]} {ANNEE_N} : "
                              f"clients, impayés et encours par tranche de retard.")
                if porte_per.empty:
                    graphe_vide()
                else:
                    p = porte_per.copy()
                    total_risque = p["risque_total"].sum()
                    douteux = p[~p["sain"]]["risque_total"].sum()

                    ligne_kpi([
                        carte_kpi("Clients au portefeuille", entier(p["nb_clients"].sum()),
                                  f"dont {entier(p[p['categorie'] == 'Contentieux']['nb_clients'].sum())} "
                                  f"en contentieux", icone_nom="banque", accent=BLEU),
                        carte_kpi("Risque total", montant(total_risque),
                                  "impayés + encours", icone_nom="monnaie", accent=BLEU_NUIT),
                        carte_kpi("Risque dégradé", montant(douteux),
                                  f"{pct(douteux / total_risque if total_risque else np.nan)} "
                                  f"du risque (> 30 j, contentieux, write-off)",
                                  delta=None, sens="negatif", icone_nom="alerte", accent=ROUGE),
                        carte_kpi("Impayés", montant(p["impayes"].sum()),
                                  f"{pct(p['impayes'].sum() / total_risque if total_risque else np.nan)} "
                                  f"du risque total",
                                  sens="negatif", icone_nom="alerte", accent=AMBRE),
                    ])

                    st.write("")
                    colg, cold = st.columns([3, 2], gap="medium")

                    with colg:
                        # Barres empilees horizontales : impayes vs encours par tranche
                        fig = go.Figure()
                        fig.add_bar(y=p["categorie"], x=p["encours"], name="Encours",
                                    orientation="h", marker_color=BLEU)
                        fig.add_bar(y=p["categorie"], x=p["impayes"], name="Impayés",
                                    orientation="h", marker_color=ROUGE)
                        fig.update_layout(barmode="stack", hovermode="y",
                                          title="Décomposition du risque par tranche de retard",
                                          yaxis=dict(autorange="reversed"))
                        afficher(styler(fig, 400, "KDA"))

                    with cold:
                        # Nombre de clients : la volumetrie ne suit pas les montants
                        fig = go.Figure(go.Bar(
                            y=p["categorie"], x=p["nb_clients"], orientation="h",
                            marker_color=[COULEUR_RISQUE.get(c, ARDOISE) for c in p["categorie"]],
                            text=[entier(v) for v in p["nb_clients"]],
                            textposition="auto", textfont=dict(size=11, color="#FFFFFF")))
                        fig.update_layout(hovermode="y", title="Nombre de clients",
                                          yaxis=dict(autorange="reversed", showticklabels=False))
                        afficher(styler(fig, 400, "Clients", legende=False))

                    # Impayé moyen par client : révèle les concentrations de risque
                    p2 = p[p["nb_clients"] > 0].copy()
                    p2["impaye_moyen"] = p2["impayes"] / p2["nb_clients"]
                    fig = go.Figure(go.Bar(
                        x=p2["categorie"], y=p2["impaye_moyen"],
                        marker_color=[COULEUR_RISQUE.get(c, ARDOISE) for c in p2["categorie"]],
                        text=[montant(v, compact=False) for v in p2["impaye_moyen"]],
                        textposition="outside", textfont=dict(size=10)))
                    fig.update_layout(title="Impayé moyen par client et par tranche")
                    afficher(styler(fig, 320, "KDA / client", legende=False))
                    if montrer_tables:
                        bloc_donnees(p.drop(columns=["sain"]), "Structure du portefeuille",
                                     "portefeuille")

            # ---- Recouvrement amiable ------------------------------------------------
            if actif("Performances du recouvrement sur les loyers courants"):
                titre_section("Performances du recouvrement sur les loyers courants", "monnaie",
                              "Facturation et encaissements du mois (1er loyer inclus). "
                              "Un ratio supérieur à 100 % traduit un rattrapage d'arriérés.")
                r = rec_per.sort_values("mois_num")
                if r.empty:
                    graphe_vide()
                else:
                    x = [ds.MOIS_COURT[m - 1] for m in r["mois_num"]]
                    fig = go.Figure()
                    fig.add_bar(x=x, y=r["facturation"], name="Facturation",
                                marker_color=BLEU_CLAIR)
                    fig.add_bar(x=x, y=r["encaissements"], name="Encaissements",
                                marker_color=BLEU)
                    fig.add_scatter(x=x, y=r["ratio"], name="Ratio de recouvrement",
                                    yaxis="y2", mode="lines+markers",
                                    line=dict(color=JAUNE, width=3),
                                    marker=dict(size=9, symbol="diamond"))
                    fig.add_hline(y=1, yref="y2", line=dict(color=ROUGE, width=1, dash="dot"))
                    fig.update_layout(barmode="group",
                                      yaxis2=dict(overlaying="y", side="right",
                                                  tickformat=".0%", showgrid=False,
                                                  range=[0, max(1.6, float(
                                                      r["ratio"].max() or 1.2) * 1.15)]))
                    afficher(styler(fig, 390, "KDA"))

                    # Cumul annuel : la vue que regarde la direction
                    fig = go.Figure()
                    fig.add_scatter(x=x, y=r["cumul_facturation"], name="Facturation cumulée",
                                    mode="lines", line=dict(color=BLEU_CLAIR, width=2),
                                    fill="tozeroy", fillcolor=("rgba(44,92,134,.34)" if SOMBRE else "rgba(127,179,224,.20)"))
                    fig.add_scatter(x=x, y=r["cumul_encaissements"], name="Encaissements cumulés",
                                    mode="lines", line=dict(color=BLEU, width=3),
                                    fill="tozeroy", fillcolor=("rgba(78,150,220,.22)" if SOMBRE else "rgba(27,94,168,.18)"))
                    fig.add_scatter(x=x, y=r["ratio_cumul"], name="Ratio cumulé", yaxis="y2",
                                    mode="lines+markers", line=dict(color=JAUNE, width=2.5),
                                    marker=dict(size=7))
                    fig.update_layout(title="Cumul annuel",
                                      yaxis2=dict(overlaying="y", side="right",
                                                  tickformat=".0%", showgrid=False,
                                                  range=[0, 1.4]))
                    afficher(styler(fig, 360, "KDA"))
                    if montrer_tables:
                        bloc_donnees(r, "Recouvrement amiable", "recouvrement")

            # ---- Recouvrement contentieux -------------------------------------------
            if actif("Recouvrement contentieux"):
                titre_section("Recouvrement contentieux", "alerte",
                              "Masse à recouvrer et taux de récupération. "
                              "Le contentieux se recouvre lentement : les ratios s'y "
                              "lisent en fractions de pourcent, pas en dizaines.")
                c = ctx_per.sort_values("mois_num")
                if c.empty:
                    graphe_vide()
                else:
                    x = [ds.MOIS_COURT[m - 1] for m in c["mois_num"]]
                    colg, cold = st.columns([3, 2], gap="medium")

                    with colg:
                        fig = go.Figure()
                        fig.add_scatter(x=x, y=c["masse_fin"], name="Masse à recouvrer",
                                        mode="lines+markers", line=dict(color=ROUGE, width=3),
                                        marker=dict(size=8), fill="tozeroy",
                                        fillcolor=("rgba(229,103,90,.16)" if SOMBRE else "rgba(192,57,43,.10)"))
                        fig.add_bar(x=x, y=c["nouvelles_entrees"], name="Nouvelles entrées",
                                    marker_color=AMBRE, yaxis="y2")
                        fig.add_bar(x=x, y=c["encaissements"], name="Encaissements",
                                    marker_color=TEAL, yaxis="y2")
                        fig.update_layout(
                            title="Masse contentieuse, entrées et encaissements",
                            barmode="group",
                            yaxis2=dict(overlaying="y", side="right", showgrid=False,
                                        title=dict(text="Flux (KDA)",
                                                   font=dict(size=11, color=ARDOISE))))
                        afficher(styler(fig, 390, "Masse (KDA)"))

                    with cold:
                        # Decomposition du mois de reference
                        cm = c[c["mois_num"] == mois_ref]
                        if cm.empty:
                            graphe_vide()
                        else:
                            ligne = cm.iloc[0]
                            fig = go.Figure(go.Waterfall(
                                orientation="v",
                                measure=["absolute", "relative", "relative", "total"],
                                x=["Début de mois", "Nouvelles entrées",
                                   "Facturation add.", "Fin de mois"],
                                y=[ligne["masse_debut"], ligne["nouvelles_entrees"],
                                   ligne["facturation_add"], ligne["masse_fin"]],
                                text=[montant(ligne["masse_debut"]),
                                      montant(ligne["nouvelles_entrees"]),
                                      montant(ligne["facturation_add"]),
                                      montant(ligne["masse_fin"])],
                                textposition="outside", textfont=dict(size=10),
                                connector=dict(line=dict(color=GRIS_CLAIR, width=1)),
                                increasing=dict(marker=dict(color=ROUGE)),
                                decreasing=dict(marker=dict(color=TEAL)),
                                totals=dict(marker=dict(color=BLEU_NUIT)),
                                hovertemplate="%{x}<br>%{y:,.0f} KDA<extra></extra>"))
                            fig.update_layout(hovermode="closest",
                                              title=f"Formation de la masse — "
                                                    f"{ds.MOIS_FR[mois_ref - 1]}")
                            afficher(styler(fig, 390, "KDA", legende=False))

                    fig = go.Figure(go.Bar(
                        x=x, y=c["ratio"], marker_color=BLEU_NUIT,
                        text=[pct(v, 2) for v in c["ratio"]],
                        textposition="outside", textfont=dict(size=10)))
                    fig.update_layout(title="Taux de recouvrement contentieux mensuel")
                    afficher(styler(fig, 290, "Ratio", legende=False, pct_y=True))
                    if montrer_tables:
                        bloc_donnees(c, "Recouvrement contentieux", "contentieux")

            # ---- Comparatif agences --------------------------------------------------
            if perimetre == ds.PERIMETRE_GLOBAL and actif(
                    "Performances du recouvrement sur les loyers courants"):
                titre_section("Recouvrement par agence", "banque",
                              "Ratio cumulé encaissements / facturation à fin "
                              f"{ds.MOIS_FR[mois_ref - 1]}.")
                lignes = []
                for ag in agences_comparees:
                    rr = donnees.recouvrement[(donnees.recouvrement["agence"] == ag)
                                              & (donnees.recouvrement["mois_num"] <= mois_ref)]
                    f_, e_ = rr["facturation"].sum(), rr["encaissements"].sum()
                    pp = PORTE[PORTE["agence"] == ag]
                    tot = pp["risque_total"].sum()
                    degrade = pp[~pp["sain"]]["risque_total"].sum() / tot if tot else np.nan
                    lignes.append({"Agence": ds.libelle(ag), "Facturation": f_,
                                   "Encaissements": e_,
                                   "Ratio": e_ / f_ if f_ else np.nan,
                                   "Risque dégradé": degrade})
                dfr = pd.DataFrame(lignes).sort_values("Ratio", ascending=True)
                fig = go.Figure(go.Bar(
                    x=dfr["Ratio"], y=dfr["Agence"], orientation="h",
                    marker_color=[TEAL if v >= 1 else (JAUNE if v >= .9 else ROUGE)
                                  for v in dfr["Ratio"].fillna(0)],
                    text=[pct(v) for v in dfr["Ratio"]],
                    textposition="auto", textfont=dict(size=10.5, color="#FFFFFF")))
                fig.add_vline(x=1, line=dict(color=BLEU_NUIT, width=1.5, dash="dot"))
                fig.update_layout(hovermode="y")
                fig.update_xaxes(tickformat=".0%")
                afficher(styler(fig, 30 * len(dfr) + 120, legende=False))
                if montrer_tables:
                    bloc_donnees(dfr, "Recouvrement par agence", "recouvrement_agences")


# ==============================================================================
# ONGLET 6 — QUALITE D'ACCEPTATION
# ==============================================================================
with onglets[5]:
    if _onglet_ouvert(5):
        # Les onglets sont crees pour tout le monde, mais leur contenu
        # n'est calcule que si le role de l'utilisateur y donne droit.
        # Le test est ici, avant tout calcul : un onglet interdit ne
        # declenche aucune lecture de donnees.
        if 5 not in ONGLETS_VISIBLES:
            acces_refuse()
        else:
            if not actif("Qualité d'acceptation"):
                st.info("Le tableau « Qualité d'acceptation » est masqué dans les filtres.")
            else:
                titre_section("Qualité d'acceptation", "risque",
                              "Impayés de la production des 12 derniers mois rapportés aux "
                              "échéances facturées depuis la mise en force. "
                              "T = période courante, T-1 = période précédente.")

                q = donnees.qualite
                q_ref = q[(q["agence"] == perimetre) & (q["mois_num"] == mois_ref)]

                cartes = []
                for prod, ic in [("Tous Produits", "banque"), ("Leasing Auto", "auto"),
                                 ("Leasing Mobilier", "mobilier"), ("Leasing Immobilier", "immobilier")]:
                    s = q_ref[q_ref["produit"] == prod]
                    t = float(s["t"].iloc[0]) if not s.empty else np.nan
                    t1 = float(s["t_1"].iloc[0]) if not s.empty else np.nan
                    cartes.append(carte_kpi(
                        prod, pct(t, 2), f"T-1 : {pct(t1, 2)}",
                        delta=(t - t1) if not (_est_vide(t) or _est_vide(t1)) else None,
                        delta_texte=points((t - t1) * 100, 2)
                        if not (_est_vide(t) or _est_vide(t1)) else None,
                        sens="negatif",   # une hausse du ratio d'impayes est defavorable
                        icone_nom=ic, accent=COULEUR_PRODUIT.get(prod, BLEU_NUIT)))
                ligne_kpi(cartes)

                # --- Ecart T vs T-1 ---------------------------------------------------
                st.write("")
                titre_section("Écart T / T-1 par produit", "balance",
                              "Barre verte : la qualité s'améliore (ratio en baisse).")
                if q_ref.empty:
                    graphe_vide()
                else:
                    d = q_ref.copy()
                    d["ecart"] = d["t"] - d["t_1"]
                    fig = go.Figure(go.Bar(
                        x=[p.replace("Leasing ", "") for p in d["produit"]],
                        y=d["ecart"],
                        marker_color=[TEAL if v <= 0 else ROUGE for v in d["ecart"].fillna(0)],
                        text=[points(v * 100, 2) for v in d["ecart"]],
                        textposition="outside", textfont=dict(size=10)))
                    fig.update_yaxes(tickformat=".2%")
                    afficher(styler(fig, 400, "Écart", legende=False))

                # --- Carte de chaleur agences x mois ---------------------------------
                titre_section("Qualité d'acceptation par agence", "banque",
                              "Carte de chaleur : plus la case est foncée, plus le ratio "
                              "d'impayés est élevé. Repérez les lignes durablement sombres.")
                produit_hm = st.selectbox(
                    "Famille de produits analysée",
                    ["Tous Produits"] + ds.PRODUITS, index=0, key="qualite_produit")

                hm = q[(q["agence"].isin(agences_comparees))
                       & (q["produit"] == produit_hm)
                       & (q["mois_num"] >= mois_debut) & (q["mois_num"] <= mois_fin)]
                grille = hm.pivot_table(index="agence", columns="mois_num", values="t")
                if grille.empty:
                    graphe_vide()
                else:
                    grille = grille.reindex([a for a in agences_comparees if a in grille.index])
                    # CHANGE le 30/08/2026, a la demande du metier : l'echelle etait
                    # lineaire sur toute la plage (0 au maximum observe, ~6-7%), mais
                    # l'immense majorite des vraies valeurs se situent tres bas
                    # (0-2%) -- tout se retrouvait ecrase dans le premier quart de
                    # l'echelle, avec des couleurs presque indistinguables d'une
                    # agence a l'autre. Deux changements : (1) le maximum de
                    # l'echelle est plafonne a 3% au lieu du maximum brut -- les
                    # valeurs plus elevees restent visibles (rouge fonce), juste
                    # sans etirer inutilement l'echelle pour un ou deux cas
                    # extremes ; (2) plus de paliers de couleur, concentres dans la
                    # zone 0-3% ou vit la quasi-totalite des donnees.
                    z_valeurs = grille.values * 100
                    z_max_affiche = max(3.0, float(np.nanpercentile(z_valeurs, 90)))
                    fig = go.Figure(go.Heatmap(
                        z=z_valeurs,
                        x=[ds.MOIS_COURT[m - 1] for m in grille.columns],
                        y=[ds.libelle(a) for a in grille.index],
                        zmin=0, zmax=z_max_affiche,
                        # CHANGE le 09/11/2026 : en theme sombre, le bas de
                        # l'echelle etait la couleur du fond : cases invisibles.
                        colorscale=[[0, "#2E4058" if SOMBRE else SURFACE],
                                    [.12, "#5C4B1E" if SOMBRE else "#FFF0C2"],
                                    [.3, JAUNE], [.55, AMBRE],
                                    [.8, "#C0392B"], [1, ROUGE]],
                        hovertemplate="%{y} — %{x} : %{z:.3f} %<extra></extra>",
                        xgap=2, ygap=2,
                        colorbar=dict(title=dict(text="%", font=dict(size=10)),
                                      thickness=12, len=.85, ticksuffix=" %")))
                    fig.update_layout(hovermode="closest")
                    afficher(styler(fig, 26 * len(grille) + 150, legende=False))

                # --- Classement T vs T-1 du mois arrete ------------------------------
                titre_section(f"Comparatif T / T-1 — {ds.MOIS_FR[mois_ref - 1]}", "risque",
                              "Agences triées du ratio le plus faible (meilleure qualité) "
                              "au plus élevé.")
                cmp_ = q[(q["agence"].isin(agences_comparees))
                         & (q["produit"] == produit_hm)
                         & (q["mois_num"] == mois_ref)].copy()
                if cmp_.empty:
                    graphe_vide()
                else:
                    cmp_["libelle"] = cmp_["agence"].map(ds.libelle)
                    cmp_ = cmp_.sort_values("t", ascending=False)
                    fig = go.Figure()
                    # CORRIGE le 29/08/2026 : la barre T-1 etait conditionnee par
                    # "comparer_n1" -- un bouton qui controle la comparaison a
                    # L'ANNEE DERNIERE (valeur_n1), un concept sans rapport avec
                    # T-1 ici (qui signifie "mois precedent", deja calcule par
                    # table_qualite() a chaque generation, quelle que soit la
                    # date). Consequence du bug : T-1 ne s'affichait presque
                    # jamais, puisque comparer_n1 n'est vrai que sur un dernier
                    # jour de mois deja clos. T-1 s'affiche desormais toujours
                    # des qu'il est disponible dans la donnee elle-meme.
                    fig.add_bar(y=cmp_["libelle"], x=cmp_["t_1"], name="T-1",
                                orientation="h", marker_color=BLEU_CLAIR)
                    fig.add_bar(y=cmp_["libelle"], x=cmp_["t"], name="T",
                                orientation="h", marker_color=BLEU_NUIT)
                    fig.update_layout(barmode="group", hovermode="y")
                    fig.update_xaxes(tickformat=".2%")
                    afficher(styler(fig, 34 * len(cmp_) + 130))
                    if montrer_tables:
                        bloc_donnees(cmp_.drop(columns=["libelle"]),
                                     "Qualité d'acceptation", "qualite")


# ==============================================================================
# ONGLET 7 — CMP RESSOURCES
# ==============================================================================
# Cette feuille est batie a l'envers du reste du reporting : les mois sont en
# colonnes, sur une fenetre glissante, et il n'y a pas de ventilation par
# agence. C'est un tableau de bord de trésorerie, pas de production
# commerciale : il repond a "combien nous coute l'argent que nous prêtons".
with onglets[6]:
    if _onglet_ouvert(6):
        # Les onglets sont crees pour tout le monde, mais leur contenu
        # n'est calcule que si le role de l'utilisateur y donne droit.
        # Le test est ici, avant tout calcul : un onglet interdit ne
        # declenche aucune lecture de donnees.
        if 6 not in ONGLETS_VISIBLES:
            acces_refuse()
        else:
            # CORRIGE le 26/08/2026 : ce tab ignorait completement la date
            # choisie dans la barre laterale -- il affichait TOUJOURS le
            # dernier depot disponible, quel que soit le mois selectionne.
            # On filtre maintenant CMP au mois choisi (ANNEE_N/MOIS_MAX, deja
            # resolus a ce point du script) : "decalage 0" devient le mois
            # SELECTIONNE, pas le dernier depot en date. Si ce mois precis
            # n'a pas ete depose, le tab l'affiche clairement plutot que de
            # montrer silencieusement un mois anterieur comme s'il etait
            # d'actualite.
            _cible_cmp = (pd.Timestamp(year=ANNEE_N, month=MOIS_MAX, day=1)
                         + pd.offsets.MonthEnd(0))
            if CMP.empty:
                CMP_MOIS = CMP
                _cmp_dispo_ce_mois = False
            else:
                _dates_cmp = pd.to_datetime(CMP["date_colonne"])
                CMP_MOIS = CMP[_dates_cmp <= _cible_cmp]
                _cmp_dispo_ce_mois = (_dates_cmp == _cible_cmp).any()

            def cmp_serie(indicateur: str, famille: str | None = None) -> pd.DataFrame:
                """
            Serie mensuelle d'un indicateur CMP, triee du plus ancien au plus recent,
            arretee au mois SELECTIONNE dans la barre laterale (pas au dernier depot).

            Le meme libelle peut exister dans deux familles (par exemple
            'Risque total du portefeuille'), d'ou le second argument facultatif.
            """
                if CMP_MOIS.empty:
                    return pd.DataFrame()
                sel = CMP_MOIS[CMP_MOIS["indicateur"] == indicateur]
                if famille:
                    sel = sel[sel["famille"] == famille]
                return sel.sort_values("date_colonne")

            def cmp_valeur(indicateur: str, decalage: int = 0, famille: str | None = None):
                """
            Valeur d'un indicateur : decalage 0 = mois choisi dans la barre
            laterale, 1 = mois precedent, 12 = meme mois l'an dernier (quand
            la fenetre le permet).
            """
                serie = cmp_serie(indicateur, famille)
                if serie.empty or len(serie) <= decalage:
                    return np.nan
                return float(serie["valeur"].iloc[-1 - decalage])

            if CMP.empty:
                st.warning(
                    "**Aucune donnée CMP Ressources enregistrée.**\n\n"
                    "Ce bloc est produit par la Direction Financière et déposé "
                    "manuellement. Rendez-vous dans l'onglet **Alimentation** pour "
                    "verser le classeur du mois.")
            elif CMP_MOIS.empty:
                # Aucun mois depose jusqu'au mois choisi (ex. mois tres ancien).
                st.warning(
                    f"**Aucun CMP Ressources déposé jusqu'à "
                    f"{_contrat.MOIS_FR[MOIS_MAX - 1]} {ANNEE_N}.**")
            else:
                # CHANGE le 09/11/2026 (demande) : comme la LLD, on affiche les
                # mois disponibles meme si le mois choisi n'est pas encore
                # depose (avant : simple avertissement, onglet vide). Le
                # dernier mois montre est alors le dernier mois depose ; un
                # bandeau le dit clairement.
                if not _cmp_dispo_ce_mois:
                    _dernier_cmp = pd.to_datetime(CMP_MOIS["date_colonne"]).max()
                    st.info(
                        f"**CMP Ressources de {_contrat.MOIS_FR[MOIS_MAX - 1]} "
                        f"{ANNEE_N} pas encore déposé** : affichage des mois "
                        f"disponibles, jusqu'à "
                        f"{_contrat.MOIS_FR[_dernier_cmp.month - 1]} "
                        f"{_dernier_cmp.year}. Les chiffres se mettront à jour "
                        f"dès le dépôt (onglet **Alimentation**).")
                mois_cmp = sorted(CMP_MOIS["date_colonne"].unique())
                etiquettes_cmp = [pd.Timestamp(m).strftime("%m/%y") for m in mois_cmp]

                titre_section("Coût de la ressource et marge d'intermédiation", "monnaie",
                              f"Historique reconstitué sur {len(mois_cmp)} mois à partir "
                              f"des dépôts successifs. Arrêté au {jj_mm_aaaa(ARRETE_CMP)}.",
                              fraicheur="CMP Ressources")

                # ---- Indicateurs de tête --------------------------------------------
                placement = cmp_valeur("Taux moyen de placement du mois")
                placement_prec = cmp_valeur("Taux moyen de placement du mois", 1)
                portefeuille_taux = cmp_valeur("Taux moyen de placement de l'ensemble du portefeuille")
                cout_societe = cmp_valeur("Coût des ressources de l'ensemble de la société")
                cout_prec = cmp_valeur("Coût des ressources de l'ensemble de la société", 1)
                spread_moyen = cmp_valeur("C-F : Spread moyen sur ressource longue")
                spread_prec = cmp_valeur("C-F : Spread moyen sur ressource longue", 1)
                risque_taux = cmp_valeur("Risque de taux : ( L/M )")
                risque_taux_prec = cmp_valeur("Risque de taux : ( L/M )", 1)
                risque_transfo = cmp_valeur("Risque de transformation : ( (O-P)/O )")
                risque_transfo_prec = cmp_valeur("Risque de transformation : ( (O-P)/O )", 1)

                def ecart_pt(courant, precedent):
                    """Écart en points entre deux taux (jamais en pourcentage)."""
                    if _est_vide(courant) or _est_vide(precedent):
                        return None
                    return (courant - precedent) * 100

                ligne_kpi([
                    carte_kpi("Taux de placement du mois", pct(placement, 2),
                              f"portefeuille global : {pct(portefeuille_taux, 2)}",
                              delta=ecart_pt(placement, placement_prec),
                              delta_texte=points(ecart_pt(placement, placement_prec) or 0),
                              sens="positif", icone_nom="courbe", accent=BLEU),
                    carte_kpi("Coût des ressources", pct(cout_societe, 2),
                              "ensemble de la société",
                              delta=ecart_pt(cout_societe, cout_prec),
                              delta_texte=points(ecart_pt(cout_societe, cout_prec) or 0),
                              sens="negatif", icone_nom="monnaie", accent=AMBRE),
                    carte_kpi("Spread moyen", pct(spread_moyen, 2),
                              "marge d'intermédiation sur ressource longue",
                              delta=ecart_pt(spread_moyen, spread_prec),
                              delta_texte=points(ecart_pt(spread_moyen, spread_prec) or 0),
                              sens="positif", icone_nom="balance", accent=TEAL),
                    carte_kpi("Risque de taux", pct(risque_taux, 1),
                              "ressources à taux variable / risque total",
                              delta=ecart_pt(risque_taux, risque_taux_prec),
                              delta_texte=points(ecart_pt(risque_taux, risque_taux_prec) or 0),
                              sens="negatif", icone_nom="alerte", accent=POURPRE),
                    carte_kpi("Risque de transformation", pct(risque_transfo, 1),
                              "(emplois − ressources) / emplois LT",
                              delta=ecart_pt(risque_transfo, risque_transfo_prec),
                              delta_texte=points(ecart_pt(risque_transfo, risque_transfo_prec) or 0),
                              sens="negatif", icone_nom="risque", accent=ROUGE),
                ])

                st.write("")

                # ---- Ciseau taux de placement / coût des ressources ------------------
                titre_section("Effet de ciseau : placement contre coût de la ressource",
                              "balance",
                              "L'écart entre les deux courbes est la marge. La surface "
                              "colorée matérialise le spread : c'est là que se joue la "
                              "rentabilité, indépendamment des volumes produits.")

                placement_serie = cmp_serie("Taux moyen de placement de l'ensemble du portefeuille")
                cout_serie = cmp_serie("Coût des ressources de l'ensemble de la société")
                spread_serie = cmp_serie("C-F : Spread moyen sur ressource longue")

                if placement_serie.empty or cout_serie.empty:
                    graphe_vide()
                else:
                    x = [pd.Timestamp(d).strftime("%m/%y") for d in placement_serie["date_colonne"]]
                    fig = go.Figure()
                    # La zone entre les deux courbes : on trace le coût, puis le
                    # placement avec un remplissage vers la courbe précédente.
                    fig.add_scatter(x=x, y=cout_serie["valeur"], name="Coût des ressources",
                                    mode="lines+markers", line=dict(color=AMBRE, width=2.5),
                                    marker=dict(size=6))
                    fig.add_scatter(x=x, y=placement_serie["valeur"], name="Taux de placement",
                                    mode="lines+markers", line=dict(color=BLEU_NUIT, width=3),
                                    marker=dict(size=7), fill="tonexty",
                                    fillcolor=("rgba(47,181,165,.20)" if SOMBRE else "rgba(14,138,125,.16)"))
                    fig.add_scatter(x=x, y=spread_serie["valeur"], name="Spread moyen",
                                    mode="lines", yaxis="y2",
                                    line=dict(color=TEAL, width=2, dash="dot"))
                    fig.update_layout(
                        yaxis2=dict(overlaying="y", side="right", tickformat=".2%",
                                    showgrid=False,
                                    title=dict(text="Spread",
                                               font=dict(size=11, color=ARDOISE))))
                    afficher(styler(fig, 400, "Taux", pct_y=True))

                # ---- Taux de placement : les trois assiettes -------------------------
                colg, cold = st.columns([1, 1], gap="medium")

                with colg:
                    titre_section("Taux moyen de placement", "courbe",
                                  "Trois assiettes : la production du mois, le cumul de "
                                  "l'année, et l'ensemble du portefeuille. L'écart entre "
                                  "production du mois et portefeuille annonce la "
                                  "trajectoire du rendement.")
                    fig = go.Figure()
                    for nom, coul, epais in (
                            ("Taux moyen de placement du mois", BLEU, 3),
                            ("Taux moyen de placement depuis le début de l'année", BLEU_CLAIR, 2),
                            ("Taux moyen de placement de l'ensemble du portefeuille", BLEU_NUIT, 2.5)):
                        s = cmp_serie(nom)
                        if s.empty:
                            continue
                        fig.add_scatter(
                            x=[pd.Timestamp(d).strftime("%m/%y") for d in s["date_colonne"]],
                            y=s["valeur"], name=nom.replace("Taux moyen de placement ", ""),
                            mode="lines+markers", line=dict(color=coul, width=epais),
                            marker=dict(size=6))
                    afficher(styler(fig, 360, "Taux", pct_y=True))

                with cold:
                    titre_section("Coût des ressources longues", "monnaie",
                                  "Le coût marginal (ressources levées dans le mois) "
                                  "précède toujours le coût moyen : c'est un indicateur "
                                  "avancé de la marge des mois à venir.")
                    fig = go.Figure()
                    for nom, coul, epais in (
                            ("Coût des ressources (longues) levées au cours du mois", AMBRE, 3),
                            ("Coût des ressources (longues) levées depuis le début de l'année",
                             JAUNE, 2),
                            ("Coût des ressources de l'ensemble de la société", ROUGE, 2.5)):
                        s = cmp_serie(nom)
                        if s.empty:
                            continue
                        court = (nom.replace("Coût des ressources ", "")
                                    .replace("(longues) ", ""))
                        fig.add_scatter(
                            x=[pd.Timestamp(d).strftime("%m/%y") for d in s["date_colonne"]],
                            y=s["valeur"], name=court, mode="lines+markers",
                            line=dict(color=coul, width=epais), marker=dict(size=6))
                    afficher(styler(fig, 360, "Taux", pct_y=True))

                # ---- Marges ----------------------------------------------------------
                titre_section("Spread marginal et spread moyen", "balance",
                              "Le spread marginal (B−E) porte sur la production récente, "
                              "le spread moyen (C−F) sur tout le stock. Quand le marginal "
                              "passe sous le moyen, la marge globale est appelée à baisser.")
                marge_marg = cmp_serie("B-E : Spread marginal sur ressource longue")
                marge_moy = cmp_serie("C-F : Spread moyen sur ressource longue")
                if marge_marg.empty or marge_moy.empty:
                    graphe_vide()
                else:
                    x = [pd.Timestamp(d).strftime("%m/%y") for d in marge_moy["date_colonne"]]
                    ecart = (marge_marg["valeur"].to_numpy() - marge_moy["valeur"].to_numpy())
                    fig = go.Figure()
                    fig.add_bar(x=x, y=ecart, name="Écart marginal − moyen",
                                marker_color=[TEAL if v >= 0 else ROUGE for v in np.nan_to_num(ecart)],
                                opacity=.45, yaxis="y2")
                    fig.add_scatter(x=x, y=marge_marg["valeur"], name="Spread marginal (B−E)",
                                    mode="lines+markers", line=dict(color=POURPRE, width=2.5),
                                    marker=dict(size=7))
                    fig.add_scatter(x=x, y=marge_moy["valeur"], name="Spread moyen (C−F)",
                                    mode="lines+markers", line=dict(color=TEAL, width=3),
                                    marker=dict(size=7))
                    fig.update_layout(
                        yaxis2=dict(overlaying="y", side="right", tickformat=".2%",
                                    showgrid=False, zeroline=True, zerolinecolor="#C7D0DA",
                                    title=dict(text="Écart",
                                               font=dict(size=11, color=ARDOISE))))
                    afficher(styler(fig, 380, "Spread", pct_y=True))

                # ---- Risque de taux --------------------------------------------------
                colg, cold = st.columns([3, 2], gap="medium")

                with colg:
                    titre_section("Risque de taux", "alerte",
                                  "Part des ressources à taux variable dans le risque "
                                  "total. Plus elle est élevée, plus une remontée des "
                                  "taux de marché se répercute vite sur le coût de la "
                                  "ressource, sans que les loyers suivent.")
                    tv = cmp_serie("Encours des ressources à taux variable", "Risque de taux")
                    rt = cmp_serie("Risque total du portefeuille", "Risque de taux")
                    ratio_rt = cmp_serie("Risque de taux : ( L/M )")
                    if tv.empty or rt.empty:
                        graphe_vide()
                    else:
                        x = [pd.Timestamp(d).strftime("%m/%y") for d in rt["date_colonne"]]
                        fig = go.Figure()
                        fig.add_bar(x=x, y=rt["valeur"], name="Risque total",
                                    marker_color=GRIS_CLAIR)
                        fig.add_bar(x=x, y=tv["valeur"], name="Ressources à taux variable",
                                    marker_color=POURPRE)
                        fig.add_scatter(x=x, y=ratio_rt["valeur"], name="Risque de taux",
                                        yaxis="y2", mode="lines+markers",
                                        line=dict(color=JAUNE, width=3),
                                        marker=dict(size=8, symbol="diamond"))
                        fig.update_layout(
                            barmode="overlay",
                            yaxis2=dict(overlaying="y", side="right", tickformat=".0%",
                                        showgrid=False, range=[0, 1]))
                        afficher(styler(fig, 390, "KDA"))

                with cold:
                    titre_section("Composition des ressources à taux variable", "monnaie",
                                  f"Répartition au {jj_mm_aaaa(_cible_cmp)}.")
                    compo = CMP_MOIS[(CMP_MOIS["famille"] == "Composition des ressources à taux variable")
                                     & (CMP_MOIS["date_colonne"] == max(mois_cmp))
                                     & (CMP_MOIS["type"] == "montant")]
                    compo = compo[~compo["indicateur"].str.contains(r"\(1\)|\(2\)", regex=True)]
                    compo = compo[compo["valeur"].fillna(0) > 0]
                    if compo.empty:
                        graphe_vide("Aucune ressource à taux variable renseignée")
                    else:
                        fig = go.Figure(go.Pie(
                            labels=compo["indicateur"], values=compo["valeur"], hole=.55,
                            marker=dict(colors=PALETTE_SERIES[:len(compo)],
                                        line=dict(color=SURFACE, width=2)),
                            textinfo="percent", textfont=dict(size=11, color="#FFFFFF"),
                            hovertemplate="%{label}<br>%{value:,.0f} KDA — %{percent}"
                                          "<extra></extra>"))
                        fig.update_layout(hovermode=False,
                                          legend=dict(orientation="v", x=1.0, y=.5,
                                                      xanchor="left", yanchor="middle",
                                                      font=dict(size=10)))
                        afficher(styler(fig, 390, legende=True))

                # ---- Risque de transformation ---------------------------------------
                titre_section("Risque de transformation", "attente",
                              "Emplois à plus d'un an face aux ressources de même "
                              "maturité. Un écart négatif signifie que les ressources "
                              "longues couvrent les emplois longs : c'est la situation "
                              "confortable. Un écart positif est un adossement à surveiller.")
                emplois = cmp_serie("Emplois à plus d'un an", "Risque de transformation")
                ressources = cmp_serie("Ressources à plus d'un an", "Risque de transformation")
                ratio_transfo = cmp_serie("Risque de transformation : ( (O-P)/O )")
                if emplois.empty or ressources.empty:
                    graphe_vide()
                else:
                    x = [pd.Timestamp(d).strftime("%m/%y") for d in emplois["date_colonne"]]
                    fig = go.Figure()
                    fig.add_scatter(x=x, y=emplois["valeur"], name="Emplois > 1 an",
                                    mode="lines+markers", line=dict(color=BLEU_NUIT, width=3),
                                    marker=dict(size=7))
                    fig.add_scatter(x=x, y=ressources["valeur"], name="Ressources > 1 an",
                                    mode="lines+markers", line=dict(color=TEAL, width=3),
                                    marker=dict(size=7), fill="tonexty",
                                    fillcolor=("rgba(47,181,165,.18)" if SOMBRE else "rgba(14,138,125,.14)"))
                    fig.add_scatter(x=x, y=ratio_transfo["valeur"], name="Risque de transformation",
                                    yaxis="y2", mode="lines",
                                    line=dict(color=ROUGE, width=2, dash="dot"))
                    fig.update_layout(
                        yaxis2=dict(overlaying="y", side="right", tickformat=".0%",
                                    showgrid=False, zeroline=True, zerolinecolor="#C7D0DA",
                                    title=dict(text="Écart relatif",
                                               font=dict(size=11, color=ARDOISE))))
                    afficher(styler(fig, 400, "KDA"))

                # ---- Composition emplois / ressources longues ------------------------
                colg, cold = st.columns([1, 1], gap="medium")

                for colonne, famille, titre, icone_bloc in (
                        (colg, "Composition des emplois à plus d'un an",
                         "Composition des emplois à plus d'un an", "contrat"),
                        (cold, "Composition des ressources à plus d'un an",
                         "Composition des ressources à plus d'un an", "monnaie")):
                    with colonne:
                        titre_section(titre, icone_bloc,
                                      "Évolution sur la fenêtre disponible, en KDA.")
                        bloc = CMP_MOIS[(CMP_MOIS["famille"] == famille) & (CMP_MOIS["type"] == "montant")]
                        # On retire la ligne de total, qui écraserait les composantes.
                        total_libelle = famille.replace("Composition des ", "").capitalize()
                        bloc = bloc[~bloc["indicateur"].str.lower().str.startswith(
                            ("emplois à plus", "ressources à plus"))]
                        bloc = bloc[~bloc["indicateur"].str.startswith("Dont")]
                        if bloc.empty:
                            graphe_vide()
                            continue
                        fig = go.Figure()
                        for i, indicateur in enumerate(bloc["indicateur"].unique()):
                            s = bloc[bloc["indicateur"] == indicateur].sort_values("date_colonne")
                            if s["valeur"].fillna(0).abs().sum() == 0:
                                continue          # composante toujours nulle : inutile
                            fig.add_bar(
                                x=[pd.Timestamp(d).strftime("%m/%y") for d in s["date_colonne"]],
                                y=s["valeur"],
                                name=indicateur[:38] + ("…" if len(indicateur) > 38 else ""),
                                marker_color=PALETTE_SERIES[i % len(PALETTE_SERIES)])
                        fig.update_layout(barmode="stack",
                                          legend=dict(font=dict(size=9.5)))
                        afficher(styler(fig, 400, "KDA"))

                # ---- Tableau détaillé -------------------------------------------------
                titre_section("Détail des indicateurs", "contrat",
                              "Toutes les valeurs du CMP, tous mois confondus.")
                pivot_cmp = CMP.pivot_table(index=["famille", "indicateur"],
                                            columns="date_colonne", values="valeur",
                                            aggfunc="first")
                pivot_cmp.columns = [pd.Timestamp(c).strftime("%m/%Y") for c in pivot_cmp.columns]
                pivot_cmp = pivot_cmp[sorted(pivot_cmp.columns,
                                             key=lambda c: (c[3:], c[:2]), reverse=True)]
                afficher_table(pivot_cmp.reset_index())
                st.download_button(
                    "Télécharger le CMP (Excel)",
                    vers_excel({"CMP Ressources": pivot_cmp.reset_index(),
                                "CMP détail long": CMP}),
                    file_name=f"cmp_ressources_{jj_mm_aaaa(ARRETE_CMP).replace('/', '-')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key="dl_cmp")


# ==============================================================================
# ONGLET 8 — LLD
# ==============================================================================
with onglets[7]:
    if _onglet_ouvert(7):
        # Les onglets sont crees pour tout le monde, mais leur contenu
        # n'est calcule que si le role de l'utilisateur y donne droit.
        # Le test est ici, avant tout calcul : un onglet interdit ne
        # declenche aucune lecture de donnees.
        if 7 not in ONGLETS_VISIBLES:
            acces_refuse()
        else:
            titre_section("Activité LLD — Location Longue Durée", "auto",
                          "Flotte gérée, portefeuille clients et recouvrement. "
                          "Périmètre national : cette activité n'est pas ventilée par agence.",
                          fraicheur="LLD")

            fl = filtrer_temps(donnees.lld_flotte)
            cl = filtrer_temps(donnees.lld_clients)
            fa = filtrer_temps(donnees.lld_facturation)

            fl_ref = donnees.lld_flotte[donnees.lld_flotte["mois_num"] == mois_ref]
            cl_ref = donnees.lld_clients[donnees.lld_clients["mois_num"] == mois_ref]

            flotte_n = float(fl_ref["valeur_n"].sum())
            flotte_n1 = float(fl_ref["valeur_n1"].sum())
            clients_n = float(cl_ref["valeur_n"].iloc[0]) if not cl_ref.empty else np.nan
            clients_n1 = float(cl_ref["valeur_n1"].iloc[0]) if not cl_ref.empty else np.nan

            fa_cum = donnees.lld_facturation[donnees.lld_facturation["mois_num"] <= mois_ref]
            ratio_lld = (fa_cum["encaissements"].sum() / fa_cum["facturation"].sum()
                         if fa_cum["facturation"].sum() else np.nan)

            ligne_kpi([
                carte_kpi("Flotte totale", entier(flotte_n),
                          f"véhicules · {ANNEE_N1} : {entier(flotte_n1)}",
                          delta=ds.variation(flotte_n, flotte_n1), sens="positif",
                          icone_nom="auto", accent=BLEU),
                carte_kpi("Clients LLD", entier(clients_n),
                          f"{ANNEE_N1} : {entier(clients_n1)}",
                          delta=ds.variation(clients_n, clients_n1), sens="positif",
                          icone_nom="banque", accent=TEAL),
                carte_kpi("Véhicules par client",
                          fr(flotte_n / clients_n if clients_n else np.nan, 1),
                          "intensité du parc par compte",
                          icone_nom="balance", accent=POURPRE),
                carte_kpi("Recouvrement LLD cumulé", pct(ratio_lld),
                          f"facturation {montant(fa_cum['facturation'].sum())}",
                          delta=(ratio_lld - 1) if not _est_vide(ratio_lld) else None,
                          sens="positif", icone_nom="monnaie", accent=JAUNE),
            ])

            st.write("")

            # --- Evolution de la flotte ----------------------------------------------
            if actif("Evolution de la Flotte (LLD)"):
                colg, cold = st.columns([3, 2], gap="medium")
                couleurs_lld = {"LLD": BLEU, "LCD": TEAL, "LOA": JAUNE, "MOTO": POURPRE}

                with colg:
                    titre_section("Evolution de la Flotte", "auto",
                                  "Barres empilées : composition du parc par formule.")
                    if fl.empty:
                        graphe_vide()
                    else:
                        mois = sorted(fl["mois_num"].unique())
                        x = [ds.MOIS_COURT[m - 1] for m in mois]
                        fig = go.Figure()
                        for cat, coul in couleurs_lld.items():
                            s = fl[fl["categorie"] == cat].sort_values("mois_num")
                            fig.add_bar(x=x, y=s["valeur_n"], name=cat, marker_color=coul)
                        if comparer_n1:
                            tot1 = fl.groupby("mois_num")["valeur_n1"].sum().reindex(mois)
                            fig.add_scatter(x=x, y=tot1, name=f"Total {ANNEE_N1}",
                                            mode="lines+markers",
                                            line=dict(color=ARDOISE, width=2.5, dash="dash"),
                                            marker=dict(size=8, symbol="square"))
                        fig.update_layout(barmode="stack")
                        afficher(styler(fig, 400, "Véhicules"))

                with cold:
                    titre_section("Composition au mois arrêté", "auto",
                                  f"Parc au {ds.MOIS_FR[mois_ref - 1]}.")
                    if fl_ref.empty:
                        graphe_vide()
                    else:
                        fig = go.Figure(go.Pie(
                            labels=fl_ref["categorie"], values=fl_ref["valeur_n"], hole=.55,
                            marker=dict(colors=[couleurs_lld.get(c, ARDOISE)
                                                for c in fl_ref["categorie"]],
                                        line=dict(color=SURFACE, width=2)),
                            textinfo="label+percent", textfont=dict(size=11),
                            hovertemplate="%{label} : %{value:,.0f} véhicules<extra></extra>"))
                        fig.add_annotation(text=f"<b>{entier(flotte_n)}</b><br>"
                                                f"<span style='font-size:10px'>véhicules</span>",
                                           showarrow=False, font=dict(size=17, color=BLEU_NUIT))
                        fig.update_layout(hovermode=False)
                        afficher(styler(fig, 400, legende=False))

                # Variation par formule : ou se joue la croissance du parc
                if not fl_ref.empty and comparer_n1:
                    d = fl_ref.copy()
                    d["var"] = ds.variation(d["valeur_n"], d["valeur_n1"])
                    fig = go.Figure(go.Bar(
                        x=d["categorie"], y=d["var"],
                        marker_color=[TEAL if v >= 0 else ROUGE for v in d["var"].fillna(0)],
                        text=[f"{pct(v, 1, True)}  ({entier(n)} vs {entier(n1)})"
                              for v, n, n1 in zip(d["var"], d["valeur_n"], d["valeur_n1"])],
                        textposition="outside", textfont=dict(size=10)))
                    fig.update_layout(title=f"Variation du parc par formule — "
                                            f"{ds.MOIS_FR[mois_ref - 1]}")
                    afficher(styler(fig, 320, "Variation", legende=False, pct_y=True))

            # --- Evolution client -----------------------------------------------------
            if actif("Evolution Client (LLD)"):
                colg, cold = st.columns([1, 1], gap="medium")
                with colg:
                    titre_section("Evolution Client", "banque", "Nombre de comptes actifs.")
                    if cl.empty:
                        graphe_vide()
                    else:
                        x = [ds.MOIS_COURT[m - 1] for m in cl["mois_num"]]
                        fig = go.Figure()
                        if comparer_n1:
                            fig.add_scatter(x=x, y=cl["valeur_n1"], name=str(ANNEE_N1),
                                            mode="lines+markers",
                                            line=dict(color=BLEU_CLAIR, width=2, dash="dash"),
                                            marker=dict(size=7))
                        fig.add_scatter(x=x, y=cl["valeur_n"], name=str(ANNEE_N),
                                        mode="lines+markers",
                                        line=dict(color=BLEU_NUIT, width=3),
                                        marker=dict(size=9))
                        afficher(styler(fig, 330, "Clients"))

                with cold:
                    titre_section("Parc moyen par client", "balance",
                                  "Un ratio en hausse traduit un approfondissement "
                                  "des comptes existants plutôt qu'une conquête.")
                    if cl.empty or fl.empty:
                        graphe_vide()
                    else:
                        tot = fl.groupby("mois_num")["valeur_n"].sum()
                        base = cl.set_index("mois_num")["valeur_n"]
                        ratio = (tot / base).dropna()
                        x = [ds.MOIS_COURT[m - 1] for m in ratio.index]
                        fig = go.Figure(go.Scatter(
                            x=x, y=ratio.values, mode="lines+markers",
                            line=dict(color=POURPRE, width=3), marker=dict(size=8),
                            fill="tozeroy", fillcolor=("rgba(155,127,201,.16)" if SOMBRE else "rgba(107,78,155,.10)")))
                        afficher(styler(fig, 330, "Véhicules / client", legende=False))

            # --- Facturation et recouvrement LLD --------------------------------------
            if actif("Facturation versus encaissement du mois (LLD)"):
                titre_section("Facturation versus encaissement du mois", "monnaie",
                              "Montants en KDA. Le ratio LLD oscille fortement d'un mois "
                              "à l'autre : la lecture cumulée est plus fiable.")
                if fa.empty:
                    graphe_vide()
                else:
                    x = [ds.MOIS_COURT[m - 1] for m in fa["mois_num"]]
                    fig = go.Figure()
                    fig.add_bar(x=x, y=fa["facturation"], name="Facturation",
                                marker_color=BLEU_CLAIR)
                    fig.add_bar(x=x, y=fa["encaissements"], name="Encaissements",
                                marker_color=BLEU)
                    fig.add_scatter(x=x, y=fa["ratio"], name="Ratio", yaxis="y2",
                                    mode="lines+markers", line=dict(color=JAUNE, width=3),
                                    marker=dict(size=9, symbol="diamond"))
                    fig.add_hline(y=1, yref="y2", line=dict(color=ROUGE, width=1, dash="dot"))
                    fig.update_layout(barmode="group",
                                      yaxis2=dict(overlaying="y", side="right",
                                                  tickformat=".0%", showgrid=False,
                                                  range=[0, 1.6]))
                    afficher(styler(fig, 390, "KDA"))
                    if montrer_tables:
                        bloc_donnees(fa, "Facturation LLD", "lld_facturation")


# ==============================================================================
# ONGLET 8 — BUDGET & ECARTS
# ==============================================================================
with onglets[8]:
    if _onglet_ouvert(8):
        # Les onglets sont crees pour tout le monde, mais leur contenu
        # n'est calcule que si le role de l'utilisateur y donne droit.
        # Le test est ici, avant tout calcul : un onglet interdit ne
        # declenche aucune lecture de donnees.
        if 8 not in ONGLETS_VISIBLES:
            acces_refuse()
        else:
            if not actif("Budget annuel"):
                st.info("Le tableau « Budget annuel » est masqué dans les filtres.")
            else:
                titre_section("Budget annuel et taux de réalisation", "budget",
                              f"Le budget est proraté au mois arrêté "
                              f"({mois_ref}/12 de l'enveloppe annuelle) pour comparer "
                              f"ce qui est comparable.")

                bloc_budget = st.radio("Bloc analysé", ["Approbations", "Mises en force"],
                                       horizontal=True, key="budget_bloc")

                b = BUD[(BUD["agence"] == perimetre) & (BUD["bloc"] == bloc_budget)].copy()
                b = b[b["produit"].isin(produits + ["Global"])]
                b["realise_periode"] = [cumul_bloc(perimetre, bloc_budget, p)[0]
                                        for p in b["produit"]]
                b["budget_prorata"] = b["budget_annuel"] * mois_ref / 12
                b["taux"] = b["realise_periode"] / b["budget_prorata"].replace(0, np.nan)
                b["ecart"] = b["realise_periode"] - b["budget_prorata"]

                # --- Jauges par produit ----------------------------------------------
                if b.empty:
                    graphe_vide("Aucune donnée budgétaire pour ce périmètre")
                else:
                    colonnes = st.columns(len(b), gap="small")
                    for col, (_, r) in zip(colonnes, b.iterrows()):
                        couleur = (TEAL if r["taux"] >= 1 else
                                   JAUNE if r["taux"] >= .85 else ROUGE)
                        fig = go.Figure(go.Indicator(
                            mode="gauge+number",
                            value=float(r["taux"] * 100) if not _est_vide(r["taux"]) else 0,
                            number=dict(suffix=" %", font=dict(size=22, color=TEXTE_FORT)),
                            title=dict(text=r["produit"].replace("Leasing ", ""),
                                       font=dict(size=12, color=TEXTE_DOUX)),
                            gauge=dict(
                                axis=dict(range=[0, max(150, float(r["taux"] * 100) + 20
                                                        if not _est_vide(r["taux"]) else 150)],
                                          tickwidth=1, tickcolor=BORDURE,
                                          tickfont=dict(size=9, color=TEXTE_DOUX)),
                                bar=dict(color=couleur, thickness=.72),
                                bgcolor=SURFACE, borderwidth=1, bordercolor=BORDURE,
                                # Zones de fond : rouge pâle / jaune pâle / vert pâle en
                                # thème clair, versions assombries en thème sombre.
                                steps=[dict(range=[0, 85],
                                            color="#33211F" if SOMBRE else "#FBEDEC"),
                                       dict(range=[85, 100],
                                            color="#332C14" if SOMBRE else "#FEF6E0"),
                                       dict(range=[100, 150],
                                            color="#17302C" if SOMBRE else "#E9F5F2")],
                                threshold=dict(line=dict(color=TEXTE_FORT, width=3),
                                               thickness=.85, value=100)),
                        ))
                        fig.update_layout(height=210, margin=dict(l=14, r=14, t=34, b=6),
                                          paper_bgcolor="rgba(0,0,0,0)")
                        with col:
                            afficher(fig)

                # --- Réalisé vs budget ------------------------------------------------
                titre_section("Réalisé, budget proraté et enveloppe annuelle", "balance",
                              "La barre claire est l'enveloppe annuelle, le repère "
                              "vertical le budget attendu à date.")
                fig = go.Figure()
                etq = [p.replace("Leasing ", "") for p in b["produit"]]
                # CORRIGE le 26/08/2026 : les barres utilisaient des labels TEXTE
                # (y=etq) pour l'axe, ce qui en fait un axe "categorie". Le repere
                # "Budget prorate" (scatter) utilisait lui des positions NUMERIQUES
                # (y=[i-.34, i+.34]) -- les deux systemes ne s'alignent pas sur un
                # axe categorie, d'ou les reperes qui apparaissaient sur une
                # echelle totalement deconnectee des barres (visible sur capture
                # d'ecran : reperes entre 0 et 3.34, barres jusqu'a 20M+).
                # Fix : axe reellement NUMERIQUE (0, 1, 2...), les noms de
                # produits deviennent de simples etiquettes affichees dessus --
                # les deux traces partagent alors les memes coordonnees.
                positions = list(range(len(b)))
                fig.add_bar(y=positions, x=b["budget_annuel"], orientation="h",
                            name="Budget annuel", marker_color=GRIS_CLAIR, width=.62)
                fig.add_bar(y=positions, x=b["realise_periode"], orientation="h",
                            name=f"Réalisé à fin {ds.MOIS_FR[mois_ref - 1]}",
                            marker_color=BLEU, width=.30,
                            text=[montant(v) for v in b["realise_periode"]],
                            textposition="auto", textfont=dict(size=10, color="#FFFFFF"))
                for i, (_, r) in enumerate(b.iterrows()):
                    fig.add_scatter(x=[r["budget_prorata"], r["budget_prorata"]],
                                    y=[i - .34, i + .34], mode="lines",
                                    line=dict(color=JAUNE, width=4), showlegend=(i == 0),
                                    name="Budget proraté",
                                    hovertemplate=f"Budget proraté : "
                                                  f"{montant(r['budget_prorata'])}<extra></extra>")
                fig.update_yaxes(tickmode="array", tickvals=positions, ticktext=etq)
                fig.update_layout(barmode="overlay", hovermode="y")
                afficher(styler(fig, 90 * len(b) + 130, "KDA"))

                # --- Ecarts par agence ------------------------------------------------
                if perimetre == ds.PERIMETRE_GLOBAL:
                    titre_section("Écart au budget par agence", "banque",
                                  "Écart en pourcentage entre le réalisé cumulé et "
                                  "le budget proraté à date.")
                    lignes = []
                    for ag in agences_comparees:
                        ba = BUD[(BUD["agence"] == ag) & (BUD["bloc"] == bloc_budget)
                                 & (BUD["produit"] == "Global")]
                        budget_annuel = float(ba["budget_annuel"].sum())
                        prorata = budget_annuel * mois_ref / 12
                        realise = cumul_bloc(ag, bloc_budget, "Global")[0]
                        lignes.append({"Agence": ds.libelle(ag),
                                       "Réalisé": realise, "Budget proraté": prorata,
                                       "Budget annuel": budget_annuel,
                                       "Écart": (realise / prorata - 1) if prorata else np.nan})
                    dfb = pd.DataFrame(lignes).sort_values("Écart")
                    fig = go.Figure(go.Bar(
                        x=dfb["Écart"], y=dfb["Agence"], orientation="h",
                        marker_color=[TEAL if v >= 0 else ROUGE for v in dfb["Écart"].fillna(0)],
                        text=[pct(v, 1, True) for v in dfb["Écart"]],
                        textposition="outside", textfont=dict(size=10)))
                    fig.add_vline(x=0, line=dict(color=BLEU_NUIT, width=1.5))
                    fig.update_xaxes(tickformat=".0%")
                    fig.update_layout(hovermode="y")
                    afficher(styler(fig, 30 * len(dfb) + 140, legende=False))
                    bloc_donnees(dfb, f"Budget {bloc_budget} par agence",
                                 f"budget_{bloc_budget.lower().replace(' ', '_')}")


# ==============================================================================
# ONGLET 9 — DONNEES
# ==============================================================================
with onglets[9]:
    if _onglet_ouvert(9):
        # Les onglets sont crees pour tout le monde, mais leur contenu
        # n'est calcule que si le role de l'utilisateur y donne droit.
        # Le test est ici, avant tout calcul : un onglet interdit ne
        # declenche aucune lecture de donnees.
        if 9 not in ONGLETS_VISIBLES:
            acces_refuse()
        else:
            titre_section("Données sources", "contrat")

            catalogue = {
                "Commercial (approbations, MEF, taux)": donnees.commercial,
                "Budget": donnees.budget,
                "Stock en attente": donnees.stock,
                "Encours productif": donnees.encours,
                "Structure du portefeuille": donnees.portefeuille,
                "Recouvrement amiable": donnees.recouvrement,
                "Recouvrement contentieux": donnees.contentieux,
                "Qualité d'acceptation": donnees.qualite,
                "LLD — flotte": donnees.lld_flotte,
                "LLD — clients": donnees.lld_clients,
                "LLD — facturation": donnees.lld_facturation,
            }

            choix = st.selectbox("Table", list(catalogue.keys()))
            table = catalogue[choix].copy()

            restreindre = st.checkbox(
                "Appliquer les filtres de la barre latérale (périmètre et période)",
                value=True)
            if restreindre:
                if "agence" in table.columns:
                    table = table[table["agence"] == perimetre]
                if "mois_num" in table.columns:
                    table = table[(table["mois_num"] >= mois_debut)
                                  & (table["mois_num"] <= mois_fin)]

            st.caption(f"{len(table):,} lignes × {table.shape[1]} colonnes"
                       .replace(",", ESPACE))
            afficher_table(table)

            col1, col2 = st.columns([1, 1])
            col1.download_button(
                "Télécharger cette table (CSV)",
                table.to_csv(index=False, sep=";", decimal=",").encode("utf-8-sig"),
                file_name="table_reporting.csv", mime="text/csv")

            # CHANGE le 09/11/2026 (demande du metier) : le bouton telecharge le
            # classeur du MOIS CHOISI dans la barre laterale (avant : toujours le
            # plus recent). Changer le mois a gauche change donc le fichier
            # propose ; un mois sans classeur donne un bouton grise.
            _nom_mois_choisi = f"{_contrat.MOIS_FR[date_choisie.month - 1]} {date_choisie.year}"
            chemin_archive_choisie = archive_mensuelle.chemin_archive_mois(
                date_choisie.year, date_choisie.month, str(ds.DOSSIER_ARCHIVES_DEFAUT))
            if chemin_archive_choisie is not None:
                with open(chemin_archive_choisie, "rb") as f:
                    contenu_archive = f.read()
                col2.download_button(
                    f"Télécharger le reporting ({_nom_mois_choisi})",
                    contenu_archive,
                    file_name=chemin_archive_choisie.name,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key="telecharger_reporting_mois")
            else:
                col2.button(f"Télécharger le reporting ({_nom_mois_choisi})", disabled=True,
                            key="telecharger_reporting_mois_absent",
                            help=f"Pas de classeur mensuel pour {_nom_mois_choisi} "
                                 f"(mois en cours, ou pas encore produit).")


# ==============================================================================
# ONGLET 11 — ALIMENTATION
# ==============================================================================
# C'est ici que le metier depose les classeurs CMP Ressources et LLD.
#
# Pourquoi un onglet plutot qu'un bouton d'import en haut de page : le depot
# est un ACTE DE GESTION, pas un reglage d'affichage. Il modifie ce que tous
# les autres utilisateurs verront. Il merite donc son propre espace, avec un
# controle d'acces, un apercu avant validation et un journal.
def _repercuter_sur_reporting(domaine_cle: str, annee_cible: int, mois_cible: int,
                              debut_message: str) -> list:
    """
    AJOUTE le 09/11/2026. Met a jour le classeur Excel du mois et, pour la
    LLD, la photo du dernier jour (lue par l'onglet LLD), apres un depot OU
    une annulation de depot. Avant, ce code n'existait que pour le depot :
    une annulation laissait les chiffres annules dans le classeur et sur le
    dashboard, sans rien dire.

    debut_message : "Dépôt bien enregistré" ou "Annulation bien enregistrée"
    (debut des messages d'erreur, pour dire que l'operation elle-meme a reussi).

    Renvoie une liste de messages (type, texte, detail) a afficher ; type =
    "succes", "info", "avertissement" ou "erreur". Ne leve jamais d'erreur.
    """
    messages = []
    dernier_jour_mois = calendar.monthrange(annee_cible, mois_cible)[1]
    date_cible = date(annee_cible, mois_cible, dernier_jour_mois)
    nom_mois_cible = _contrat.MOIS_FR[mois_cible - 1]

    chemin_archive_existante = archive_mensuelle.chemin_archive_mois(
        annee_cible, mois_cible, str(ds.DOSSIER_ARCHIVES_DEFAUT))
    if chemin_archive_existante is None:
        # Mois pas encore genere : rien a faire, la prochaine generation
        # relira l'historique (archive_mensuelle.py, _ecrire_lld/_ecrire_cmp).
        messages.append((
            "info",
            f"Le reporting de {nom_mois_cible} {annee_cible} n'est pas encore "
            f"généré — cette modification sera intégrée automatiquement dès sa "
            f"génération.", None))
        return messages

    # (a) Le classeur Excel du mois (feuilles LLD / CMP)
    classeur_ok = True
    try:
        infos = archive_mensuelle.remplir_lld_cmp(
            chemin_archive_existante, annee_cible, mois_cible)
    except Exception as erreur_maj:
        classeur_ok = False
        messages.append((
            "erreur",
            f"{debut_message}, mais le **classeur Excel de {nom_mois_cible} "
            f"{annee_cible} n'a pas été mis à jour**. Prévenez l'équipe "
            f"reporting : rien n'est perdu, la mise à jour pourra être refaite.",
            f"{type(erreur_maj).__name__} : {erreur_maj}"))
    else:
        # AJOUTE le 09/11/2026 : le recalcul Excel peut echouer sans erreur
        # (il renvoie juste un message). Le classeur est alors bien mis a
        # jour, mais ses formules (cumuls, variations) n'ont plus de
        # resultat enregistre : un apercu Outlook / telephone les montre vides.
        if not infos.get("recalcul_ok", True):
            messages.append((
                "avertissement",
                f"Le classeur Excel de {nom_mois_cible} {annee_cible} a été mis à "
                f"jour, mais **pas recalculé** : les cumuls et variations "
                f"apparaîtront vides tant qu'il n'aura pas été ouvert dans Excel.",
                infos.get("recalcul")))

    # (b) La photo du dernier jour, que lit l'onglet LLD. Le CMP se lit deja
    # en direct sur le dashboard : rien a rafraichir pour lui.
    photo_ok = True
    if domaine_cle == "lld":
        try:
            giq.rafraichir_lld(date_cible)
        except Exception as erreur_photo:
            photo_ok = False
            messages.append((
                "erreur",
                f"{debut_message}, mais **l'onglet LLD du dashboard n'a pas été "
                f"mis à jour** pour {nom_mois_cible} {annee_cible}. Prévenez "
                f"l'équipe reporting.",
                f"{type(erreur_photo).__name__} : {erreur_photo}"))

    if classeur_ok and photo_ok:
        messages.append((
            "info",
            f"Le reporting de **{nom_mois_cible} {annee_cible}** existait déjà — "
            f"mis à jour immédiatement, visible dès maintenant sur le dashboard "
            f"et dans l'archive Excel.", None))
    return messages


with onglets[10]:
    if _onglet_ouvert(10):
        # Les onglets sont crees pour tout le monde, mais leur contenu
        # n'est calcule que si le role de l'utilisateur y donne droit.
        # Le test est ici, avant tout calcul : un onglet interdit ne
        # declenche aucune lecture de donnees.
        if 10 not in ONGLETS_VISIBLES:
            acces_refuse()
        else:

            # Les droits viennent desormais de l'authentification LDAP, plus du
            # mecanisme provisoire de magasin.py. On distingue le CMP du LLD : la
            # Direction Financiere depose l'un, le service LLD depose l'autre, et
            # aucun des deux n'a de raison de deposer le fichier de l'autre.
            utilisateur = UTILISATEUR
            peut_cmp = DROITS["importer_cmp"]
            peut_lld = DROITS["importer_lld"]
            peut_importer = peut_cmp or peut_lld

            titre_section("Alimentation des données métier", "contrat")

            # ---- Identite et droits --------------------------------------------
            domaines = []
            if peut_cmp:
                domaines.append("CMP Ressources")
            if peut_lld:
                domaines.append("LLD")

            if peut_importer:
                st.success(
                    f"Connecté en tant que **{utilisateur['nom']}** — autorisé à "
                    f"déposer : {' et '.join(domaines)}.")
            else:
                st.info(
                    f"Connecté en tant que **{utilisateur['nom']}** "
                    f"({auth_config.libelle_roles(utilisateur['roles'])}). "
                    f"Vous pouvez consulter l'historique et les dates d'arrêté, "
                    f"mais le dépôt de fichiers est réservé aux directions "
                    f"productrices de la donnée.")

            # ---- Etat courant --------------------------------------------------------
            st.write("")
            j = magasin.journal()
            ligne_kpi([
                carte_kpi("CMP Ressources", jj_mm_aaaa(ARRETE_CMP),
                          f"{len(CMP['date_colonne'].unique()) if not CMP.empty else 0} mois "
                          f"d'historique conservés",
                          icone_nom="monnaie", accent=BLEU),
                carte_kpi("LLD", jj_mm_aaaa(ARRETE_LLD),
                          f"{len(LLD_LONG['date_arrete'].unique()) if not LLD_LONG.empty else 0} "
                          f"arrêtés enregistrés",
                          icone_nom="auto", accent=TEAL),
                carte_kpi("Dépôts enregistrés", entier(len(j)),
                          f"dernier : {jj_mm_aaaa(j['date_depot'].max()) if not j.empty else '—'}",
                          icone_nom="contrat", accent=ARDOISE),
                carte_kpi("Emplacement", "Local",
                          f"{magasin.RACINE.resolve()}",
                          icone_nom="banque", accent=JAUNE),
            ])

            # ---- Depot d'un classeur -------------------------------------------------
            st.write("")
            titre_section("Déposer le classeur du mois", "contrat",
                          "Choisissez le domaine que vous déposez, puis sélectionnez "
                          "le mois d'arrêté. Un mois déjà présent est remplacé par la "
                          "version la plus récente : le métier peut donc corriger un "
                          "arrêté publié.")

            # AJOUTE (08/11/2026) : resultat du DERNIER depot, garde en memoire de
            # session pour survivre au rechargement de la page qui suit le depot.
            # Reste affiche jusqu'au depot suivant, ou jusqu'au clic sur "Masquer".
            messages_depot = st.session_state.get("messages_depot")
            if messages_depot:
                st.markdown("**Résultat de la dernière opération (dépôt ou annulation) :**")
                for type_message, texte, detail in messages_depot:
                    if type_message == "succes":
                        st.success(texte)
                    elif type_message == "info":
                        st.info(texte)
                    elif type_message == "avertissement":
                        st.warning(texte)
                        if detail:
                            with st.expander("Détail technique (pour l'équipe reporting)"):
                                st.code(detail, language=None)
                    else:
                        st.error(texte)
                        if detail:
                            # Le detail technique est replie : utile a l'equipe
                            # reporting, sans encombrer l'ecran du metier.
                            with st.expander("Détail technique (pour l'équipe reporting)"):
                                st.code(detail, language=None)
                if st.button("Masquer ce résultat", key="masquer_messages_depot"):
                    st.session_state.pop("messages_depot", None)
                    st.rerun()

            if not peut_importer:
                st.info("Dépôt désactivé pour votre compte.")
            else:
                # --- Choix du domaine AVANT le fichier --------------------------------
                # Le métier choisit explicitement ce qu'il dépose. Ça évite qu'un
                # vieux fichier contenant les deux feuilles écrase des données
                # récentes sur la mauvaise feuille.
                domaines_disponibles = []
                if peut_cmp:
                    domaines_disponibles.append("CMP Ressources")
                if peut_lld:
                    domaines_disponibles.append("LLD")

                if not domaines_disponibles:
                    st.info("Dépôt désactivé pour votre compte.")
                else:
                    domaine_choisi = st.radio(
                        "Domaine à déposer",
                        domaines_disponibles,
                        horizontal=True,
                        key="domaine_depot")

                    # --- Mois d'arrêté explicite --------------------------------------
                    # Ne pas se fier au nom du fichier ni à ce que le classeur
                    # contient : le métier déclare lui-même le mois qu'il dépose.
                    col_m, col_a, _ = st.columns([2, 2, 4])
                    with col_m:
                        # CORRIGE le 29/08/2026 : sans 'index=', ce selectbox
                        # retombe sur Janvier (premiere option) des que sa
                        # memoire de widget est vide -- ce qui arrive a CHAQUE
                        # rafraichissement de page, meme avec la connexion
                        # desormais persistante (celle-ci ne restaure que
                        # l'identite, pas les autres widgets). Bug reel
                        # constate : un depot enregistre sous Janvier au lieu
                        # du mois reellement voulu, juste apres un F5. Le
                        # defaut pointe maintenant sur le mois actuellement
                        # consulte dans le dashboard (mois_ref) -- plus proche
                        # de ce que la personne veut deposer, et bien moins
                        # risque qu'un Janvier fixe.
                        if "mois_depot" not in st.session_state:
                            st.session_state["mois_depot"] = mois_ref
                        mois_depot = st.selectbox(
                            "Mois d'arrêté",
                            options=list(range(1, 13)),
                            format_func=lambda m: _contrat.MOIS_FR[m - 1],
                            key="mois_depot")
                    with col_a:
                        if "annee_depot" not in st.session_state:
                            st.session_state["annee_depot"] = ANNEE_N
                        annee_depot = st.number_input(
                            "Année", min_value=2020, max_value=2100,
                            step=1, key="annee_depot")

                    depot = st.file_uploader(
                        f"Fichier {domaine_choisi} (.xlsx)", type=["xlsx"],
                        key="depot_metier",
                        help=f"Classeur contenant la feuille « {domaine_choisi} ».")

                if depot is not None:
                    # --- Apercu avant validation --------------------------------------
                    try:
                        apercu = magasin.inspecter_classeur(
                            io.BytesIO(depot.getvalue()), depot.name)
                    except Exception as erreur:
                        apercu = {"erreurs": [str(erreur)], "domaines": []}

                    for erreur in apercu.get("erreurs", []):
                        st.error(erreur)

                    # Filtrer l'aperçu sur le seul domaine choisi
                    domaines_apercu = [
                        d for d in apercu.get("domaines", [])
                        if d["domaine"] == domaine_choisi
                        or d["domaine"].startswith("CMP") and domaine_choisi == "CMP Ressources"]

                    if not domaines_apercu and not apercu.get("erreurs"):
                        st.warning(
                            f"La feuille « {domaine_choisi} » n'a pas été trouvée "
                            f"dans ce fichier. Feuilles présentes : "
                            f"{', '.join(apercu.get('feuilles', []))}.")

                    if domaines_apercu:
                        mois_nom = _contrat.MOIS_FR[int(mois_depot) - 1]
                        st.markdown("**Contenu détecté :**")
                        for d in domaines_apercu:
                            st.markdown(
                                f"- **{d['domaine']}** — "
                                f"{d['lignes']} lignes, {d['mois']} mois dans le fichier"
                                + (" · *remplace un arrêté déjà enregistré*"
                                   if d.get("deja_present") else ""))
                        st.info(
                            f"Ce dépôt sera enregistré comme l'arrêté de "
                            f"**{mois_nom} {int(annee_depot)}** pour **{domaine_choisi}**.")

                        confirmer = st.checkbox(
                            "J'ai vérifié le contenu ci-dessus et je confirme le dépôt",
                            key="confirmer_depot")

                        if st.button("Enregistrer dans l'historique", type="primary",
                                     disabled=not confirmer):
                            # CHANGE (08/11/2026) : les messages du depot ne sont
                            # plus affiches directement. La page est rechargee
                            # juste apres (st.rerun, plus bas) et tout message
                            # affiche avant disparaissait en une fraction de
                            # seconde -- y compris l'avertissement d'echec de la
                            # mise a jour du classeur (cas vecu le 08/11/2026 :
                            # depot enregistre, classeur et photo non mis a jour,
                            # aucun message visible). On les range dans
                            # 'messages' ; ils sont gardes en memoire de session
                            # et affiches APRES le rechargement (voir
                            # _afficher_messages_depot, juste au-dessus du
                            # formulaire), jusqu'au prochain depot.
                            messages = []   # liste de (type, texte, detail)

                            # On force le domaine choisi ET la date déclarée par
                            # le métier -- pas la date lue dans le classeur.
                            domaine_cle = ("cmp" if domaine_choisi.startswith("CMP")
                                           else "lld")
                            resultat = magasin.ingerer_classeur(
                                io.BytesIO(depot.getvalue()), depot.name,
                                utilisateur=utilisateur["login"],
                                domaines_autorises=[domaine_cle],
                                date_arrete_forcee=pd.Timestamp(
                                    year=int(annee_depot), month=int(mois_depot),
                                    day=1) + pd.offsets.MonthEnd(0))
                            for d in resultat["domaines"]:
                                messages.append((
                                    "succes",
                                    f"{d['domaine']} enregistré — arrêté au "
                                    f"{jj_mm_aaaa(d.get('arrete'))}, "
                                    f"{d.get('lignes', 0)} lignes versées.", None))

                                # Repercussion immediate sur le classeur du mois et
                                # sur la photo (voir _repercuter_sur_reporting).
                                messages.extend(_repercuter_sur_reporting(
                                    domaine_cle, int(annee_depot), int(mois_depot),
                                    "Dépôt bien enregistré"))

                            for erreur in resultat["erreurs"]:
                                messages.append(("erreur", erreur, None))

                            # Gardes pour l'affichage apres rechargement.
                            st.session_state["messages_depot"] = messages

                            if resultat["domaines"]:
                                st.cache_data.clear()
                                # CORRIGE le 29/08/2026 : sans ceci, le file_uploader
                                # (key="depot_metier") garde son fichier "selectionne"
                                # meme apres le rerun -- Streamlit ne vide jamais un
                                # uploader tout seul. Vider explicitement la cle fait
                                # repartir sur un uploader vide, propre pour le
                                # prochain depot.
                                st.session_state.pop("depot_metier", None)
                            st.rerun()

            # ---- Journaux ----------------------------------------------------------
            # DEPLACES le 18/10/2026 dans l'onglet Administration (journal des
            # depots, des connexions, des acces, historique des categories de
            # risque), avec filtres et export pour l'audit.
            if ONGLET_ADMIN:
                st.caption("Les journaux (dépôts, connexions, accès, catégories de "
                           "risque) sont dans l'onglet **Administration**.")

            # ---- Correction d'un depot errone ---------------------------------------
            if peut_importer and not j.empty:
                with st.expander("Annuler le dernier dépôt", expanded=False):
                    # CHANGE (09/11/2026) : l'ancien texte disait « le mois
                    # precedent redevient la reference » -- faux : c'est le DEPOT
                    # precedent (souvent du meme mois) qui reprend la main. Cas
                    # vecu : deux depots LLD d'octobre identiques, annuler le
                    # dernier ne changeait donc rien a l'ecran.
                    st.markdown(
                        "Retire de l'historique le dernier dépôt d'un domaine. Le "
                        "fichier d'origine reste archivé : rien n'est définitivement "
                        "perdu. **Si un dépôt plus ancien existe pour le même mois, "
                        "ce sont ses chiffres qui s'appliquent à nouveau** ; pour "
                        "retirer complètement un mois, annulez aussi ce dépôt-là.")
                    colg, cold = st.columns([2, 1])
                    domaine_annule = colg.selectbox(
                        "Domaine", ["cmp", "lld"],
                        format_func=lambda d: "CMP Ressources" if d == "cmp" else "LLD",
                        key="domaine_annule")
                    # AJOUTE (09/11/2026) : on montre AVANT le clic quel depot
                    # sera annule, et ce qui restera pour son mois.
                    _depots_dom = j[j["domaine"] == domaine_annule].sort_values("date_depot")
                    if _depots_dom.empty:
                        colg.caption("Aucun dépôt enregistré pour ce domaine.")
                    else:
                        _dernier = _depots_dom.iloc[-1]
                        _meme_mois = _depots_dom.iloc[:-1]
                        _meme_mois = _meme_mois[pd.to_datetime(_meme_mois["date_arrete"])
                                                == pd.Timestamp(_dernier["date_arrete"])]
                        colg.caption(
                            f"Dépôt qui sera annulé : déposé le "
                            f"{pd.Timestamp(_dernier['date_depot']):%d/%m/%Y à %H:%M}, "
                            f"arrêté au {pd.Timestamp(_dernier['date_arrete']):%d/%m/%Y}"
                            f" ({_dernier.get('fichier', '')}). "
                            + (f"Après annulation, le dépôt du "
                               f"{pd.Timestamp(_meme_mois.iloc[-1]['date_depot']):%d/%m/%Y à %H:%M} "
                               f"redeviendra la référence pour ce mois."
                               if not _meme_mois.empty else
                               "Aucun autre dépôt pour ce mois : ses chiffres seront retirés."))
                    if cold.button("Annuler ce dépôt", key="bouton_annuler"):
                        # CHANGE (09/11/2026) : (1) le message etait efface par le
                        # st.rerun() juste apres ; (2) le classeur et la photo du
                        # mois concerne n'etaient PAS mis a jour : ils gardaient
                        # les chiffres annules. On note d'abord le mois du depot
                        # annule (son arrete), puis on repercute comme un depot.
                        depots_domaine = j[j["domaine"] == domaine_annule]
                        arrete_annule = (pd.Timestamp(depots_domaine.sort_values(
                            "date_depot").iloc[-1]["date_arrete"])
                            if not depots_domaine.empty else None)

                        message = magasin.annuler_dernier_depot(domaine_annule)
                        annule = message.startswith("Dépôt du")
                        messages = [("succes" if annule else "info", message, None)]
                        # AJOUTE (09/11/2026) : dire ce qui s'applique maintenant
                        # pour ce mois (sinon « rien n'a change » parait un bug).
                        if annule and arrete_annule is not None and not pd.isna(arrete_annule):
                            _restants = magasin.journal()
                            if not _restants.empty:
                                _restants = _restants[
                                    (_restants["domaine"] == domaine_annule)
                                    & (pd.to_datetime(_restants["date_arrete"]) == arrete_annule)]
                            _nom_mois = (f"{_contrat.MOIS_FR[arrete_annule.month - 1]} "
                                         f"{arrete_annule.year}")
                            if _restants is not None and not _restants.empty:
                                _ref = pd.Timestamp(_restants.sort_values("date_depot")
                                                    .iloc[-1]["date_depot"])
                                messages.append((
                                    "info",
                                    f"Il reste un dépôt plus ancien pour {_nom_mois} "
                                    f"(déposé le {_ref:%d/%m/%Y à %H:%M}) : ce sont "
                                    f"maintenant ses chiffres qui s'appliquent. S'il "
                                    f"contient les mêmes chiffres, rien ne change à "
                                    f"l'écran. Pour retirer complètement {_nom_mois}, "
                                    f"annulez aussi ce dépôt.", None))
                            else:
                                messages.append((
                                    "info",
                                    f"Plus aucun dépôt pour {_nom_mois} : ses chiffres "
                                    f"sont retirés.", None))
                        if annule and arrete_annule is not None and not pd.isna(arrete_annule):
                            messages.extend(_repercuter_sur_reporting(
                                domaine_annule, int(arrete_annule.year),
                                int(arrete_annule.month), "Annulation bien enregistrée"))
                        st.session_state["messages_depot"] = messages
                        st.cache_data.clear()
                        st.rerun()

            # ==========================================================================
            # DEROGATIONS SUR LES CATEGORIES DE RISQUE  (ajoute le 26/08/2026)
            # ==========================================================================
            # Contrairement a CMP/LLD (qui accumulent dans un CSV local, sans risque
            # pour la base de production), une derogation ECRIT DIRECTEMENT dans la
            # base Gestion (table Client) -- c'est le meme mecanisme que le script
            # CLI backend/run/derogations.py, reutilise ici tel quel (aucune
            # logique dupliquee), avec les MEMES garde-fous :
            #   - controle complet AVANT tout aperçu (fichier vide, colonnes
            #     manquantes, valeurs hors bornes, doublons, clients introuvables)
            #   - apercu "avant -> apres" obligatoire avant la moindre ecriture
            #   - MODE_TEST du .env respecte a l'identique : le dashboard n'offre
            #     PAS un moyen de le contourner. Si MODE_TEST=true, le bouton
            #     "Appliquer" le dit clairement et n'ecrit rien -- exactement le
            #     comportement du script CLI, pour ne jamais avoir un
            #     comportement different entre les deux points d'entree.
            #
            # Reserve a DRC et ADMIN (DROITS["deroger"]) -- seuls roles
            # explicitement autorises a ecrire sur les categories de risque, voir
            # auth_config.py.
            st.markdown("---")
            titre_section("Dérogations sur les catégories de risque", "risque",
                          "Permet de forcer manuellement la catégorie de risque "
                          "d'un client, en dehors du calcul automatique par "
                          "retard.")

            peut_deroger = DROITS["deroger"]

            if not peut_deroger:
                st.info(
                    "Réservé à la DRC et aux administrateurs. Connecté en tant "
                    f"que **{utilisateur['nom']}** "
                    f"({auth_config.libelle_roles(utilisateur['roles'])}).")
            else:
                # Bandeau MODE TEST retire le 09/11/2026 (demande metier) : le
                # message au clic sur « Appliquer » reste, lui, en place.
                mode_test = get_mode_test()

                fichier_derog = st.file_uploader(
                    "Fichier de dérogations (.xlsx)", type=["xlsx"],
                    key="depot_derogations",
                    help="Deux colonnes attendues : Third_Party_ID, CR_Derogation "
                         "(catégorie cible, 0 à 5).")

                if fichier_derog is not None:
                    try:
                        brut = pd.read_excel(fichier_derog)
                    except Exception as erreur:
                        st.error(f"Fichier illisible : {erreur}")
                        brut = None

                    if brut is not None:
                        try:
                            erreurs_derog, apercu_derog = controler_derogations(brut)
                        except Exception as erreur:
                            erreurs_derog, apercu_derog = None, None
                            st.error(
                                f"Impossible de vérifier le fichier — la base "
                                f"est-elle joignable ? Détail : {erreur}")

                        if erreurs_derog:
                            st.error("**Fichier rejeté :**")
                            for e in erreurs_derog:
                                st.markdown(f"- {e}")
                        elif apercu_derog is not None:
                            st.success(f"{len(apercu_derog)} ligne(s) contrôlée(s), "
                                      f"aucune erreur.")

                            sans_effet = apercu_derog[
                                apercu_derog["CR_Actuel"] == apercu_derog["CR_Derogation"]]
                            if len(sans_effet) > 0:
                                st.caption(
                                    f"{len(sans_effet)} ligne(s) sans effet "
                                    f"(catégorie déjà à cette valeur) — ne seront "
                                    f"ni appliquées ni journalisées.")

                            st.markdown("**Aperçu avant → après :**")
                            afficher_table(
                                apercu_derog[["Third_Party_ID", "CR_Actuel", "CR_Derogation"]]
                                .rename(columns={"CR_Actuel": "Catégorie actuelle",
                                                "CR_Derogation": "Catégorie demandée"}))

                            confirmer_derog = st.checkbox(
                                "J'ai vérifié le contenu ci-dessus et je confirme "
                                "le dépôt", key="confirmer_derogations")

                            if st.button("Appliquer les dérogations", type="primary",
                                         disabled=not confirmer_derog,
                                         key="bouton_appliquer_derogations"):
                                if mode_test:
                                    st.warning(
                                        "MODE TEST actif : aucune écriture effectuée. "
                                        "Repassez ici une fois MODE_TEST=false réglé "
                                        "dans le .env si vous voulez appliquer "
                                        "réellement ces dérogations.")
                                else:
                                    # L'identite LDAP reelle est transmise
                                    # explicitement : sans ca, le journal
                                    # attribuerait l'ecriture au compte technique
                                    # qui fait tourner Streamlit, pas a la
                                    # personne DRC connectee (voir la docstring
                                    # de _journaliser dans cr_logic.py).
                                    nb, erreur_ecriture = appliquer_derogations(
                                        apercu_derog, utilisateur=utilisateur["login"])
                                    if erreur_ecriture:
                                        st.error(
                                            f"ERREUR — aucune modification appliquée "
                                            f"(annulée automatiquement). "
                                            f"Détail : {erreur_ecriture}")
                                    else:
                                        st.success(f"{nb} dérogation(s) appliquée(s).")
                                        # AJOUTE (09/11/2026) : les derogations modifient
                                        # la base, PAS le classeur Excel ni le dashboard,
                                        # deja produits. Sans ce rappel, un classeur sans
                                        # les derogations pouvait partir aux managers.
                                        st.warning(
                                            "**Le classeur Excel et le dashboard ne sont "
                                            "pas encore à jour.** Ils doivent être "
                                            "régénérés pour intégrer ces dérogations.")
                                        if ONGLET_ADMIN:
                                            st.caption(
                                                "Équipe reporting : depuis la racine de "
                                                "l'installation, "
                                                "`venv\\Scripts\\python.exe backend\\run\\"
                                                "generer_instantane_quotidien.py "
                                                "<dernier jour du mois, AAAA-MM-JJ>`")
                                        st.cache_data.clear()


# ==============================================================================
# ONGLET 12 — ADMINISTRATION  (ajoute le 18/10/2026)
# ==============================================================================
# Tout le contenu est dans ecran_admin.py ; on lui passe les outils
# d'affichage du dashboard pour qu'il ait exactement le meme aspect.
if ONGLET_ADMIN:
    with onglets[len(NOMS_ONGLETS)]:
        if _onglet_ouvert(len(NOMS_ONGLETS)):
            from types import SimpleNamespace
            ecran_admin.afficher(UTILISATEUR, DROITS, SimpleNamespace(
                titre_section=titre_section, carte_kpi=carte_kpi,
                ligne_kpi=ligne_kpi, afficher_table=afficher_table,
                BLEU=BLEU, ROUGE=ROUGE, JAUNE=JAUNE, TEAL=TEAL, VERT=VERT,
                ARDOISE=ARDOISE,
                duree_session_minutes=DUREE_SESSION_MINUTES,
                fichier_sessions=_FICHIER_SESSIONS,
                jeton_courant=st.session_state.get("_jeton_session"),
            ))