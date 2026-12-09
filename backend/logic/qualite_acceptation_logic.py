"""
qualite_acceptation_logic.py
-----------------------------
Domaine "Qualite d'acceptation" -- traduction du fichier Access
"4- Taux-Qualite d'acceptation.mdb".

TOUTES LES FONCTIONS SONT EN LECTURE SEULE.

CE QUE MESURE CET ETAT :
le ratio Impayes / Facturation sur une fenetre glissante de 12 mois,
pour les contrats mis en force pendant cette meme fenetre. Autrement
dit : sur ce qu'on a accepte de financer cette annee, quelle proportion
reste impayee ? D'ou le nom -- c'est un indicateur de la QUALITE des
dossiers acceptes, pas de l'efficacite du recouvrement.

Un ratio bas est bon (peu d'impayes rapportes a la facturation).

LE RATIO EST RENVOYE EN POURCENTAGE, pas en fraction. Access renvoie
Imp/Fact, soit par exemple 0.0342. On multiplie par 100 pour obtenir
3.42, qui se lit directement comme "3,42 %". La multiplication est
faite en SQL (100.0 * ...) et non en Python : ainsi TOUS les
consommateurs -- console, Streamlit, export Excel -- recoivent la meme
unite, sans avoir a se souvenir de convertir. Le 100.0 avec un point
force un calcul en decimal ; ecrire 100 tout court risquerait une
division entiere qui renverrait 0.

Les colonnes Fact et Imp ne sont plus renvoyees : seul le ratio est
repris dans le template Excel. Pour obtenir le detail d'un
controle ponctuel, il suffit de les rajouter dans le SELECT concerne.

QUATRE ETATS :
  3-1  ratio global, tous produits et toutes agences confondus
  3-2  ratio par agence, tous produits
  3-3  ratio par agence ET par produit
  3-4  ratio par produit, toutes agences

CE QUE CE MODULE SUPPRIME DU MODE OPERATOIRE ACCESS :
  1. le rafraichissement ODBC vers la base du mois  -> gere par le .env
  2. la MODIFICATION A LA MAIN du filtre de date, deux fois (dans la
     requete "1- MEF" puis dans "2- Facturation")  -> les bornes sont
     maintenant calculees automatiquement a partir du mois demande.
     C'etait l'etape la plus risquee du mode operatoire : editer une
     date en dur dans une requete, chaque mois, sans trace ni controle.
  3. les TROIS lancements successifs de "3-3" en saisissant LA, puis
     LM, puis LI  -> les trois produits sortent en un seul appel.

Les tables temporaires Access MEF_M et MEF_M_Facturation (creees par les
"SELECT ... INTO" des requetes 1 et 2) n'existent plus : elles deviennent
des CTE, c'est-a-dire des requetes nommees valables le temps d'une seule
requete SQL. Rien n'est ecrit en base, rien n'est a nettoyer entre deux
executions -- contrairement a Access qui recree physiquement ces tables
a chaque lancement.
"""

import pandas as pd
import contrat

from backend.config import get_bases
from backend.connexion_sqlserver import get_connection


# ---------------------------------------------------------------------------
# CONSTANTES
# ---------------------------------------------------------------------------

# Seules les factures de type 1 entrent dans le calcul (loyers), a
# l'exclusion des factures annexes.
TYPE_FACTURE_LOYER = 1

# Au-dela du statut 3, une facture est un avoir : elle compte en negatif.
SEUIL_STATUT_POSITIF = 3

# Hassi-Messaoud : exclue du reporting par demande metier.
BRANCHE_EXCLUE = 4


# ---------------------------------------------------------------------------
# FONCTIONS INTERNES
# ---------------------------------------------------------------------------

def _vers_dataframe(cursor):
    """Voir l'explication detaillee dans stock_logic.py."""
    colonnes = [col[0] for col in cursor.description]
    return pd.DataFrame(cursor.fetchall(), columns=colonnes)


def _executer(requete):
    """Ouvre, execute en lecture, renvoie un DataFrame, ferme."""
    conn = get_connection()
    cursor = conn.cursor()
    try:
        cursor.execute(requete)
        return _vers_dataframe(cursor)
    finally:
        cursor.close()
        conn.close()


def bornes_fenetre_glissante(mois, annee):
    """
    Calcule les deux bornes de la fenetre glissante de 12 mois.

    REGLE : les 12 mois qui SE TERMINENT par le mois de reporting, ce
    mois inclus.
        Juin 2026     -> du 01/07/2025 au 01/07/2026 exclu
                         (juillet 2025 a juin 2026)
        Decembre 2026 -> du 01/01/2026 au 01/01/2027 exclu
                         (janvier 2026 a decembre 2026)

    Autrement dit, on part du 1er jour du mois SUIVANT, un an plus tot.
    Le mois de reporting fait donc partie de la fenetre -- ce qui est
    l'attendu metier : quand on publie le taux de juin, on veut que juin
    soit dedans.

    ATTENTION AU PASSAGE D'ANNEE : pour decembre (mois 12), le mois
    suivant est janvier de l'annee d'apres. Le calcul ci-dessous gere ce
    basculement explicitement, plutot que de faire "mois + 1" qui
    donnerait un mois 13 inexistant.

    POURQUOI UNE BORNE HAUTE EXCLUE plutot que "<= 30/06/2026" : ca evite
    d'avoir a calculer le dernier jour du mois (28, 29, 30 ou 31 selon
    les cas, et les annees bissextiles). "Strictement avant le 1er du
    mois suivant" donne toujours le bon resultat, sans exception. C'est
    la meme logique que _bornes_mois() dans approbation_logic.py, et
    c'est aussi ce qu'ecrit le filtre Access ("< #7/1/2026#").

    Le format 'AAAAMMJJ' est volontaire : c'est le seul format de date
    que SQL Server ne peut jamais mal interpreter. Avec '01/06/2026', il
    pourrait comprendre le 6 janvier au lieu du 1er juin selon la
    configuration du serveur -- erreur silencieuse et redoutable.

    Renvoie deux textes, par exemple ('20250701', '20260701').
    Le f"{mois:02d}" force deux chiffres : 7 devient "07".
    """
    # Mois suivant celui du reporting, avec bascule d'annee en decembre.
    if mois == 12:
        mois_borne = 1
        annee_fin = annee + 1
    else:
        mois_borne = mois + 1
        annee_fin = annee

    debut = f"{annee_fin - 1}{mois_borne:02d}01"
    fin = f"{annee_fin}{mois_borne:02d}01"
    return debut, fin


def normaliser_date(saisie):
    """
    Transforme une date saisie au clavier en format 'AAAAMMJJ', le seul
    que SQL Server ne peut jamais mal interpreter.

    Accepte les deux ecritures les plus naturelles :
        '01/06/2025'  -> '20250601'
        '20250601'    -> '20250601' (deja au bon format, renvoye tel quel)

    POURQUOI CE FORMAT EST OBLIGATOIRE : si on envoyait '01/06/2025' a
    SQL Server, il pourrait comprendre le 6 JANVIER au lieu du 1er JUIN,
    selon la configuration de langue du serveur. L'erreur serait
    SILENCIEUSE -- la requete tournerait sans planter, mais sur la
    mauvaise periode. Avec 'AAAAMMJJ', aucune ambiguite possible.

    .strip() enleve les espaces avant et apres ce que l'utilisateur a
    tape (on en met souvent sans s'en rendre compte).
    .split('/') decoupe le texte a chaque '/' et renvoie une LISTE :
    '01/06/2025' devient ['01', '06', '2025'].
    """
    saisie = saisie.strip()

    if "/" in saisie:
        jour, mois, annee = saisie.split("/")
        # .zfill(2) complete avec un zero devant si besoin : '6' -> '06'.
        # Ca evite d'obliger l'utilisateur a taper les zeros lui-meme.
        return f"{annee}{mois.zfill(2)}{jour.zfill(2)}"

    return saisie


def _cte_correspondance_produit():
    """
    Reconstruit la table Access locale "MEF_M_Produit_Leasing", qui fait
    la correspondance entre l'identifiant technique du produit
    (Leasing_Product_ID_N, tel qu'il figure dans MEF.Type_Leasing) et son
    code court (LA = Leasing Auto, LM = Leasing Mobilier,
    LI = Leasing Immobilier).

    ⚠️ CONTENU A CONFIRMER ⚠️
    Cette table est locale a Access et n'existe pas sur SQL Server. Le
    contenu ci-dessous est une HYPOTHESE construite a partir de la table
    Leasing_Product_Correspondance deja recreee pour le domaine MEF, qui
    porte la meme information sous d'autres noms de colonnes. Il faut
    ouvrir MEF_M_Produit_Leasing dans Access et verifier ligne a ligne.
    Tant que ce n'est pas fait, les resultats par produit ne peuvent pas
    etre consideres comme valides.

    C'est la seule chose a corriger dans ce fichier si la correspondance
    reelle differe -- tout le reste en decoule automatiquement.

    Comme pour Risque_Agrege dans portefeuille_logic.py, on utilise une
    "table de valeurs" (VALUES ... AS nom(colonnes)) : elle cree une
    petite table a la volee dans la requete, sans rien creer en base.
    """
    return """
        Produit_Leasing AS (
            SELECT * FROM (VALUES
                (1,  'LM'),
                (2,  'LA'),
                (3,  'LM'),
                (4,  'LI'),
                (5,  'LA'),
                (6,  'LM'),
                (7,  'LM'),
                (8,  'LI'),
                (9,  'LA'),
                (10, 'LM'),
                (11, 'LI'),
                (12, 'LM'),
                (13, 'LI')
            ) AS pl(Leasing_Product_ID_N, Type_Leasing)
        )
    """


def _cte_base(bases, debut, fin):
    """
    Construit les CTE communes aux quatre etats : la selection des MEF de
    la periode, puis leur facturation.

    Traduction des requetes Access "1- MEF" et "2- Facturation", qui
    creaient physiquement les tables MEF_M et MEF_M_Facturation.

    POINT IMPORTANT SUR LA JOINTURE : le INNER JOIN entre MEF_M et les
    factures signifie qu'un contrat mis en force MAIS JAMAIS FACTURE sur
    la periode disparait du calcul. Ce n'est pas un oubli de traduction,
    c'est le comportement d'Access -- et c'est coherent : un contrat sans
    facturation ne peut pas alimenter un ratio Impayes/Facturation
    (division par zero). A garder en tete : le denominateur ne couvre
    que les contrats effectivement factures.

    Le lien MEF -> factures passe par le numero de contrat :
        MEF.Code_Contrat = Files.Contract_Code, puis Files.File_ID
        = Client_Invoice.File_ID

    debut et fin sont deux textes au format 'AAAAMMJJ'. La borne de fin
    est EXCLUE (on ecrit "< fin", pas "<= fin"), exactement comme le
    filtre Access "< #6/1/2026#".
    """
    return f"""
        {_cte_correspondance_produit()},

        -- Equivalent de la table Access MEF_M : les MEF de la periode,
        -- une ligne par contrat, avec son code produit.
        MEF_Periode AS (
            SELECT
                m.Agence,
                m.Code_Contrat,
                pl.Type_Leasing,
                SUM(m.Montant_MEF) AS Mnt_MEF
            FROM {bases['entrepot']}.dbo.MEF m
            INNER JOIN Produit_Leasing pl
                ON pl.Leasing_Product_ID_N = m.Type_Leasing
            WHERE m.Date_MEF >= '{debut}'
              AND m.Date_MEF <  '{fin}'
            GROUP BY m.Agence, m.Code_Contrat, pl.Type_Leasing
        ),

        -- Equivalent de la table Access MEF_M_Facturation : pour chacun
        -- de ces contrats, la facturation et le restant du de la periode.
        MEF_Facturation AS (
            SELECT
                mp.Agence,
                mp.Code_Contrat,
                mp.Type_Leasing,
                SUM(CASE WHEN ci.Invoice_Status_ID > {SEUIL_STATUT_POSITIF}
                         THEN -1.0 * (ci.Invoice_Amount_OOT + ci.Invoice_VAT_Amount)
                         ELSE  (ci.Invoice_Amount_OOT + ci.Invoice_VAT_Amount)
                    END) AS Fact_TTC,
                SUM(ci.Remaining_Amount_IOT) AS Restant_du
            FROM MEF_Periode mp
            INNER JOIN {bases['gestion']}.dbo.Files f
                ON f.Contract_Code = mp.Code_Contrat
            INNER JOIN {bases['gestion']}.dbo.Client_Invoice ci
                ON ci.File_ID = f.File_ID
            WHERE ci.Accounting_Date >= '{debut}'
              AND ci.Accounting_Date <  '{fin}'
              AND ci.Invoice_Type_ID = {TYPE_FACTURE_LOYER}
            GROUP BY mp.Agence, mp.Code_Contrat, mp.Type_Leasing
        )
    """


# ---------------------------------------------------------------------------
# FONCTIONS PUBLIQUES
# ---------------------------------------------------------------------------

def calculer_ratio_global(debut, fin):
    """
    Ratio global, tous produits et toutes agences. LECTURE SEULE.
    Traduction de la requete Access "3-1 Presentation GLOBAL GLOBAL".

    C'est la valeur a coller dans la rubrique "Tous Produits / GLOBAL / T"
    de la feuille "Qualite d'acceptation".

    Le NULLIF(x, 0) evite la division par zero : il renvoie NULL quand la
    facturation vaut 0, et diviser par NULL donne NULL (case vide) plutot
    qu'une erreur qui ferait planter tout le script.
    """
    bases = get_bases()
    requete = f"""
        WITH {_cte_base(bases, debut, fin)}
        SELECT
            100.0 * SUM(Restant_du) / NULLIF(SUM(Fact_TTC), 0) AS [Ratio %]
        FROM MEF_Facturation
    """
    return _executer(requete)


def calculer_ratio_par_agence(debut, fin):
    """
    Ratio par agence, tous produits confondus. LECTURE SEULE.
    Traduction de la requete Access "3-2 Presentation GLOBAL AGENCE".

    A coller dans la rubrique "Tous Produits / Agences / T".

    Comme partout dans le projet, on part de la table des agences pour
    que TOUTES apparaissent, meme celles sans activite sur la periode.
    Hassi-Messaoud (Branch_ID 4) est exclue.

    Le COLLATE DATABASE_DEFAULT sur la jointure Branch_Code = Agence est
    indispensable : les deux colonnes sont du texte issu de bases
    differentes, et SQL Server refuse de les comparer si leurs
    collations different (erreur "Cannot resolve the collation
    conflict"). Piege deja rencontre sur le domaine MEF.
    """
    bases = get_bases()
    requete = f"""
        WITH {_cte_base(bases, debut, fin)}
        SELECT
            bp.Branch,
            100.0 * SUM(mf.Restant_du) / NULLIF(SUM(mf.Fact_TTC), 0) AS [Ratio %]
        FROM {bases['gestion']}.dbo._Branch_Parameters bp
        LEFT JOIN MEF_Facturation mf
            ON bp.Branch_Code COLLATE DATABASE_DEFAULT
             = mf.Agence      COLLATE DATABASE_DEFAULT
        WHERE bp.Branch_ID <> {BRANCHE_EXCLUE}
        GROUP BY bp.Branch, bp.Branch_ID
        ORDER BY bp.Branch_ID
    """
    return _executer(requete)


def calculer_ratio_par_agence_et_produit(debut, fin):
    """
    Ratio par agence ET par produit. LECTURE SEULE.
    Traduction de la requete Access "3-3 Presentation PRODUIT AGENCE".

    DIFFERENCE VOLONTAIRE AVEC ACCESS : la requete Access se termine par
        HAVING Type_Leasing2 = [Saisir Produit]
    -- il faut donc la lancer TROIS FOIS, en tapant "LA", puis "LM",
    puis "LI", et coller trois resultats separement. Ici, les trois
    produits sortent en un seul appel, dans un seul tableau.

    Le CROSS JOIN entre les agences et les produits garantit que chaque
    agence a bien ses trois lignes de produit, meme celles ou un produit
    n'a eu aucune activite. Sans lui, les tableaux seraient irreguliers
    d'une agence a l'autre et impossibles a coller proprement dans le
    template Excel.
    """
    bases = get_bases()
    requete = f"""
        WITH {_cte_base(bases, debut, fin)},

        -- Toutes les combinaisons agence x produit, meme les vides.
        Grille AS (
            SELECT bp.Branch_ID, bp.Branch, bp.Branch_Code, pl.Type_Leasing
            FROM {bases['gestion']}.dbo._Branch_Parameters bp
            CROSS JOIN (SELECT DISTINCT Type_Leasing FROM Produit_Leasing) pl
            WHERE bp.Branch_ID <> {BRANCHE_EXCLUE}
        )

        SELECT
            g.Branch,
            g.Type_Leasing AS Produit,
            100.0 * SUM(mf.Restant_du) / NULLIF(SUM(mf.Fact_TTC), 0) AS [Ratio %]
        FROM Grille g
        LEFT JOIN MEF_Facturation mf
            ON g.Branch_Code   COLLATE DATABASE_DEFAULT
             = mf.Agence       COLLATE DATABASE_DEFAULT
           AND g.Type_Leasing  = mf.Type_Leasing
        GROUP BY g.Branch, g.Type_Leasing, g.Branch_ID
        ORDER BY g.Branch_ID, g.Type_Leasing
    """
    return _executer(requete)


def calculer_ratio_par_produit(debut, fin):
    """
    Ratio par produit, toutes agences confondues. LECTURE SEULE.
    Traduction de la requete Access "3-4 Presentation GLOBAL PRODUIT".

    A coller dans la rubrique correspondante de chaque produit.
    """
    bases = get_bases()
    requete = f"""
        WITH {_cte_base(bases, debut, fin)}
        SELECT
            pl.Type_Leasing AS Produit,
            100.0 * SUM(mf.Restant_du) / NULLIF(SUM(mf.Fact_TTC), 0) AS [Ratio %]
        FROM (SELECT DISTINCT Type_Leasing FROM Produit_Leasing) pl
        LEFT JOIN MEF_Facturation mf
            ON mf.Type_Leasing = pl.Type_Leasing
        GROUP BY pl.Type_Leasing
        ORDER BY pl.Type_Leasing
    """
    return _executer(requete)

# ---------------------------------------------------------------------------
# FONCTIONS DE DIAGNOSTIC
# ---------------------------------------------------------------------------
# Ces trois fonctions ne produisent aucun etat du reporting. Elles servent
# uniquement a COMPARER etape par etape avec Access quand les chiffres
# divergent, sans avoir a reecrire du SQL a la main a chaque fois.
#
# La methode : on remonte la chaine du debut vers la fin, et on s'arrete
# a la premiere etape ou les deux outils ne disent plus la meme chose.
# C'est cette etape-la qui porte le probleme, pas les suivantes.
# ---------------------------------------------------------------------------

def diagnostic_mef_periode(debut, fin):
    """
    Etape 1 -- equivalent de la table Access MEF_M.
    A comparer avec : ouvrir MEF_M dans Access apres avoir execute
    la requete "1- MEF", et lire le nombre d'enregistrements.
    """
    bases = get_bases()
    requete = f"""
        WITH {_cte_base(bases, debut, fin)}
        SELECT
            COUNT(*)          AS nb_contrats,
            SUM(Mnt_MEF)      AS total_mef
        FROM MEF_Periode
    """
    return _executer(requete)


def diagnostic_facturation(debut, fin):
    """
    Etape 2 -- equivalent de la table Access MEF_M_Facturation.
    A comparer avec, dans Access :
        SELECT Count(*), Sum(Fact_TTC), Sum(Restant_du) FROM MEF_M_Facturation;
    """
    bases = get_bases()
    requete = f"""
        WITH {_cte_base(bases, debut, fin)}
        SELECT
            COUNT(*)          AS nb_contrats,
            SUM(Fact_TTC)     AS total_facture,
            SUM(Restant_du)   AS total_impaye
        FROM MEF_Facturation
    """
    return _executer(requete)


def diagnostic_contrats_perdus(debut, fin):
    """
    Etape intermediaire -- les contrats presents dans MEF_Periode mais
    ABSENTS de MEF_Facturation.

    Rappel : la jointure vers les factures est un INNER JOIN, donc un
    contrat mis en force mais jamais facture sur la periode disparait du
    calcul. C'est le comportement d'Access, reproduit fidelement -- mais
    si les deux outils ne perdent pas les MEMES contrats, c'est la que
    l'ecart se cree.

    Renvoie la liste des contrats concernes, pour pouvoir en verifier
    quelques-uns a la main dans les deux outils.
    """
    bases = get_bases()
    requete = f"""
        WITH {_cte_base(bases, debut, fin)}
        SELECT
            mp.Agence,
            mp.Code_Contrat,
            mp.Type_Leasing,
            mp.Mnt_MEF
        FROM MEF_Periode mp
        LEFT JOIN MEF_Facturation mf
            ON mf.Code_Contrat = mp.Code_Contrat
           AND mf.Agence COLLATE DATABASE_DEFAULT
             = mp.Agence COLLATE DATABASE_DEFAULT
        WHERE mf.Code_Contrat IS NULL
        ORDER BY mp.Agence, mp.Code_Contrat
    """
    return _executer(requete)


# Traduction des codes 'LA'/'LM'/'LI' (voir _cte_correspondance_produit)
# vers les libelles imposes par le contrat.
_CORRESPONDANCE_PRODUIT = {
    "LA": "Leasing Auto",
    "LM": "Leasing Mobilier",
    "LI": "Leasing Immobilier",
}


def table_qualite(cnx, annee: int, mois: int):
    """
    Assemble la table 'qualite' attendue par le dashboard : une ligne par
    agence, par mois et par produit (dont 'Tous Produits'), pour t et t_1.

    DEUX CONVERSIONS IMPORTANTES A NE PAS OUBLIER :

    1. UNITE. calculer_ratio_*() renvoie un pourcentage (colonne
       [Ratio %], ex. 0.34 pour 0,34 %) -- alors que le contrat exige une
       FRACTION (0.0034). D'ou la division par 100 ci-dessous. C'est
       l'inverse de la table 'commercial', ou les taux restent en
       pourcentage : deux conventions differentes, chacune documentee a
       son emplacement pour eviter la confusion.

    2. FENETRE GLISSANTE. bornes_fenetre_glissante(mois, annee) donne
       DEJA la fenetre de 12 mois se terminant au mois demande -- c'est
       la valeur T. La valeur T_1 (periode precedente) s'obtient en
       redemandant la fenetre pour le mois precedent celui demande
       (bascule d'annee geree par bornes_fenetre_glissante lui-meme).

    Cette fonction ne boucle PAS mois par mois comme table_recouvrement()
    ou table_contentieux() : la qualite d'acceptation est deja une mesure
    sur fenetre glissante de 12 mois, pas une serie de valeurs mensuelles
    independantes. On produit donc UNE seule paire (t, t_1) par agence et
    par produit, portee par le mois demande -- conforme a la facon dont
    le classeur Excel actuel presente cette feuille (voir extraire_
    qualite() dans data_source.py, qui lit exactement une valeur T et une
    valeur T_1 par mois et par entite).
    """
    import numpy as np
    import pandas as pd

    debut_t, fin_t = bornes_fenetre_glissante(mois, annee)
    mois_precedent = mois - 1 if mois > 1 else 12
    annee_precedente = annee if mois > 1 else annee - 1
    debut_t1, fin_t1 = bornes_fenetre_glissante(mois_precedent, annee_precedente)

    def _pour_produit(libelle_produit, fonction_globale, fonction_agence):
        g_t = fonction_globale(debut_t, fin_t)
        g_t1 = fonction_globale(debut_t1, fin_t1)
        a_t = fonction_agence(debut_t, fin_t)
        a_t1 = fonction_agence(debut_t1, fin_t1)

        a_t = a_t.rename(columns={"Ratio %": "t"})
        a_t1 = a_t1.rename(columns={"Ratio %": "t_1"})
        fusion = a_t.merge(a_t1[["Branch", "t_1"]], on="Branch", how="outer")
        fusion["agence"] = fusion["Branch"].map(contrat.normaliser_agence)
        fusion["produit"] = libelle_produit

        leaseco = pd.DataFrame({
            "agence": ["LeaseCo"], "produit": [libelle_produit],
            "t": [float(g_t["Ratio %"].iloc[0]) if not g_t.empty else np.nan],
            "t_1": [float(g_t1["Ratio %"].iloc[0]) if not g_t1.empty else np.nan],
        })
        return pd.concat([leaseco, fusion[["agence", "produit", "t", "t_1"]]],
                         ignore_index=True)

    # --- Tous produits confondus -----------------------------------------
    blocs = [_pour_produit("Tous Produits",
                           calculer_ratio_global, calculer_ratio_par_agence)]

    # --- Par produit ---------------------------------------------------------
    # calculer_ratio_par_agence_et_produit() donne les trois produits en un
    # seul appel ; on le decoupe par produit pour reutiliser la meme forme
    # de fusion T / T_1 / LeaseCo que ci-dessus.
    def _agence_produit(cible):
        def f(debut, fin):
            df = calculer_ratio_par_agence_et_produit(debut, fin)
            df = df[df["Produit"] == cible]
            return df[["Branch", "Ratio %"]]
        return f

    def _global_produit(cible):
        def f(debut, fin):
            df = calculer_ratio_par_produit(debut, fin)
            df = df[df["Produit"] == cible]
            return df[["Ratio %"]]
        return f

    for code, libelle in _CORRESPONDANCE_PRODUIT.items():
        blocs.append(_pour_produit(libelle, _global_produit(code),
                                   _agence_produit(code)))

    df = pd.concat(blocs, ignore_index=True)

    # Conversion pourcentage -> fraction (voir point 1 de la docstring).
    df["t"] = df["t"] / 100.0
    df["t_1"] = df["t_1"] / 100.0

    df["mois_num"] = mois
    df["mois"] = contrat.MOIS_FR[mois - 1]

    return contrat.valider("qualite", df)


