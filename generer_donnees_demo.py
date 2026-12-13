"""
generer_donnees_demo.py
-----------------------
Crée un jeu de données FICTIF pour faire tourner le tableau de bord sans base
de données : un instantané par fin de mois de l'année en cours (et un pour
aujourd'hui), plus l'historique CMP et LLD normalement déposé par le métier.

Les chiffres sont inventés mais restent cohérents entre eux : le global est la
somme des agences, les mises en force suivent les approbations avec un léger
décalage, la masse contentieuse de fin de mois devient celle du début du mois
suivant, etc. La graine est fixe : deux lancements donnent les mêmes chiffres.

    python generer_donnees_demo.py              # année en cours
    python generer_donnees_demo.py --annee 2026

Le script écrit dans data/instantanes_quotidiens/ et frontend/donnees_metier/.
Il refuse d'écrire si ces dossiers contiennent déjà des fichiers qui ne viennent
pas de lui (fichier témoin .demo absent), pour ne jamais écraser de vraies données.
"""
from __future__ import annotations

import argparse
import calendar
import datetime as dt
import sys
import zlib
from pathlib import Path

import numpy as np
import pandas as pd

RACINE = Path(__file__).resolve().parent
sys.path.insert(0, str(RACINE / "frontend"))
import contrat  # noqa: E402

DOSSIER_INSTANTANES = RACINE / "data" / "instantanes_quotidiens"
DOSSIER_HISTORIQUE = RACINE / "frontend" / "donnees_metier" / "historique"
TEMOIN = ".demo"

GLOBAL = contrat.PERIMETRES[0]
AGENCES = contrat.AGENCES
PRODUITS = contrat.PRODUITS[:3]

# Poids relatif de chaque agence (taille du portefeuille) et de chaque produit
POIDS_AGENCE = dict(zip(AGENCES, [3.2, 1.4, 1.8, 1.0, 1.3, 0.9, 0.8, 0.7, 0.6, 0.7, 1.1, 1.5, 0.5, 1.2]))
POIDS_PRODUIT = {"Leasing Auto": 0.55, "Leasing Mobilier": 0.38, "Leasing Immobilier": 0.07}
# Activité plus faible en été et en début d'année, pic en fin d'année
SAISON = [0.78, 0.86, 1.02, 0.98, 1.04, 1.08, 0.92, 0.70, 1.00, 1.06, 1.10, 1.30]


def alea(*cle) -> np.random.Generator:
    """Générateur déterministe par clé : un même mois garde les mêmes chiffres d'un instantané à l'autre."""
    graine = zlib.crc32(repr(("demo-reporting",) + cle).encode())
    return np.random.default_rng(graine)


def mois_fr(m: int) -> str:
    return contrat.MOIS_FR[m - 1]


# ---------------------------------------------------------------- séries par agence
def approbations(agence: str, produit: str, annee: int, m: int) -> float:
    r = alea("appro", agence, produit, annee, m)
    croissance = 1.0 + 0.09 * (annee - 2025)
    base = 240_000 * POIDS_AGENCE[agence] * POIDS_PRODUIT[produit] * croissance
    return round(base * SAISON[m - 1] * r.normal(1, 0.18), 2)


def mises_en_force(agence: str, produit: str, annee: int, m: int) -> float:
    r = alea("mef", agence, produit, annee, m)
    precedent = approbations(agence, produit, annee, m - 1) if m > 1 else approbations(agence, produit, annee - 1, 12)
    return round((0.55 * approbations(agence, produit, annee, m) + 0.25 * precedent) * r.normal(1, 0.08), 2)


def taux_mef(agence: str, produit: str, annee: int, m: int) -> float:
    r = alea("taux", agence, produit, annee, m)
    base = {"Leasing Auto": 11.0, "Leasing Mobilier": 11.1, "Leasing Immobilier": 10.9}[produit]
    return round(base - 0.25 * (annee - 2025) + r.normal(0, 0.12), 2)


def encours(agence: str, annee: int, m: int) -> float:
    r = alea("encours", agence, annee, m)
    depart = 2_100_000 * POIDS_AGENCE[agence] * (1 + 0.08 * (annee - 2025))
    return round(depart * (1 + 0.007 * m) * r.normal(1, 0.01), 2)


# ---------------------------------------------------------------- tables du contrat
def table_commercial(annee: int, m_max: int) -> pd.DataFrame:
    lignes = []
    for m in range(1, m_max + 1):
        for bloc, f in (("Approbations", approbations), ("Mises en force", mises_en_force), ("Taux MEF", taux_mef)):
            par_agence = {}
            for a in AGENCES:
                vals = {p: (f(a, p, annee, m), f(a, p, annee - 1, m)) for p in PRODUITS}
                if bloc == "Taux MEF":
                    poids = {p: mises_en_force(a, p, annee, m) for p in PRODUITS}
                    tot = sum(poids.values())
                    glob = (round(sum(vals[p][0] * poids[p] for p in PRODUITS) / tot, 2),
                            round(sum(vals[p][1] * poids[p] for p in PRODUITS) / tot, 2))
                else:
                    glob = (round(sum(v[0] for v in vals.values()), 2), round(sum(v[1] for v in vals.values()), 2))
                vals["Global"] = glob
                par_agence[a] = vals
            # périmètre global : somme des agences (moyenne simple pour les taux)
            g = {}
            for p in contrat.PRODUITS:
                n = [par_agence[a][p][0] for a in AGENCES]
                n1 = [par_agence[a][p][1] for a in AGENCES]
                g[p] = ((round(float(np.mean(n)), 2), round(float(np.mean(n1)), 2)) if bloc == "Taux MEF"
                        else (round(sum(n), 2), round(sum(n1), 2)))
            par_agence[GLOBAL] = g
            for a, vals in par_agence.items():
                for p, (n, n1) in vals.items():
                    lignes.append({"agence": a, "mois_num": m, "mois": mois_fr(m), "bloc": bloc,
                                   "produit": p, "valeur_n": n, "valeur_n1": n1})
    return pd.DataFrame(lignes)


def table_budget(commercial: pd.DataFrame, annee: int) -> pd.DataFrame:
    lignes = []
    montants = commercial[commercial["bloc"] != "Taux MEF"]
    for (a, bloc, p), g in montants.groupby(["agence", "bloc", "produit"], sort=False):
        r = alea("budget", a, bloc, p, annee)
        annee_complete_n1 = g["valeur_n1"].sum() * 12 / max(len(g), 1)
        lignes.append({"agence": a, "bloc": bloc, "produit": p,
                       "budget_annuel": round(annee_complete_n1 * r.uniform(1.05, 1.20), 0),
                       "realise_cumul": round(g["valeur_n"].sum(), 2),
                       "realise_cumul_n1": round(g["valeur_n1"].sum(), 2)})
    return pd.DataFrame(lignes)


def _avec_global(df: pd.DataFrame, cles: list[str], moyennes: tuple[str, ...] = ()) -> pd.DataFrame:
    mesures = [c for c in df.columns if c not in cles + ["agence", "mois"]]
    g = df.groupby(cles, as_index=False).agg({**{c: "sum" for c in mesures}, **{c: "mean" for c in moyennes},
                                             **({"mois": "first"} if "mois" in df.columns else {})})
    for c in moyennes:
        g[c] = g[c].round(2)
    g.insert(0, "agence", GLOBAL)
    return pd.concat([g, df], ignore_index=True)


def table_stock(annee: int, m_max: int) -> pd.DataFrame:
    lignes = []
    for a in AGENCES:
        for m in range(1, m_max + 1):
            r = alea("stock", a, annee, m)
            glob_n = 420_000 * POIDS_AGENCE[a] * SAISON[m - 1] * r.normal(1, 0.10)
            engages = glob_n * r.uniform(0.38, 0.48)
            r1 = alea("stock", a, annee - 1, m)
            lignes.append({"agence": a, "mois_num": m, "mois": mois_fr(m), "engages_n": round(engages, 2),
                           "non_engages_n": round(glob_n - engages, 2), "global_n": round(glob_n, 2),
                           "global_n1": round(400_000 * POIDS_AGENCE[a] * SAISON[m - 1] * r1.normal(1, 0.10), 2)})
    return _avec_global(pd.DataFrame(lignes), ["mois_num"])


def table_encours(annee: int, m_max: int) -> pd.DataFrame:
    lignes = []
    for a in AGENCES:
        for m in range(1, m_max + 1):
            r = alea("taux_enc", a, annee, m)
            lignes.append({"agence": a, "mois_num": m, "mois": mois_fr(m),
                           "encours_n": encours(a, annee, m), "encours_n1": encours(a, annee - 1, m),
                           "taux_n": round(11.45 + r.normal(0, 0.12), 2), "taux_n1": round(11.80 + r.normal(0, 0.12), 2)})
    return _avec_global(pd.DataFrame(lignes), ["mois_num"], moyennes=("taux_n", "taux_n1"))


def table_portefeuille(annee: int, m: int) -> pd.DataFrame:
    parts = [0.70, 0.12, 0.05, 0.03, 0.04, 0.045, 0.015]
    lignes = []
    for a in AGENCES:
        r = alea("portef", a, annee, m)
        nb_total = int(140 * POIDS_AGENCE[a] * r.normal(1, 0.05))
        enc_total = encours(a, annee, m)
        for ordre, (cat, part) in enumerate(zip(contrat.CATEGORIES_RISQUE, parts)):
            sain = ordre <= 1
            k = part * r.normal(1, 0.15)
            enc = round(enc_total * k, 2) if cat != "Write off" else 0.0
            imp = round(enc_total * k * (0.002 + 0.25 * ordre / 6), 2)
            lignes.append({"agence": a, "categorie": cat, "ordre": ordre, "sain": sain,
                           "nb_clients": max(int(nb_total * k), 0), "impayes": imp, "encours": enc,
                           "risque_total": round(imp + enc, 2)})
    df = pd.DataFrame(lignes)
    g = df.groupby(["categorie", "ordre", "sain"], as_index=False, sort=False)[
        ["nb_clients", "impayes", "encours", "risque_total"]].sum()
    g.insert(0, "agence", GLOBAL)
    return pd.concat([g, df], ignore_index=True)


def table_recouvrement(annee: int, m_max: int) -> pd.DataFrame:
    lignes = []
    for a in AGENCES:
        cf = ce = 0.0
        for m in range(1, m_max + 1):
            r = alea("recouv", a, annee, m)
            fact = encours(a, annee, m) * 0.062 * r.normal(1, 0.04)
            enc = fact * r.uniform(0.88, 1.04)
            cf, ce = cf + fact, ce + enc
            lignes.append({"agence": a, "mois_num": m, "mois": mois_fr(m), "facturation": round(fact, 2),
                           "encaissements": round(enc, 2), "cumul_facturation": round(cf, 2),
                           "cumul_encaissements": round(ce, 2)})
    return _avec_global(pd.DataFrame(lignes), ["mois_num"])


def table_contentieux(annee: int, m_max: int) -> pd.DataFrame:
    lignes = []
    for a in AGENCES:
        masse = 150_000 * POIDS_AGENCE[a]
        for m in range(1, m_max + 1):
            r = alea("conten", a, annee, m)
            entrees = float(round(r.choice([0, 0, 0, 1]) * r.uniform(8_000, 60_000) * POIDS_AGENCE[a], 0))
            fact_add = round(masse * r.uniform(0.0005, 0.004), 2)
            encaiss = round(r.choice([0, 0, 1]) * masse * r.uniform(0.01, 0.05), 2)
            fin = round(masse + entrees + fact_add - encaiss, 2)
            lignes.append({"agence": a, "mois_num": m, "mois": mois_fr(m), "masse_debut": round(masse, 2),
                           "nouvelles_entrees": entrees, "facturation_add": fact_add, "masse_fin": fin,
                           "encaissements": encaiss})
            masse = fin
    df = pd.DataFrame(lignes)
    return _avec_global(df, ["mois_num"])


def table_qualite(annee: int, m_max: int) -> pd.DataFrame:
    lignes = []
    for a in contrat.PERIMETRES:
        for m in range(1, m_max + 1):
            for p in contrat.PRODUITS_QUALITE:
                r = alea("qualite", a, p, annee, m)
                lignes.append({"agence": a, "mois_num": m, "mois": mois_fr(m), "produit": p,
                               "t": round(abs(r.normal(0.004, 0.003)), 5), "t_1": round(abs(r.normal(0.006, 0.004)), 5)})
    return pd.DataFrame(lignes)


def tables_lld(annee: int, m_max: int) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    base = {"LLD": 640, "LCD": 210, "LOA": 330, "MOTO": 18}
    flotte, clients, fact = [], [], []
    for m in range(1, 13):
        for cat, b in base.items():
            r = alea("lld", cat, m)
            n = round(b * (1 + 0.012 * m) * r.normal(1, 0.03)) if m <= m_max else np.nan
            flotte.append({"mois_num": m, "mois": mois_fr(m), "categorie": cat, "valeur_n": n,
                           "valeur_n1": round(b * 0.88 * (1 + 0.010 * m) * r.normal(1, 0.03))})
        r = alea("lld_cli", m)
        clients.append({"mois_num": m, "mois": mois_fr(m), "valeur_n": (int(38 + m // 3 + r.integers(0, 2)) if m <= m_max else np.nan),
                        "valeur_n1": int(34 + m // 3 + r.integers(0, 2))})
        if m <= m_max:
            f = 165_000 * (1 + 0.01 * m) * r.normal(1, 0.05)
            fact.append({"mois_num": m, "mois": mois_fr(m), "facturation": round(f), "encaissements": round(f * r.uniform(0.85, 1.05))})
    return pd.DataFrame(flotte), pd.DataFrame(clients), pd.DataFrame(fact)


# ---------------------------------------------------------------- écriture
def instantane(annee: int, jour: dt.date) -> dict[str, pd.DataFrame]:
    m = jour.month
    commercial = table_commercial(annee, m)
    flotte, clients, fact = tables_lld(annee, m)
    tables = {
        "commercial": commercial, "budget": table_budget(commercial, annee), "stock": table_stock(annee, m),
        "encours": table_encours(annee, m), "portefeuille": table_portefeuille(annee, m),
        "recouvrement": table_recouvrement(annee, m), "contentieux": table_contentieux(annee, m),
        "qualite": table_qualite(annee, m), "lld_flotte": flotte, "lld_clients": clients, "lld_facturation": fact,
    }
    return {nom: contrat.valider(nom, df, strict=True) for nom, df in tables.items()}


def historique_cmp(fin: dt.date) -> pd.DataFrame:
    indicateurs = [
        ("Taux de placement", "A", "Taux moyen de placement du mois", "taux", 0.112),
        ("Taux de placement", "B", "Taux moyen de placement depuis le début de l'année", "taux", 0.111),
        ("Taux de placement", "C", "Taux moyen de placement de l'ensemble du portefeuille", "taux", 0.109),
        ("Coût des ressources longues", "D", "Coût des ressources (longues) levées au cours du mois", "taux", 0.062),
        ("Coût des ressources longues", "E", "Coût des ressources (longues) levées depuis le début de l'année", "taux", 0.060),
        ("Coût des ressources longues", "F", "Coût des ressources de l'ensemble de la société", "taux", 0.057),
        ("Coût des ressources courtes", "G", "Coût des ressources (courtes) levées au cours du mois", "taux", 0.048),
        ("Coût des ressources courtes", "H", "Coût des ressources (courtes) levées depuis le début de l'année", "taux", 0.047),
        ("Coût des ressources courtes", "I", "Coût des ressources (courtes) en portefeuille", "taux", 0.046),
        ("Marges", "J", "B-E : Spread marginal sur ressource longue", "taux", 0.051),
        ("Marges", "K", "C-F : Spread moyen sur ressource longue", "taux", 0.052),
        ("Risque de taux", "L", "Encours des ressources à taux variable", "montant", 6_500_000),
        ("Risque de taux", "M", "Risque total du portefeuille", "montant", 24_000_000),
        ("Risque de taux", "N", "Risque de taux : ( L/M )", "ratio", None),
        ("Risque de transformation", "O", "Emplois à plus d'un an", "montant", 17_500_000),
        ("Risque de transformation", "P", "Ressources à plus d'un an", "montant", 15_800_000),
        ("Risque de transformation", "Q", "Risque de transformation : ( (O-P)/O )", "ratio", None),
    ]
    colonnes = pd.date_range(end=pd.Timestamp(fin), periods=14, freq="ME")
    lignes = []
    depot = pd.Timestamp(fin) + pd.Timedelta(days=6, hours=10)
    for i, d in enumerate(colonnes):
        valeurs = {}
        for famille, code, libelle, typ, base in indicateurs:
            r = alea("cmp", code, d.year, d.month)
            if typ == "taux":
                v = round(base + r.normal(0, 0.002), 4)
            elif typ == "montant":
                v = round(base * (1 + 0.006 * i) * r.normal(1, 0.02), 0)
            elif code == "N":
                v = round(valeurs["L"] / valeurs["M"], 4)
            else:
                v = round((valeurs["O"] - valeurs["P"]) / valeurs["O"], 4)
            valeurs[code] = v
            lignes.append({"date_depot": depot, "date_arrete": fin.isoformat(), "date_colonne": d.date().isoformat(),
                           "famille": famille, "code": code, "indicateur": libelle, "type": typ, "valeur": v})
    return pd.DataFrame(lignes)


def historique_lld(annee: int, fin: dt.date) -> pd.DataFrame:
    lignes = []
    depot = pd.Timestamp(fin) + pd.Timedelta(days=7, hours=9)
    for an in (annee - 1, annee):
        dernier = 12 if an < annee else fin.month
        flotte, clients, fact = tables_lld(annee, 12)
        for m in range(1, dernier + 1):
            col = "valeur_n" if an == annee else "valeur_n1"
            for _, l in flotte[flotte["mois_num"] == m].iterrows():
                lignes.append({"annee": an, "mois_num": m, "bloc": "flotte", "categorie": l["categorie"], "valeur": float(l[col])})
            lignes.append({"annee": an, "mois_num": m, "bloc": "clients", "categorie": "Clients",
                           "valeur": float(clients.loc[clients["mois_num"] == m, col].iloc[0])})
            if an == annee and m <= len(fact):
                f = fact.iloc[m - 1]
                lignes.append({"annee": an, "mois_num": m, "bloc": "facturation", "categorie": "Facturation", "valeur": float(f["facturation"])})
                lignes.append({"annee": an, "mois_num": m, "bloc": "facturation", "categorie": "Encaissements", "valeur": float(f["encaissements"])})
    df = pd.DataFrame(lignes)
    df.insert(0, "date_arrete", fin.isoformat())
    df.insert(0, "date_depot", depot)
    return df


def verifier_dossier(dossier: Path) -> None:
    if dossier.exists() and any(dossier.rglob("*")) and not (dossier / TEMOIN).exists():
        sys.exit(f"{dossier} contient déjà des fichiers qui ne viennent pas de ce script : rien n'a été écrit.")


def main() -> None:
    p = argparse.ArgumentParser(description=__doc__.split("\n")[1])
    p.add_argument("--annee", type=int, default=dt.date.today().year)
    annee = p.parse_args().annee
    aujourdhui = dt.date.today()

    for d in (DOSSIER_INSTANTANES, DOSSIER_HISTORIQUE):
        verifier_dossier(d)
        d.mkdir(parents=True, exist_ok=True)
        (d / TEMOIN).write_text("Données fictives générées par generer_donnees_demo.py\n", encoding="utf-8")

    dates = [dt.date(annee, m, calendar.monthrange(annee, m)[1]) for m in range(1, 13)]
    dates = [d for d in dates if d < aujourdhui] if annee == aujourdhui.year else dates
    if annee == aujourdhui.year and aujourdhui.day > 1:
        dates.append(aujourdhui)
    for jour in dates:
        chemin = DOSSIER_INSTANTANES / f"{jour.year:04d}" / f"{jour.month:02d}" / f"reporting_{jour.isoformat()}.xlsx"
        chemin.parent.mkdir(parents=True, exist_ok=True)
        with pd.ExcelWriter(chemin) as classeur:
            for nom, df in instantane(annee, jour).items():
                df.to_excel(classeur, sheet_name=nom, index=False)
        print("instantané", chemin.relative_to(RACINE))

    fin_closes = [d for d in dates if d.day == calendar.monthrange(d.year, d.month)[1]]
    arrete = fin_closes[-1] if fin_closes else dates[-1]
    historique_cmp(arrete).to_csv(DOSSIER_HISTORIQUE / "cmp_ressources.csv", index=False)
    historique_lld(annee, arrete).to_csv(DOSSIER_HISTORIQUE / "lld.csv", index=False)
    pd.DataFrame([
        {"domaine": "cmp", "date_depot": pd.Timestamp(arrete) + pd.Timedelta(days=6, hours=10), "date_arrete": arrete.isoformat(),
         "fichier": f"CMP_{arrete.isoformat()}.xlsx", "utilisateur": "controle.gestion", "lignes": 14 * 17},
        {"domaine": "lld", "date_depot": pd.Timestamp(arrete) + pd.Timedelta(days=7, hours=9), "date_arrete": arrete.isoformat(),
         "fichier": f"LLD_{arrete.isoformat()}.xlsx", "utilisateur": "controle.gestion", "lignes": 0},
    ]).to_csv(DOSSIER_HISTORIQUE / "journal.csv", index=False)
    print("historique CMP et LLD :", DOSSIER_HISTORIQUE.relative_to(RACINE))


if __name__ == "__main__":
    main()
