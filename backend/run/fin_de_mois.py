"""
fin_de_mois.py
--------------
Orchestrateur du reporting mensuel LeaseCo. Lance par le Planificateur de
taches du serveur d'application le 1er de chaque mois a 00:30, il enchaine :

    0. Controles     bases et archives necessaires presentes ?
    1. Restauration  GESTION{MM}{AAAA} + ENTREPOT{MM}{AAAA} (sauvegardes auto du dernier jour)
    2. CR            GESTION arretee  <- ENTREPOT arretee (clientx)
    3. Approbation   insertion du mois dans la ENTREPOT vivante
    4. MEF           import incremental dans la ENTREPOT vivante
    5. Photo         instantane du dernier jour (dashboard)
    6. Archive       classeur 19 feuilles + recalcul Excel + Budget
    7. Mail          classeur envoye via le relais Microsoft 365 (parametres MAIL_* du .env)
                     + mail d'alerte a MAIL_ALERTE si une etape echoue

DEUX MODES
    python -m backend.run.fin_de_mois           -> SIMULATION (defaut)
        aucune ecriture en base ; photo et archive ecrites dans les
        dossiers *_TEST ; aucun etat memorise.
    python -m backend.run.fin_de_mois --reel    -> PRODUCTION
        ecritures reelles. C'est la SEULE facon d'ecrire : le .env garde
        MODE_TEST=true, cet orchestrateur ne le lit pas.

REPRISE APRES ECHEC (mode --reel)
    Chaque etape reussie est notee dans data/logs/fin_de_mois/AAAA-MM.json.
    Relancer la meme commande reprend a la premiere etape non faite.
    --rejouer ignore ce fichier et refait tout (les etapes base sont de
    toute facon sans effet si deja faites : CR, Approbation et MEF ne
    traitent que ce qui manque).

ARRET A LA PREMIERE ERREUR : une etape en echec arrete la chaine, le code
de sortie vaut 1 (visible dans le Planificateur) et le journal dit pourquoi.

MODE TEST (SUFFIXE_BASES defini, ex. t) -- pour tester EN REEL sans risque
    - toutes les bases sont suffixees : GESTION092026t, ENTREPOT092026t, N-1 GESTION082026t ;
    - BASE_ENTREPOT doit etre une base de test (ex. ENTREPOT092026t), sinon refus ;
    - le journal des CR est ecrit DANS la base de test (jamais dans Gestion vivante) ;
    - photo et classeur vont dans les dossiers _TEST, meme avec --reel ;
    - une etape "comparaison" compare le classeur produit au classeur officiel
      du meme mois (data/archives_mensuelles), hors LLD et CMP ;
    - le mail part a MAIL_ALERTE seulement, sujet [TEST t].

ARRET VOLONTAIRE : --jusqua=mef (ou cr, approbation, restauration...) arrete
la chaine apres cette etape. Sert a preparer une base N-1 de test.

Lancement, depuis la racine du projet :
    python -m backend.run.fin_de_mois [--reel] [--rejouer] [--jusqua=ETAPE]
"""

from __future__ import annotations

import datetime
import json
import os
import sys
import traceback
from pathlib import Path

from backend.config import RACINE, get_bases, get_suffixe_bases

REEL = "--reel" in sys.argv
REJOUER = "--rejouer" in sys.argv
JUSQUA = next((a.split("=", 1)[1] for a in sys.argv if a.startswith("--jusqua=")), None)
SUFFIXE = get_suffixe_bases()
TEST = bool(SUFFIXE)

# AJOUTE (22/10/2026, integration v2) : verrou d'installation. Cet
# orchestrateur ne lit pas MODE_TEST ; --reel est la seule facon d'ecrire.
# Pour qu'une copie de TEST du projet (v2 de test, poste de developpement)
# ne puisse jamais restaurer des bases, modifier le CR, inserer des
# Approbations / MEF ni envoyer le classeur aux managers par erreur, le mode
# REEL n'est accepte QUE si le .env de l'installation le permet
# explicitement : FIN_DE_MOIS_REEL_AUTORISE=oui (a mettre UNIQUEMENT dans le
# .env de la production). La simulation, elle, reste toujours possible.
REEL_AUTORISE = os.getenv("FIN_DE_MOIS_REEL_AUTORISE", "").strip().lower() == "oui"
if REEL and not REEL_AUTORISE:
    raise SystemExit(
        "Mode REEL refuse : cette installation ne l'autorise pas "
        "(FIN_DE_MOIS_REEL_AUTORISE=oui absent du .env). Rien n'a ete fait. "
        "Lancer sans --reel pour une simulation.")

# Mode test : le journal des CR va dans la base de test, pas dans Gestion vivante.
if TEST:
    os.environ["BASE_JOURNAL"] = get_bases()["gestion"]

DOSSIER_ARCHIVES_PROD = RACINE / "data" / "archives_mensuelles"
DOSSIER_ARCHIVES_TEST = RACINE / "data" / "archives_mensuelles_TEST"
DOSSIER_PHOTOS_PROD = RACINE / "data" / "instantanes_quotidiens"
DOSSIER_PHOTOS_TEST = RACINE / "data" / "instantanes_quotidiens_TEST"
DOSSIER_SUIVI = RACINE / "data" / "logs" / "fin_de_mois"

# Les dossiers de sortie sont lus par archive_mensuelle et
# generer_instantane_quotidien AU MOMENT DE LEUR IMPORT (constantes de
# module) : il faut donc les fixer AVANT de les importer.
PRODUCTION = REEL and not TEST
DOSSIER_ARCHIVES = DOSSIER_ARCHIVES_PROD if PRODUCTION else DOSSIER_ARCHIVES_TEST
DOSSIER_PHOTOS = DOSSIER_PHOTOS_PROD if PRODUCTION else DOSSIER_PHOTOS_TEST
os.environ["LEASECO_ARCHIVES"] = str(DOSSIER_ARCHIVES)
os.environ["LEASECO_INSTANTANES"] = str(DOSSIER_PHOTOS)

# Memes chemins que generer_instantane_quotidien.py : contrat, source_sql,
# magasin vivent dans frontend/, archive_mensuelle dans backend/run/.
for _chemin in (RACINE / "frontend", RACINE, RACINE / "backend" / "run"):
    if str(_chemin) not in sys.path:
        sys.path.insert(0, str(_chemin))

from backend.connexion_sqlserver import get_connection
from backend.logic.restauration_logic import dernier_jour, mois_a_traiter, restaurer_bases
from backend.logic import cr_logic, approbation_logic, mef_logic


# ==============================================================================
# JOURNAL ET SUIVI
# ==============================================================================

ANNEE, MOIS = mois_a_traiter()
PERIODE = f"{ANNEE}-{MOIS:02d}"
DOSSIER_SUIVI.mkdir(parents=True, exist_ok=True)
_TAG = f"{PERIODE}{SUFFIXE}"
FICHIER_LOG = DOSSIER_SUIVI / f"{_TAG}{'' if REEL else '_simulation'}.log"
FICHIER_ETAT = DOSSIER_SUIVI / f"{_TAG}.json"
FICHIER_VERROU = DOSSIER_SUIVI / f"{_TAG}.lock"
RESUME_COMPARAISON = ""
NOTE_DEPOTS = ""   # phrase ajoutee au mail si LLD / CMP pas encore deposes


def _note_depots_metier(resultat: dict) -> str:
    """
    AJOUTE (22/10/2026). Le 1er du mois, la LLD et le CMP (depots des
    metiers) ne sont en general pas encore deposes : leurs feuilles sont
    vides dans le classeur envoye. On le dit dans le mail plutot que de
    laisser croire a un oubli. Lit les messages deja produits par
    generer_archive_mensuelle -- aucun nouveau calcul.
    """
    manquants = []
    if any(str(a).startswith("INFO : LLD de") for a in resultat.get("alertes", [])) \
            or "LLD : aucune donnée" in resultat.get("message", ""):
        manquants.append("LLD")
    message = resultat.get("message", "")
    if "non encore déposé" in message or "aucune donnée CMP" in message:
        manquants.append("CMP Ressources")
    if not manquants:
        return ""
    feuilles = " et ".join(manquants)
    if len(manquants) > 1:
        return (f"Les feuilles {feuilles} seront complétées dès réception des "
                f"données des métiers concernés.")
    return (f"La feuille {feuilles} sera complétée dès réception des données "
            f"du métier concerné.")


def journal(message: str = "") -> None:
    """Console + fichier, ecrit immediatement (un plantage ne perd rien)."""
    ligne = f"{datetime.datetime.now():%Y-%m-%d %H:%M:%S}  {message}"
    print(ligne)
    with open(FICHIER_LOG, "a", encoding="utf-8") as f:
        f.write(ligne + "\n")


def lire_etat() -> dict:
    if not REEL or REJOUER or not FICHIER_ETAT.exists():
        return {}
    return json.loads(FICHIER_ETAT.read_text(encoding="utf-8"))


def noter_etape(etat: dict, etape: str, detail: str) -> None:
    if not REEL:
        return
    etat[etape] = {"fait_le": f"{datetime.datetime.now():%Y-%m-%d %H:%M:%S}",
                   "detail": detail}
    FICHIER_ETAT.write_text(json.dumps(etat, indent=2, ensure_ascii=False),
                            encoding="utf-8")


class EchecEtape(Exception):
    """Leve par une etape pour arreter la chaine avec un message clair."""


def base_existe(nom: str) -> bool:
    conn = get_connection()
    try:
        cur = conn.cursor()
        cur.execute("SELECT COUNT(*) FROM sys.databases WHERE name = %s", (nom,))
        return cur.fetchone()[0] > 0
    finally:
        conn.close()


# ==============================================================================
# ETAPES -- chacune renvoie un court compte rendu, ou leve EchecEtape
# ==============================================================================

def etape_controles() -> str:
    bases = get_bases()
    journal(f"  gestion={bases['gestion']}  entrepot_cr={bases['entrepot_cr']}  "
            f"entrepot={bases['entrepot']}  gestion_n1={bases['gestion_n1']}")

    journal(f"  journal CR -> {bases['journal']}  |  classeurs -> {DOSSIER_ARCHIVES}")

    # Garde-fou : un test (suffixe) ne doit jamais ecrire dans une base reelle.
    if TEST and not bases["entrepot"].endswith(SUFFIXE):
        raise EchecEtape(f"Mode test (suffixe '{SUFFIXE}') mais BASE_ENTREPOT={bases['entrepot']} : "
                         f"un test ecrirait dans une vraie ENTREPOT. Fixer BASE_ENTREPOT sur une "
                         f"base de test (ex. ENTREPOT{MOIS:02d}{ANNEE}{SUFFIXE}).")

    # AJOUTE (22/10/2026) : les bases arretees doivent etre CELLES du mois
    # traite. Protege contre un nom ecrit en dur dans le .env et oublie
    # (ex. BASE_GESTION=GESTION092026 encore en place le 1er decembre) : le
    # classeur de novembre serait sinon construit sur l'arrete de septembre,
    # sans aucune erreur visible. Avec AUTO, le controle passe toujours.
    attendu = f"{MOIS:02d}{ANNEE}{SUFFIXE}".lower()
    for cle in ("gestion", "entrepot_cr"):
        if not bases[cle].lower().endswith(attendu):
            raise EchecEtape(
                f"La base {cle}={bases[cle]} ne correspond pas au mois traite "
                f"({MOIS:02d}/{ANNEE}) : nom attendu se terminant par "
                f"'{attendu}'. Mettre AUTO dans le .env (BASE_GESTION, "
                f"BASE_ENTREPOT_CR) ou le bon nom.")

    # La ENTREPOT d'ecriture peut etre une des bases que l'etape restauration va creer.
    if bases["entrepot"] not in (bases["gestion"], bases["entrepot_cr"]) and not base_existe(bases["entrepot"]):
        raise EchecEtape(f"Base {bases['entrepot']} introuvable.")

    if not any(n in ETAPES_PREVUES for n in ("photo", "archive")):
        return f"bases OK (arret prevu apres '{JUSQUA}' : N-1 et archives non verifies)"

    if not base_existe(bases["gestion_n1"]):
        raise EchecEtape(f"Base N-1 {bases['gestion_n1']} introuvable : la masse a "
                         f"recouvrer en debut de mois serait vide. Ne jamais "
                         f"supprimer l'arrete du mois precedent.")

    import archive_mensuelle
    a_m, m_m = (ANNEE - 1, 12) if MOIS == 1 else (ANNEE, MOIS - 1)
    besoins = [(a_m, m_m, "M-1"), (ANNEE - 1, MOIS, "N-1")]
    for a, m, role in besoins:
        if archive_mensuelle.chemin_archive_mois(a, m, str(DOSSIER_ARCHIVES)) is None:
            source = archive_mensuelle.chemin_archive_mois(a, m, str(DOSSIER_ARCHIVES_PROD))
            if DOSSIER_ARCHIVES != DOSSIER_ARCHIVES_PROD and source is not None:
                # Simulation / test : on copie l'archive officielle dans le dossier TEST.
                import shutil
                DOSSIER_ARCHIVES.mkdir(parents=True, exist_ok=True)
                shutil.copy2(source, DOSSIER_ARCHIVES / source.name)
                journal(f"  archive {role} copiee dans le dossier TEST : {source.name}")
            else:
                raise EchecEtape(f"Archive {role} ({m:02d}/{a}) introuvable dans "
                                 f"{DOSSIER_ARCHIVES}.")
    return "bases et archives presentes"


def etape_restauration() -> str:
    bases = get_bases()
    cibles = [bases["gestion"], bases["entrepot_cr"]]
    presentes = [b for b in cibles if base_existe(b)]
    if len(presentes) == 2:
        return f"deja restaurees : {', '.join(cibles)}"
    if len(presentes) == 1:
        raise EchecEtape(f"Etat incoherent : seule {presentes[0]} existe. "
                         f"Verifier a la main avant de relancer.")

    compte_rendu, erreur = restaurer_bases(ANNEE, MOIS, mode_test=not REEL)
    if erreur:
        raise EchecEtape(erreur)
    for b, s in compte_rendu["sauvegardes"].items():
        journal(f"  sauvegarde {b} : {s}")
    if not REEL:
        for cible, _ in compte_rendu["commandes"]:
            journal(f"  [simulation] RESTORE -> {cible}")
        return "simulation : commandes preparees, rien execute"
    return f"restaurees : {', '.join(cibles)}"


def _bases_du_mois_presentes() -> bool:
    bases = get_bases()
    return base_existe(bases["gestion"]) and base_existe(bases["entrepot_cr"])


def etape_cr() -> str:
    if not REEL and not _bases_du_mois_presentes():
        return "simulation : bases du mois pas encore restaurees, apercu impossible"
    impacts = cr_logic.get_impacts_a_appliquer()
    journal(f"  clients dont la categorie va changer : {len(impacts)}")
    if not REEL:
        return f"simulation : {len(impacts)} client(s) seraient mis a jour"
    nb, erreur = cr_logic.appliquer_cr()
    if erreur:
        raise EchecEtape(f"CR annule (rollback) : {erreur}")
    return f"{nb} client(s) mis a jour"


def _entrepot_absente_en_simulation() -> str | None:
    entrepot = get_bases()["entrepot"]
    if not REEL and not base_existe(entrepot):
        return f"simulation : {entrepot} pas encore restauree, apercu impossible"
    return None


def etape_approbation() -> str:
    if (saut := _entrepot_absente_en_simulation()):
        return saut
    deja = approbation_logic.compter_approbations_existantes(MOIS, ANNEE)
    apercu = approbation_logic.get_apercu_approbations_a_ajouter(MOIS, ANNEE)
    journal(f"  deja presentes : {deja} | a ajouter : {len(apercu)}")
    if not REEL:
        return f"simulation : {len(apercu)} approbation(s) seraient ajoutees"
    nb, erreur = approbation_logic.appliquer_ajout_approbations(MOIS, ANNEE)
    if erreur:
        raise EchecEtape(f"Approbations annulees (rollback) : {erreur}")
    return f"{nb} approbation(s) ajoutee(s)"


def etape_mef() -> str:
    if (saut := _entrepot_absente_en_simulation()):
        return saut
    fin = dernier_jour(ANNEE, MOIS)
    journal(f"  point de reprise (derniere Maj_Date) : {mef_logic.get_max_date_mef()}"
            f" | borne de fin : {fin:%d/%m/%Y}")
    apercu = mef_logic.get_apercu_mef_a_ajouter(fin_mois=fin)
    journal(f"  lignes a importer : {len(apercu)}")
    if not REEL:
        return f"simulation : {len(apercu)} MEF seraient importees"
    compteurs, erreur = mef_logic.appliquer_import_mef(fin_mois=fin)
    if erreur:
        raise EchecEtape(f"Import MEF annule (rollback) : {erreur}")
    return "import termine : " + ", ".join(f"{k}={v}" for k, v in compteurs.items())


def etape_photo() -> str:
    import generer_instantane_quotidien as gen
    jour = dernier_jour(ANNEE, MOIS)
    compte_rendu = gen.generer(jour)
    echecs = {t: i.get("erreur") for t, i in compte_rendu["tables"].items() if not i["succes"]}
    for t, e in echecs.items():
        journal(f"  table {t} en echec : {e}")
    if all(not i["succes"] for i in compte_rendu["tables"].values()):
        raise EchecEtape("Aucune table de la photo n'a pu etre generee.")
    return f"{gen.chemin_instantane(jour)} ({len(echecs)} table(s) en echec)"


def etape_archive() -> str:
    import archive_mensuelle
    import generer_instantane_quotidien as gen
    import shutil
    # Le code d'archive ECRASE le classeur du mois s'il existe deja (fait a la
    # main, ou complete avec LLD/CMP). En REEL, on en garde d'abord une copie
    # dans un SOUS-dossier : a cote, elle serait prise pour l'archive du mois
    # par chemin_archive_mois(), qui cherche par mois + annee dans le nom.
    existant = archive_mensuelle.chemin_archive_mois(ANNEE, MOIS, str(DOSSIER_ARCHIVES))
    if PRODUCTION and existant is not None:
        dossier_sauv = DOSSIER_ARCHIVES / "_sauvegardes"
        dossier_sauv.mkdir(parents=True, exist_ok=True)
        copie = dossier_sauv / f"{existant.stem}_{datetime.datetime.now():%Y%m%d_%H%M%S}{existant.suffix}"
        shutil.copy2(existant, copie)
        journal(f"  classeur existant sauvegarde avant ecrasement : {copie}")
    resultat = archive_mensuelle.generer_archive_mensuelle(
        ANNEE, MOIS, dossier_archives=str(DOSSIER_ARCHIVES))
    if not resultat["succes"]:
        raise EchecEtape(resultat["message"])
    for alerte in resultat.get("alertes", []):
        journal(f"  alerte : {alerte}")
    # AJOUTE (22/10/2026) : une table rejetee (ex. agence inconnue dans
    # _Branch_Parameters) donne un classeur INCOMPLET. Il ne doit jamais
    # partir aux managers : arret + mail d'alerte. Le classeur reste sur
    # disque pour diagnostic ; la version precedente est dans _sauvegardes.
    if resultat.get("tables_en_echec"):
        detail = " | ".join(f"{t} : {e}" for t, e in resultat["tables_en_echec"].items())
        raise EchecEtape(f"Classeur incomplet, NON envoye. Table(s) en echec : {detail}")
    global NOTE_DEPOTS
    NOTE_DEPOTS = _note_depots_metier(resultat)
    recalcul = resultat.get("recalcul") or {}
    if not recalcul.get("succes"):
        raise EchecEtape(f"Recalcul Excel en echec : {recalcul.get('message')}")
    # Meme ordre que generer_instantane_quotidien : le Budget de la photo
    # est rafraichi APRES la regeneration de l'archive.
    gen.rafraichir_budget(dernier_jour(ANNEE, MOIS))
    return f"{resultat['chemin']} ({len(resultat.get('alertes', []))} alerte(s))"


# ==============================================================================
# MAIL -- relais Microsoft 365 (Direct Send, port 25, STARTTLS, sans mot de passe)
# ==============================================================================
# Parametres lus dans le .env (aucun mot de passe : le relais accepte le serveur d'application
# par son adresse) :
#   MAIL_SMTP           entreprise.mail.protection.outlook.com
#   MAIL_PORT           25
#   MAIL_EXPEDITEUR     reportingmensuel@entreprise.dz
#   MAIL_DESTINATAIRES  adresses separees par des virgules (reporting en REEL)
#   MAIL_ALERTE         adresse qui recoit les echecs ET les envois de simulation
# Si MAIL_SMTP est absent, l'etape est sautee sans erreur.

MOIS_FR = ["Janvier", "Février", "Mars", "Avril", "Mai", "Juin", "Juillet",
           "Août", "Septembre", "Octobre", "Novembre", "Décembre"]


def _parametres_mail() -> dict | None:
    serveur = os.getenv("MAIL_SMTP", "").strip()
    if not serveur:
        return None
    liste = lambda v: [a.strip() for a in os.getenv(v, "").split(",") if a.strip()]
    return {"serveur": serveur, "port": int(os.getenv("MAIL_PORT", "25")),
            "expediteur": os.getenv("MAIL_EXPEDITEUR", "").strip(),
            "destinataires": liste("MAIL_DESTINATAIRES"),
            "alerte": liste("MAIL_ALERTE")}


def envoyer_mail(destinataires: list, sujet: str, corps: str,
                 piece_jointe: Path | None = None) -> None:
    import smtplib
    from email.message import EmailMessage
    p = _parametres_mail()
    m = EmailMessage()
    m["From"] = p["expediteur"]
    m["To"] = ", ".join(destinataires)
    m["Subject"] = sujet
    m.set_content(corps)
    if piece_jointe is not None:
        m.add_attachment(piece_jointe.read_bytes(), maintype="application",
                         subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                         filename=piece_jointe.name)
    with smtplib.SMTP(p["serveur"], p["port"], timeout=60) as s:
        s.ehlo(); s.starttls(); s.ehlo()
        s.send_message(m)


def etape_mail() -> str:
    p = _parametres_mail()
    if p is None:
        return "NON CONFIGURE : MAIL_SMTP absent du .env"
    if not p["expediteur"]:
        raise EchecEtape("MAIL_EXPEDITEUR absent du .env.")

    import archive_mensuelle
    classeur = archive_mensuelle.chemin_archive_mois(ANNEE, MOIS, str(DOSSIER_ARCHIVES))
    if classeur is None:
        raise EchecEtape(f"Classeur {MOIS:02d}/{ANNEE} introuvable dans {DOSSIER_ARCHIVES}.")

    # Simulation et test : uniquement a l'adresse d'alerte, sujet marque.
    destinataires = p["destinataires"] if PRODUCTION else p["alerte"]
    if not destinataires:
        raise EchecEtape("Aucun destinataire (MAIL_DESTINATAIRES / MAIL_ALERTE dans le .env).")
    prefixe = (f"[TEST {SUFFIXE}] " if TEST else "") + ("" if REEL else "[SIMULATION] ")
    libelle = f"{MOIS_FR[MOIS - 1]} {ANNEE}"
    corps = (f"Bonjour,\n\nVeuillez trouver ci-joint le reporting mensuel LeaseCo arrêté au "
             f"{dernier_jour(ANNEE, MOIS):%d/%m/%Y}.\n\n"
             + (f"{NOTE_DEPOTS}\n\n" if NOTE_DEPOTS else "")
             + "Cordialement,\nReporting LeaseCo (envoi automatique)\n")
    if RESUME_COMPARAISON:
        corps += "\n---\nComparaison avec le classeur officiel :\n" + RESUME_COMPARAISON + "\n"
    envoyer_mail(destinataires, f"{prefixe}Reporting mensuel LeaseCo - {libelle}", corps, classeur)
    return f"{classeur.name} envoye a {', '.join(destinataires)}"


def alerter_echec(etape: str, message: str) -> None:
    """Previent MAIL_ALERTE qu'une etape a echoue. Ne bloque jamais la chaine."""
    p = _parametres_mail()
    if p is None or not p["alerte"] or not p["expediteur"]:
        return
    try:
        lignes = FICHIER_LOG.read_text(encoding="utf-8").splitlines()[-40:]
        envoyer_mail(p["alerte"],
                     f"ECHEC fin de mois LeaseCo {PERIODE}{SUFFIXE} ({'REEL' if REEL else 'SIMULATION'}) - etape {etape}",
                     f"L'etape '{etape}' a echoue :\n{message}\n\nFin du journal "
                     f"({FICHIER_LOG}) :\n\n" + "\n".join(lignes))
        journal(f"  alerte envoyee a {', '.join(p['alerte'])}")
    except Exception as e:
        journal(f"  (alerte mail impossible : {e})")


def etape_comparaison() -> str:
    """
    Simulation / test uniquement : compare le classeur produit au classeur
    OFFICIEL du meme mois (data/archives_mensuelles), case par case, valeurs
    calculees, tolerance 0,01. LLD et CMP (depots metier) sont ignores.
    N'affiche que des adresses de cellules, jamais de montants.
    """
    global RESUME_COMPARAISON
    import archive_mensuelle
    import openpyxl
    produit = archive_mensuelle.chemin_archive_mois(ANNEE, MOIS, str(DOSSIER_ARCHIVES))
    officiel = archive_mensuelle.chemin_archive_mois(ANNEE, MOIS, str(DOSSIER_ARCHIVES_PROD))
    if officiel is None:
        RESUME_COMPARAISON = "pas de classeur officiel pour ce mois : comparaison impossible"
        return RESUME_COMPARAISON
    wa = openpyxl.load_workbook(officiel, data_only=True)
    wb = openpyxl.load_workbook(produit, data_only=True)
    # CHANGE (27/10/2026) : on ouvre aussi les deux classeurs AVEC leurs
    # formules. Une formule dont le resultat n'est pas enregistre (fichier
    # re-enregistre par Python) se lit comme une
    # case vide : ce n'est pas un ecart, juste une case non comparable. Excel
    # la recalcule a l'ouverture. Constate le 27/10 : 4 588 faux ecarts.
    wa_f = openpyxl.load_workbook(officiel)
    wb_f = openpyxl.load_workbook(produit)

    def _formule_sans_resultat(feuille_formules, feuille_valeurs, r, c):
        f = feuille_formules.cell(r, c).value
        return (isinstance(f, str) and f.startswith("=")
                and feuille_valeurs.cell(r, c).value in (None, ""))

    lignes, total, ignorees = [], 0, []
    non_comparables = 0
    absentes = sorted(set(wa.sheetnames) - set(wb.sheetnames))
    for nom in wa.sheetnames:
        if nom not in wb.sheetnames:
            continue
        if "LLD" in nom.upper() or "CMP" in nom.upper():
            ignorees.append(nom)
            continue
        sa, sb = wa[nom], wb[nom]
        sa_f, sb_f = wa_f[nom], wb_f[nom]
        ecarts = []
        for r in range(1, max(sa.max_row, sb.max_row) + 1):
            for c in range(1, max(sa.max_column, sb.max_column) + 1):
                va, vb = sa.cell(r, c).value, sb.cell(r, c).value
                if va in (None, "") and vb in (None, ""):
                    continue
                if (_formule_sans_resultat(sa_f, sa, r, c)
                        or _formule_sans_resultat(sb_f, sb, r, c)):
                    non_comparables += 1
                    continue
                if isinstance(va, (int, float)) and isinstance(vb, (int, float)):
                    if abs(va - vb) <= max(0.01, abs(va) * 1e-9):
                        continue
                elif va == vb:
                    continue
                ecarts.append(sa.cell(r, c).coordinate)
        total += len(ecarts)
        if ecarts:
            lignes.append(f"  {nom:<28} {len(ecarts):>5} ecart(s) : {', '.join(ecarts[:10])}")
    for l in lignes:
        journal(l)
    RESUME_COMPARAISON = "\n".join(
        [f"officiel : {officiel.name}",
         f"feuilles ignorees (depots metier) : {', '.join(ignorees) or 'aucune'}",
         f"feuilles absentes du classeur produit : {', '.join(absentes) or 'aucune'}"]
        + lignes + [f"TOTAL : {total} ecart(s)",
                    f"non comparables : {non_comparables} formule(s) sans resultat enregistre "
                    f"(dans l'officiel ou le produit) -- pas des ecarts, Excel les recalcule "
                    f"a l'ouverture"])
    journal(f"  non comparables (formules sans resultat enregistre) : {non_comparables}")
    return (f"{total} ecart(s) hors LLD/CMP, {non_comparables} formule(s) non comparable(s)"
            + (f", feuilles absentes : {absentes}" if absentes else ""))


ETAPES = [
    ("controles", etape_controles),
    ("restauration", etape_restauration),
    ("cr", etape_cr),
    ("approbation", etape_approbation),
    ("mef", etape_mef),
    ("photo", etape_photo),
    ("archive", etape_archive),
    ("comparaison", etape_comparaison),
    ("mail", etape_mail),
]
# La comparaison n'a de sens qu'hors production (classeur ecrit dans _TEST).
if PRODUCTION:
    ETAPES = [e for e in ETAPES if e[0] != "comparaison"]
# --jusqua=ETAPE : on s'arrete apres cette etape.
if JUSQUA:
    _noms = [n for n, _ in ETAPES]
    if JUSQUA not in _noms:
        raise SystemExit(f"--jusqua={JUSQUA} inconnu. Etapes : {', '.join(_noms)}")
    ETAPES = ETAPES[: _noms.index(JUSQUA) + 1]
ETAPES_PREVUES = [n for n, _ in ETAPES]


# ==============================================================================
# CHAINE
# ==============================================================================

def main() -> int:
    # Verrou : empeche deux lancements simultanes du meme mois (double clic,
    # tache relancee pendant qu'elle tourne encore).
    try:
        fd = os.open(FICHIER_VERROU, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
        os.write(fd, f"pid={os.getpid()} {datetime.datetime.now():%Y-%m-%d %H:%M:%S}".encode())
        os.close(fd)
    except FileExistsError:
        journal(f"ARRET : un traitement de {PERIODE} semble deja en cours "
                f"(verrou {FICHIER_VERROU}). S'il a plante, supprimer ce fichier.")
        return 1

    try:
        journal("=" * 70)
        journal(f"FIN DE MOIS {PERIODE} -- mode {'REEL' if REEL else 'SIMULATION'}"
                f"{f' -- TEST (suffixe {SUFFIXE})' if TEST else ''}"
                f"{f' -- arret apres {JUSQUA}' if JUSQUA else ''}")
        journal(f"archives -> {DOSSIER_ARCHIVES}")
        etat = lire_etat()

        for nom, fonction in ETAPES:
            if nom in etat and nom != "controles":
                journal(f"[deja fait] {nom} : {etat[nom]['detail']}")
                continue
            journal(f"[{nom}] debut")
            try:
                detail = fonction()
            except EchecEtape as e:
                journal(f"[{nom}] ECHEC : {e}")
                journal("Chaine arretee. Corriger puis relancer : les etapes faites seront sautees.")
                alerter_echec(nom, str(e))
                return 1
            except Exception as e:
                journal(f"[{nom}] ERREUR INATTENDUE :")
                for ligne in traceback.format_exc().splitlines():
                    journal(f"    {ligne}")
                journal("Chaine arretee. Corriger puis relancer : les etapes faites seront sautees.")
                alerter_echec(nom, repr(e))
                return 1
            journal(f"[{nom}] OK : {detail}")
            noter_etape(etat, nom, detail)

        journal(f"FIN DE MOIS {PERIODE} TERMINEE")
        return 0
    finally:
        FICHIER_VERROU.unlink(missing_ok=True)


if __name__ == "__main__":
    sys.exit(main())