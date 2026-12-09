"""
envoyer_aux_managers.py
-----------------------
Envoie A LA MAIN un classeur de reporting aux managers, depuis la meme
adresse que l'envoi automatique (MAIL_EXPEDITEUR, relais Microsoft 365).

A utiliser APRES verification du classeur (et apres les derogations DRC,
les depots LLD / CMP...). Rien ne part sans avoir tape OUI.

Les managers sont dans une ligne a part du .env : MAIL_MANAGERS.
La tache planifiee ne lit jamais cette ligne : elle ne peut donc pas
leur ecrire par erreur.

Lancement, depuis la racine de la v2 :
    venv\\Scripts\\python.exe envoyer_aux_managers.py "chemin\\du\\classeur.xlsx"

Exemple avec le classeur fait dans la v1 :
    venv\\Scripts\\python.exe envoyer_aux_managers.py "C:\\...\\data\\archives_mensuelles\\Reporting_Mensuel_LEASECO_Octobre_2026.xlsx"
"""
import calendar
import datetime
import os
import smtplib
import sys
from email.message import EmailMessage
from pathlib import Path

# --- 1. Lire le .env de la v2 ------------------------------------------------
# Importer backend.config suffit : ce module charge le .env au demarrage.
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from backend.config import RACINE  # noqa: E402

MOIS_FR = ["Janvier", "Février", "Mars", "Avril", "Mai", "Juin", "Juillet",
           "Août", "Septembre", "Octobre", "Novembre", "Décembre"]
# Meme liste sans accents : les noms de fichiers n'en ont pas toujours.
MOIS_SANS_ACCENT = ["janvier", "fevrier", "mars", "avril", "mai", "juin", "juillet",
                    "aout", "septembre", "octobre", "novembre", "decembre"]


def liste_adresses(variable: str) -> list[str]:
    """Transforme 'a@entreprise.dz, b@entreprise.dz' en ['a@entreprise.dz', 'b@entreprise.dz']."""
    return [a.strip() for a in os.getenv(variable, "").split(",") if a.strip()]


def mois_du_fichier(nom: str) -> tuple[int, int] | None:
    """Retrouve (annee, mois) dans 'Reporting_Mensuel_LEASECO_Octobre_2026.xlsx'."""
    nom = nom.lower().replace("é", "e").replace("û", "u")
    for numero, mois in enumerate(MOIS_SANS_ACCENT, start=1):
        if mois in nom:
            for annee in range(2020, 2100):
                if str(annee) in nom:
                    return annee, numero
    return None


def arreter(message: str) -> None:
    print("\n" + message)
    input("\nAppuyer sur Entree pour fermer...")
    sys.exit(1)


# --- 2. Verifier le fichier -------------------------------------------------
if len(sys.argv) < 2:
    arreter("Indiquer le classeur a envoyer, entre guillemets (voir l'aide en haut du fichier).")

classeur = Path(sys.argv[1].strip('"'))
if not classeur.is_file():
    arreter(f"Fichier introuvable : {classeur}")
if "_TEST" in str(classeur).upper():
    arreter("Refus : ce classeur vient d'un dossier de TEST.")
periode = mois_du_fichier(classeur.name)
if periode is None:
    arreter("Impossible de reconnaitre le mois dans le nom du fichier.")
annee, mois = periode
taille_mo = classeur.stat().st_size / 1024 / 1024
if taille_mo > 20:
    arreter(f"Fichier trop gros pour un mail ({taille_mo:.1f} Mo).")

# --- 3. Lire les parametres mail --------------------------------------------
serveur = os.getenv("MAIL_SMTP", "").strip()
port = int(os.getenv("MAIL_PORT", "25"))
expediteur = os.getenv("MAIL_EXPEDITEUR", "").strip()
managers = liste_adresses("MAIL_MANAGERS")
copie = liste_adresses("MAIL_ALERTE")     # l'equipe reporting en copie
if not serveur or not expediteur:
    arreter("MAIL_SMTP ou MAIL_EXPEDITEUR absent du .env.")
if not managers:
    arreter("Aucun manager : ajouter la ligne MAIL_MANAGERS=... dans le .env.")

dernier_jour = datetime.date(annee, mois, calendar.monthrange(annee, mois)[1])
sujet = f"Reporting mensuel LeaseCo - {MOIS_FR[mois - 1]} {annee}"
modifie_le = datetime.datetime.fromtimestamp(classeur.stat().st_mtime)

# --- 4. Recapitulatif et confirmation ---------------------------------------
print("=" * 60)
print(f" Classeur     : {classeur.name}")
print(f" Dossier      : {classeur.parent}")
print(f" Modifie le   : {modifie_le:%d/%m/%Y %H:%M}   ({taille_mo:.1f} Mo)")
print(f" Sujet        : {sujet}")
print(f" De           : {expediteur}")
print(f" A            : {', '.join(managers)}")
print(f" Copie        : {', '.join(copie) or '(personne)'}")
print("=" * 60)
print("Pense a FERMER le classeur dans Excel avant l'envoi.")
if input("\nTaper OUI pour envoyer aux managers : ").strip() != "OUI":
    arreter("Annule : rien n'a ete envoye.")

# --- 5. Construire et envoyer le mail (meme methode que la tache) -----------
message = EmailMessage()
message["From"] = expediteur
message["To"] = ", ".join(managers)
if copie:
    message["Cc"] = ", ".join(copie)
message["Subject"] = sujet
message.set_content(
    "Bonjour,\n\n"
    f"Veuillez trouver ci-joint le reporting mensuel LeaseCo arrêté au {dernier_jour:%d/%m/%Y}.\n\n"
    "Cordialement,\nReporting LeaseCo\n")
message.add_attachment(
    classeur.read_bytes(), maintype="application",
    subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    filename=classeur.name)

try:
    with smtplib.SMTP(serveur, port, timeout=60) as connexion:
        connexion.ehlo()
        connexion.starttls()      # connexion chiffree, comme la tache
        connexion.ehlo()
        connexion.send_message(message)   # envoie a To + Cc
except Exception as erreur:
    arreter(f"ECHEC de l'envoi : {erreur}\nRien n'est parti.")

# --- 6. Garder une trace (sans aucun mot de passe) --------------------------
journal = RACINE / "data" / "logs" / "envois_managers.log"
journal.parent.mkdir(parents=True, exist_ok=True)
with open(journal, "a", encoding="utf-8") as f:
    f.write(f"{datetime.datetime.now():%Y-%m-%d %H:%M:%S}  {classeur}  ->  "
            f"{', '.join(managers)}  (copie : {', '.join(copie)})\n")

print(f"\nEnvoye a {len(managers)} manager(s). Trace : {journal}")
input("\nAppuyer sur Entree pour fermer...")
