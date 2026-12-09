"""
diagnostic_ad.py — vérifie la connexion du Reporting LeaseCo à l'Active Directory.
Repris de LeaseCo Atlas. Aucun mot de passe demandé, rien n'est modifié.
Lancement, depuis la racine du projet (là où se trouve le .env) :

    python frontend\\diagnostic_ad.py

Le test d'ouverture de session utilise un compte et un mot de passe
volontairement FAUX (aucun compte réel ne peut être verrouillé).
"""

import os
import socket
import ssl
import sys

try:
    from pathlib import Path
    from dotenv import load_dotenv
    load_dotenv(Path(__file__).resolve().parent.parent / ".env")
except ImportError:
    pass

serveur_url = os.getenv("LDAP_SERVEUR", "").strip()
domaine = os.getenv("LDAP_DOMAINE", "").strip()
ca = os.getenv("LDAP_CERTIFICAT_CA", "").strip() or None
print("Réglages lus dans le .env")
print("  LDAP_SERVEUR       :", serveur_url or "(vide)")
print("  LDAP_DOMAINE       :", domaine or "(vide)")
print("  LDAP_BASE          :", os.getenv("LDAP_BASE", "") or "(vide)")
print("  LDAP_CERTIFICAT_CA :", ca or "(vide)")
print("  Python             :", sys.version.split()[0])
if not serveur_url or not domaine:
    sys.exit("\nÉCHEC : LDAP_SERVEUR ou LDAP_DOMAINE est vide dans le .env (ou le .env n'est pas dans ce dossier).")

hote = serveur_url.split("://", 1)[-1].split(":")[0].strip("/")
ldaps = serveur_url.lower().startswith("ldaps://")
port = 636 if ldaps else 389
print("  Mode               :", "LDAPS (certificat, port 636)" if ldaps else "NTLM (port 389)")

print(f"\n1. Nom du serveur ({hote})")
try:
    print("   OK ->", socket.gethostbyname(hote))
except OSError as exc:
    sys.exit(f"   ÉCHEC : nom introuvable ({exc}). Vérifiez l'orthographe de LDAP_SERVEUR.")

print(f"\n2. Port {port}")
try:
    socket.create_connection((hote, port), timeout=5).close()
    print("   OK")
except OSError as exc:
    sys.exit(f"   ÉCHEC : {exc}. Le port {port} est fermé depuis cette machine (pare-feu).")

if not ldaps:
    print("\n3. Calcul NTLM (MD4)")
    try:
        from ldap3.utils.ntlm import NtlmClient
        NtlmClient(user_name="test", domain="LeaseCo", password="test").ntowf_v2()
        print("   OK")
    except ImportError:
        sys.exit("   ÉCHEC : ldap3 n'est pas installé -> pip install ldap3")
    except ValueError:
        sys.exit("   ÉCHEC : il manque pycryptodome -> pip install pycryptodome")

if ldaps:
    print("\n3. Certificat du serveur (connexion chiffrée)")
contexte = ssl.create_default_context(cafile=ca)
try:
    if not ldaps:
        raise StopIteration
    with contexte.wrap_socket(socket.create_connection((hote, port), timeout=5), server_hostname=hote) as s:
        cert = s.getpeercert()
        print("   OK :", s.version(), "| certificat au nom de",
              [v for (k, v) in sum(cert.get("subject", ()), ()) if k == "commonName"],
              "| noms acceptés :", [v for (_, v) in cert.get("subjectAltName", ())])
except ssl.SSLCertVerificationError as exc:
    print(f"   ÉCHEC : {exc.verify_message} ({exc.reason})")
    if "hostname" in str(exc).lower() or "match" in str(exc).lower():
        print("   -> Le certificat n'est pas au nom", hote, ": utilisez dans LDAP_SERVEUR le nom inscrit sur le certificat.")
    else:
        print("   -> Python ne reconnaît pas l'autorité qui a signé le certificat de l'AD.")
        print("      Demandez à l'informatique le certificat de l'autorité racine (fichier .cer en Base-64),")
        print("      copiez-le par ex. dans frontend\\.streamlit\\ca_leaseco.pem et ajoutez au .env :")
        print("      LDAP_CERTIFICAT_CA=<chemin complet de ca_leaseco.pem>")
    sys.exit(1)
except (ssl.SSLError, OSError) as exc:
    sys.exit(f"   ÉCHEC : {exc}")
except StopIteration:
    pass

print("\n4. Bibliothèque ldap3 et dialogue avec l'annuaire")
try:
    from ldap3 import NONE, NTLM, SIMPLE, Connection, Server, Tls
except ImportError:
    sys.exit("   ÉCHEC : ldap3 n'est pas installé -> pip install ldap3")
try:
    netbios = os.getenv("LDAP_DOMAINE_NETBIOS", "").strip() or domaine.split(".")[0].upper()
    if ldaps:
        tls = Tls(validate=ssl.CERT_REQUIRED, ca_certs_file=ca)
        serveur = Server(serveur_url, use_ssl=True, tls=tls, get_info=NONE, connect_timeout=5)
        utilisateur, methode = f"diagnostic@{domaine}", SIMPLE
    else:
        serveur = Server(serveur_url, use_ssl=False, get_info=NONE, connect_timeout=5)
        utilisateur, methode = f"{netbios}\\diagnostic-leaseco-atlas", NTLM
    connexion = Connection(serveur, user=utilisateur, password="mot-de-passe-volontairement-faux",
                           authentication=methode, raise_exceptions=False, receive_timeout=10)
    connexion.bind()
    code = (connexion.result or {}).get("result")
    connexion.unbind()
except Exception as exc:  # noqa: BLE001 - on veut voir l'erreur exacte
    sys.exit(f"   ÉCHEC : {type(exc).__name__} : {exc}")
if code == 49:
    print("   OK : l'annuaire répond (il refuse normalement le faux mot de passe du test).")
    print("\nTOUT EST BON. Si l'application affiche encore « l'annuaire ne répond pas »,")
    print("vérifiez que le Reporting a bien été redémarré APRÈS la modification du .env.")
elif code == 8:
    print("   ÉCHEC : le contrôleur exige une connexion signée (« LDAP server signing requirements »).")
    print("   -> À voir avec l'informatique (LDAPS, ou assouplir cette exigence pour ce serveur).")
else:
    print("   Réponse inattendue :", connexion.result)
