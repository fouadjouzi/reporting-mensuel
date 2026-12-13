# Reporting mensuel : la fin de mois en une commande

Tableau de bord de la direction et chaîne de clôture mensuelle automatisée pour une société de leasing. Le classeur mensuel que recevaient les managers était monté à la main. Il est maintenant produit, vérifié et envoyé par un script, et les mêmes chiffres sont consultables chaque jour dans un tableau de bord.

> Code publié avec l'accord de l'employeur, en version anonymisée : les noms de la société, des serveurs, des bases et des personnes ont été remplacés. La démonstration tourne sur des données fictives.

## Aperçu

Captures de la démonstration (données fictives).

**Vue d'ensemble** : indicateurs du mois arrêté comparés à l'année précédente, production mensuelle et taux de transformation.

![Vue d'ensemble](docs/captures/vue_ensemble.png)

**CMP Ressources** : taux de placement, coût des ressources et spread, mois par mois.

![CMP Ressources](docs/captures/cmp_ressources.png)

**Budget & Écarts** : réalisation du budget par famille de produits et écart par agence.

![Budget et écarts](docs/captures/budget.png)

**LLD** : flotte, clients et composition du parc en location longue durée.

![LLD](docs/captures/lld.png)

## Le point de départ

Chaque début de mois, il fallait :
- restaurer les bases figées au dernier jour du mois ;
- mettre à jour les cotations de risque ;
- ajouter les approbations et les mises en force du mois ;
- puis construire un classeur Excel de 19 feuilles.

Tout se faisait à la main, étape par étape. Le travail prenait jusqu'à 3 jours. Entre deux clôtures, la direction n'avait aucun chiffre à jour.

## Mon rôle

J'ai mené le projet de bout en bout : conception, développement, mise en production et suivi. L'équipe infrastructure m'a aidé pour la partie serveurs et accès.

## Ce que fait le projet

**La clôture mensuelle** (`fin_de_mois_auto.py`, `backend/run/fin_de_mois.py`)
- Un script enchaîne toutes les étapes : contrôles, restauration des bases, cotations de risque, approbations, mises en force, photo du dernier jour, classeur de 19 feuilles recalculé, puis envoi aux managers.
- Chaque étape réussie est notée. Si le traitement s'arrête, on le relance et il reprend là où il s'était arrêté.
- Le mode simulation n'écrit rien en base. Il compare le classeur produit au classeur officiel du mois. Le mode réel n'est accepté que sur le serveur de production et demande une confirmation.
- Si une étape échoue, la chaîne s'arrête et un e-mail d'alerte part avec la raison.

**Le suivi au quotidien** (`backend/run/generer_instantane_quotidien.py`, `frontend/app_mois.py`)
- Chaque jour, un script lit les bases de production en lecture seule et enregistre une photo des indicateurs du mois en cours.
- Le tableau de bord compte 11 onglets : approbations, mises en force, encours, recouvrement, qualité d'acceptation, budget et écarts, entre autres. Il compare chaque mois au mois précédent et à la même période de l'année d'avant.
- Les directions déposent elles-mêmes leurs fichiers (LLD, ressources) depuis l'application. Chaque dépôt est contrôlé et historisé.
- La connexion se fait avec le compte Windows. Chaque rôle voit seulement ses onglets, et les accès sont journalisés.

## Résultat

- La fin de mois prenait jusqu'à 3 jours. Elle prend maintenant moins d'une journée. Le script complet, de la restauration à l'envoi, tourne en quelques minutes.
- Le classeur arrive aux managers par e-mail dès que la clôture est passée.
- La direction n'attend plus la fin du mois : les chiffres du mois en cours sont à jour chaque jour.

## Lancer la démonstration

Python 3.11 ou plus.

```
pip install -r requirements.txt
```

Windows : double-clic sur `lancer_demo.bat`. Il crée les données fictives au premier lancement, puis ouvre le tableau de bord sans écran de connexion.

Autre système :

```
python generer_donnees_demo.py
cd frontend
LEASECO_AUTH=0 streamlit run app_mois.py
```

`generer_donnees_demo.py` écrit une photo par fin de mois de l'année en cours, au format exact du contrat de données (`frontend/contrat.py`), ainsi que l'historique LLD et ressources. Les chiffres sont inventés mais cohérents : le global est la somme des agences, la masse contentieuse de fin de mois devient celle du début du mois suivant, etc. Chaque table est validée par le contrat avant d'être écrite.

La clôture mensuelle et les scripts d'écriture ont besoin des vraies bases SQL Server : ils ne tournent pas en démonstration.

## Organisation du code

| Dossier / fichier | Rôle |
| --- | --- |
| `fin_de_mois_auto.py` | lanceur de la clôture : menu simulation / réel, récapitulatif, confirmation |
| `backend/run/fin_de_mois.py` | les étapes de la clôture, la reprise après erreur et les alertes |
| `backend/logic/` | calculs métier : cotations de risque, approbations, mises en force, encours, recouvrement, contentieux |
| `backend/run/` | scripts planifiés et outils d'exploitation (instantané quotidien, import des MEF, cotations, dérogations) |
| `frontend/contrat.py` | contrat de données : les 11 tables, leurs colonnes et leurs contrôles |
| `frontend/data_source.py` | lecture des photos et des archives mensuelles |
| `frontend/magasin.py` | dépôts des fichiers métier et leur historique |
| `frontend/app_mois.py` | le tableau de bord Streamlit |
| `frontend/auth_ldap.py`, `acces.py` | connexion Windows, rôles et droits par onglet |
| `generer_donnees_demo.py` | données fictives pour la démonstration |

## Outils

Python, pandas, SQL Server (T-SQL, restaurations), Streamlit, Plotly, openpyxl, pywin32 (recalcul Excel), Active Directory (LDAP), SMTP via Microsoft 365, Planificateur de tâches Windows.

## Ce que j'en retiens

Une automatisation qui écrit en base doit d'abord savoir ne rien faire. J'ai passé plus de temps sur le mode simulation, la reprise après erreur et les garde-fous que sur les calculs eux-mêmes. C'est ce qui a permis de passer en réel sans crainte.
