# KapFay

Application interne de suivi du recouvrement des créances clients de KAP Expertise.
Elle lit les exports du logiciel de gestion (Guindy) et produit les courriers de relance, les rapports de
recouvrement (situation, flux, KPI), la présentation direction, le bilan annuel, les PV d'AGO / AGE et le suivi
des dossiers sensibles (moratoires, promesses, litiges).

KapFay tourne en local sur un PC Windows. **Aucune donnée n'est envoyée sur internet.**

> ⚠️ **Ce dépôt est privé et ne contient que le code.** Les extracts, rapports, paramètres, modèles de
> courrier et données clients restent dans le dossier de travail du PC ; le fichier `.gitignore` les exclut.
> Ne retirez pas ces exclusions.

## Où se trouve quoi

| Quoi | Où | Remarque |
|---|---|---|
| Code source | ce dépôt GitHub privé | historique de toutes les versions |
| Installateur | onglet **Releases** du dépôt : `KapFay-Setup-x.y.z.exe` | fabriqué automatiquement par GitHub |
| Programme installé | `%LOCALAPPDATA%\Programs\KapFay` | le code y est compilé dans `KapFay.exe` : aucun fichier source sur le PC |
| Données du cabinet (dossier de travail) | `OneDrive - kap-expertise\Bureau\COURRIER\outil_relances` | jamais touché par l'installation ni la désinstallation |
| Choix du dossier de travail | `%APPDATA%\KapFay\emplacement.json` | trouvé automatiquement la première fois |
| Thème et décorations | `recouvrement\apparence.json` dans le dossier de travail | |

## Utilisateurs et accès

À l'ouverture, chacun choisit son nom puis son code (choisi à la première connexion, enregistré chiffré dans `recouvrement/utilisateurs.json`).

Dans **Configuration › Utilisateurs**, la super-administratrice ajoute ou supprime une personne, change son rôle et son portefeuille, réinitialise son code
et règle ses droits section par section (Voir / Modifier) : Relances, Dossiers sensibles, Moratoires, Encaissements, Pilotage, Fin de mois, Juridique,
Configuration, et « voir toute l'équipe » ou « son portefeuille seulement ». Le rôle sert de modèle ; on coche ou décoche pour faire une exception.

| Rôle (modèle) | Droits de départ |
|---|---|
| Administratrice (lecture) | Voit tout ; modifie les dossiers et met à jour rapports, présentation et bilan |
| Direction | Dossiers, encaissements, pilotage (et mise à jour), PV ; toute l'équipe |
| Recouvreuse | Relances et dossiers (voir et modifier), encaissements ; son portefeuille seulement |

**KapBot** (en bas à droite) répond aux questions de chacun à partir des données de KapFay, sans rien envoyer sur Internet.
Le bouton 🔈 du menu active ou coupe les sons pour la personne connectée.
Ces accès organisent le travail dans l'application ; les fichiers eux-mêmes restent protégés par les droits Windows / OneDrive.

## Installer

1. Télécharger `KapFay-Setup-x.y.z.exe` dans l'onglet **Releases** du dépôt.
2. Double-cliquer dessus. Pas besoin de droits administrateur : KapFay s'installe pour l'utilisateur seul.
3. KapFay apparaît dans le menu Démarrer (et sur le Bureau si la case est cochée).

Au premier lancement, KapFay retrouve tout seul le dossier de travail habituel dans OneDrive. Sur un PC sans
dossier de travail, il en crée un vide dans `Documents\KapFay`, avec les fichiers d'exemple.

## Mettre à jour

Chaque nouvelle version porte une étiquette `vX.Y.Z` (par exemple `v1.1.0`). GitHub fabrique alors
l'installateur et le publie dans **Releases**. Il suffit de le lancer : il remplace l'ancienne version du
programme, sans toucher aux données.

Pour fabriquer un installateur sans nouvelle version : onglet **Actions** › « Fabriquer l'installateur KapFay »
› **Run workflow** ; le fichier est dans les « Artifacts » du résultat.

## Désinstaller

Paramètres Windows › Applications › Applications installées › **KapFay** › Désinstaller.
Le programme est retiré ; le dossier de travail (extracts, rapports, moratoires, modèles) reste en place.

## Lancer sans installer (mode développeur)

Le code peut toujours tourner directement depuis le dossier de travail, comme avant : Python 3.12,
`pip install -r requirements.txt`, puis `LANCER_RELANCES.bat` (ou `kapfay.pyw`).

## Organisation du code

| Fichier | Rôle |
|---|---|
| `kapfay.pyw` | Lanceur : démarre le serveur local et ouvre la fenêtre KapFay |
| `kapfay_chemins.py` | Où sont le code (`CODE`) et le dossier de travail (`ICI`) |
| `relance_app.py` | Application Flask : menu, pages, relances |
| `moteur.py` | Lecture des exports Guindy et choix des relances |
| `docx_outils.py`, `modeles_import.py` | Courriers Word à partir des modèles |
| `rec_*.py` | Moteur de la période et les 3 rapports Excel (style des modèles de référence) |
| `kapfay_rapports.py`, `kapfay_tableau.py` | Pages Rapports & KPI et Tableau de bord |
| `kapfay_encaissements.py`, `kapfay_credits.py` | Encaissements par période, lignes de crédit |
| `kapfay_presentation.py`, `kapfay_bilan.py` | Présentation direction, bilan annuel (Excel + PowerPoint) |
| `kapfay_dossiers.py`, `dossiers_*.py` | Dossiers sensibles (moratoires, promesses, litiges) |
| `kapfay_cloture.py`, `kapfay_envoi_factures.py` | Clôture du mois, envoi des factures |
| `kapfay_pv.py`, `kapfay_pv_controle.py`, `assets/pv/` | PV d'AGO / AGE |
| `kapfay_themes.py` | Thèmes d'affichage et décorations des fêtes |
| `packaging/` | Fabrication de `KapFay.exe` (PyInstaller) et de l'installateur (Inno Setup) |
| `.github/workflows/installateur.yml` | Fabrication automatique sur GitHub (Windows) |
