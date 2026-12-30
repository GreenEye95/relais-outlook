# Relais Outlook

> **Redirection automatique multi-boîtes et transfert d'archives `.pst` pour Microsoft Outlook Classic & Exchange — Windows 10 & Windows 11, sans droits administrateur et sans aucune dépendance externe.**

![Windows 10/11](https://img.shields.io/badge/Windows-10%20%7C%2011-0078D4?style=flat-square&logo=windows)
![Autonome](https://img.shields.io/badge/.NET%209-Autonome%20(inclus)-512BD4?style=flat-square&logo=dotnet)
![Zéro NuGet](https://img.shields.io/badge/NuGet-0%20d%C3%A9pendance%20externe-107C10?style=flat-square)
![Sans Admin](https://img.shields.io/badge/Droits%20Admin-Non%20requis%20(asInvoker)-0F6CBD?style=flat-square)
![Multi-boîtes](https://img.shields.io/badge/Outlook-Multi--bo%C3%AEtes%20%26%20Exchange-0F6CBD?style=flat-square)

---

## Téléchargement & Installation rapide (sans connaissances techniques)

Vous n'avez **rien d'autre à installer** (ni .NET, ni droits administrateur) et vous n'avez pas besoin de parcourir les fichiers de ce dépôt.

### 1. Télécharger l'application autonome prête à l'emploi

| Pack | Contenu | Lien direct |
| --- | --- | --- |
| **Application Windows 64 bits autonome (Recommandé)** | `RelaisOutlook.exe` *(runtime .NET 9 inclus)* + 5 DLL WPF + installeur/désinstalleur sans admin | [**Télécharger RelaisOutlook-win-x64-autonome.zip**](https://github.com/GreenEye95/relais-outlook/releases/latest/download/RelaisOutlook-win-x64-autonome.zip) |
| **Toutes les versions (Releases)** | Notes de version et historique des releases | [**Ouvrir la page des téléchargements**](https://github.com/GreenEye95/relais-outlook/releases/latest) |

> **Zéro prérequis système** : le runtime .NET 9 Desktop est entièrement embarqué dans l'application. Rien n'est extrait dans `%TEMP%` (compatible postes verrouillés / AppLocker) et aucun droit administrateur n'est jamais demandé.

### 2. Installer en 3 clics (aucun droit administrateur requis)

1. **Décompressez** le fichier `.zip` téléchargé *(clic droit → Extraire tout…)*. Conservez bien tous les fichiers dans le même dossier.
2. **Double-cliquez sur `Installer-Sans-Admin.bat`** *(ou lancez directement **`RelaisOutlook.exe`** si vous préférez un usage 100 % portable sans rien installer)*.
   - Si Windows affiche l'écran bleu SmartScreen *(« Windows a protégé votre ordinateur »)* au tout premier lancement, cliquez sur **Informations complémentaires → Exécuter quand même** *(aucun droit admin requis)*.
   - L'application s'installe uniquement dans votre dossier personnel `%LOCALAPPDATA%\RelaisOutlook`, crée un raccourci **Relais Outlook** sur votre Bureau et vous propose d'activer le démarrage automatique discret avec Windows.
3. **Dans Relais Outlook** :
   - Ouvrez l'onglet **Redirections & Règles** et ajoutez une ou plusieurs adresses email destinataires.
   - Cliquez sur le bouton bleu **`▶ Démarrer l'écoute`** en haut à droite.

C'est tout : vos nouveaux emails sont désormais transférés automatiquement ! Un onglet **Guide & Documentation** intégré directement dans l'application répond ensuite à toutes vos questions pas à pas.

---

## Points forts

- **Fonctionne même quand Outlook est fermé** : tant que le PC est allumé et connecté à Internet (même écran verrouillé `Win + L`), Relais Outlook maintient une session MAPI silencieuse en arrière-plan, synchronise Exchange (`SendAndReceive`) et expédie immédiatement les transferts.
- **100 % Multi-boîtes avec sélection fine** : détecte toutes vos boîtes actives (compte principal Exchange/Microsoft 365, comptes secondaires et boîtes partagées) et vous laisse **choisir précisément sur lesquelles activer le transfert automatique**.
- **Compte expéditeur au choix (compatible 2FA/MFA, permanent et zéro SMTP manuel)** : transférez depuis la boîte d'origine, depuis **un compte connecté dans Outlook Classic** (*recommandé pour Gmail / Hotmail / Outlook / Yahoo avec 2FA — zéro code, ne se déconnecte jamais*), via **connexion directe auto-configurée** (*Gmail, Yahoo, iCloud, OVH, Orange, Free, SFR, La Poste, GMX, Zoho, Fastmail* — serveur/port/TLS auto-détectés + bouton 1-clic vers le code d'accès permanent 16 lettres), ou via **OAuth 2.0 navigateur** pour les déploiements entreprise Microsoft Entra ID (`oauth-defaults.json`). Tous les secrets et jetons sont chiffrés localement via Windows DPAPI.
- **Gestion intelligente des pièces jointes volumineuses & mise en forme HTML 100 % préservée** : conserve couleurs, gras, italique, tableaux, styles CSS et images intégrées (`cid:`). Si une pièce jointe dépasse seule la limite du serveur (ex. 100 Mo sur Gmail 25 Mo), l'email complet est quand même transféré avec une note précisant son **nom**, son **type** (*PDF, Word, PowerPoint, Excel…*) et sa **taille**. Si plusieurs pièces jointes livrables dépassent la limite cumulée, l'outil les regroupe de façon optimale (*Best-Fit Decreasing*) sur plusieurs envois numérotés **`[1/N]`, `[2/N]`…**
- **Diagnostic visuel des erreurs au survol** : chaque échec de transfert est conservé dans l'historique avec un onglet **Erreurs**, un badge rouge et une **infobulle au survol de la souris** expliquant la cause exacte.
- **100 % autonome & zéro droit administrateur** : runtime .NET 9 Desktop embarqué (aucun composant à installer sur le poste utilisateur), manifeste `asInvoker`, installation dans `%LOCALAPPDATA%\RelaisOutlook`, démarrage automatique via le dossier Démarrage utilisateur (`%APPDATA%\...\Startup`) avec option `HKCU\Run`.
- **Zéro bibliothèque tierce** : aucune dépendance NuGet dans le code source (`0 <PackageReference>`).
- **Archives en ligne & anciens fichiers `.pst`** : montage MAPI (`AddStore`), scan récursif, sélection multiple, transfert par lot avec **Pause / Reprise / Annuler** et démontage automatique (`RemoveStore`).
- **Compatible avec vos habitudes Nouvel Outlook** : si vous préférez travailler dans le *Nouvel Outlook*, il suffit de garder un profil *Outlook Classic* configuré une seule fois sur le poste — Relais Outlook utilise son moteur MAPI en arrière-plan sans jamais afficher la fenêtre d'Outlook Classic.

---

## Utilisation quotidienne (cacher, fermer, désinstaller)

| Action | Comment faire ? |
| --- | --- |
| **Cacher l'application** *(mode discret)* | Cliquez sur **« Réduire dans la zone de notification »** (en bas à gauche) ou sur la croix **`✕`** pendant que l'écoute est active. L'icône bleue reste près de l'horloge Windows (ou sous le chevron `^`). |
| **Réafficher la fenêtre** | **Double-cliquez** sur l'icône bleue Relais Outlook près de l'horloge Windows (ou *clic droit → Ouvrir Relais Outlook*). |
| **Fermer complètement** | Faites un **clic droit** sur l'icône bleue près de l'horloge Windows → **Quitter** *(ou cliquez sur `■ Arrêter l'écoute` puis fermez la fenêtre `✕`)*. |
| **Désinstaller proprement** | Double-cliquez sur **`Desinstaller-Sans-Admin.bat`** (dans `%LOCALAPPDATA%\RelaisOutlook` ou le dossier téléchargé). Vous pouvez choisir de conserver ou supprimer votre configuration `config.json`. |

---

## Les 6 modules de l'application

1. **Transferts récents** — Historique persistant (250 derniers transferts), recherche, filtres par origine (*Réceptions auto*, *Archives*, *Fichiers `.pst`*, *Erreurs*), diagnostic au survol de la souris sur les échecs, détails dépliables et renvoi manuel (`↻ Renvoyer`).
2. **Redirections & Règles** — Sélection des boîtes mail sources à surveiller, choix du compte expéditeur responsable des envois (auto, **compte connecté dans Outlook**, **connexion directe auto-configurée** avec assistant code d'accès permanent 30 s pour Gmail/Yahoo/iCloud, ou **OAuth 2.0 navigateur entreprise** — chiffrement DPAPI et test d'envoi), ajout simple ou groupé de destinataires, démarrage Windows sans admin (3 stratégies compatibles GPO) et règles MAPI (*Marquer comme lu*, *Classe 43 / IPM.Note*, anti-doublon `RelaisOutlookTransfere`, veille 5–600 s, domaines exclus).
3. **Boîtes Outlook** — Explorateur maître-détail de vos magasins et dossiers de messagerie (les dossiers techniques/non-mail sont filtrés automatiquement) avec transfert unitaire.
4. **Archives & PST** — Gestionnaire de fichiers `.pst` (`Parcourir`, `AddStore`, `RemoveStore`), filtres multi-critères, fenêtre de confirmation et barre de progression en direct (*Pause / Reprendre / Annuler*).
5. **Déploiement Bureau** — Diagnostic Outlook COM/MAPI, reconnexion rapide, export de scripts PowerShell autonomes (`.ps1`) et packs `.zip` natifs, inspecteur de code en direct.
6. **Guide & Documentation** — Documentation complète intégrée directement dans l'application avec arborescence pliable, recherche instantanée et boutons *Copier*.

---

## Prérequis

- **Windows 10 ou Windows 11 (64 bits)** — aucun droit administrateur et aucun Runtime .NET à installer.
- **Microsoft Outlook Classic (Bureau)** installé et configuré avec votre profil Exchange / IMAP *(fonctionne avec Outlook 32 bits comme 64 bits ; le « Nouvel Outlook » seul du Microsoft Store n'expose pas l'API COM/MAPI)*.
- Pour le fonctionnement automatique avec **Outlook fermé** : dans *Panneau de configuration → Mail (Microsoft Outlook) → Afficher les profils*, vérifiez que **« Toujours utiliser ce profil »** est coché.

---

## Espace Développeurs

### Structure de la solution (Clean Architecture · .NET 9 · 0 NuGet)

```text
RelaisOutlook.sln
├── nuget.config                      # <clear /> garantissant 0 source NuGet externe
├── Directory.Build.props             # Règles globales de compilation .NET 9
├── scripts/
│   ├── Build-Portable.bat            # Build Release + Tests + Publication autonome (self-contained)
│   ├── Installer-Sans-Admin.bat      # Installation dans %LOCALAPPDATA%\RelaisOutlook
│   └── Desinstaller-Sans-Admin.bat   # Désinstallation propre côté utilisateur
├── docs/
│   ├── INSTALLATION.md               # Guide complet de déploiement sans droits admin
│   ├── ARCHITECTURE.md               # Architecture Clean Code, COM STA et System Tray
│   └── GUIDE_MAINTENANCE.md          # Manuel développeur et règles de maintenance
├── src/
│   ├── RelaisOutlook.Domain/         # Cœur métier pur cross-platform (net9.0, 0 NuGet)
│   ├── RelaisOutlook.Application/    # Cas d'usage et abstractions (net9.0, 0 NuGet)
│   ├── RelaisOutlook.Infrastructure/ # JSON atomique, COM/MAPI C#, Startup 0 admin, ZIP
│   └── RelaisOutlook.Desktop/        # UI WPF MVVM Fluent (Clair/Sombre) + System Tray
└── tests/
    └── RelaisOutlook.Tests/          # Suite autonome de tests unitaires (net9.0, 0 NuGet)
```

### Démarrer depuis Visual Studio

1. Ouvrez `RelaisOutlook.sln` dans **Visual Studio 2022 (17.12+)** avec le SDK **.NET 9** et la charge de travail **Développement .NET Desktop**.
2. Faites un clic droit sur **`RelaisOutlook.Desktop`** → **Définir en tant que projet de démarrage**.
3. Appuyez sur **F5**.

### Compiler, tester et publier le package autonome (CLI)

```powershell
# 1. Compiler toute la solution hors-ligne (0 bibliothèque tierce)
dotnet build RelaisOutlook.sln -c Release -p:TargetPlatformDisplayName="Windows 10.0"

# 2. Exécuter la suite autonome de tests unitaires (20/20)
dotnet run --project tests/RelaisOutlook.Tests/RelaisOutlook.Tests.csproj -c Release --no-build

# 3. Produire le package autonome complet dans publish\win-x64-self-contained\
#    (depuis Visual Studio : clic droit sur RelaisOutlook.Desktop -> Publier -> Autonome-win-x64)
scripts\Build-Portable.bat
```

### Documentation complémentaire

- [Guide d'installation sans droits administrateur](docs/INSTALLATION.md)
- [Architecture technique](docs/ARCHITECTURE.md)
- [Guide de maintenance développeur](docs/GUIDE_MAINTENANCE.md)
