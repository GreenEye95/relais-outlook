# Guide d'installation — Windows 10 & Windows 11 (Sans droits administrateur)

Ce guide explique comment compiler, publier et installer **Relais Outlook** sur une machine Windows 10 ou Windows 11 d'entreprise où :
- Les droits administrateur sont **interdits** ;
- L'import / téléchargement de bibliothèques externes (NuGet, npm, pip) est **interdit** ;
- Le registre Windows ou PowerShell peuvent être restreints par GPO.

---

## Scénario A — Installation depuis le package autonome (Recommandé, rien à installer)

Le package officiel `RelaisOutlook-win-x64-autonome.zip` (onglet *Releases* de GitHub) ou le dossier `publish\win-x64-self-contained\` généré par `scripts\Build-Portable.bat` **embarque le runtime .NET 9 Desktop**. Le poste cible n'a donc besoin **ni de .NET, ni de droits administrateur, ni d'Internet**.

1. Copiez ce dossier (ou extrayez le `.zip`) sur la machine cible Windows 10 ou Windows 11 64 bits (Bureau, `Documents`, clé USB…).
2. **Option 1 (Installation complète dans le profil utilisateur)** :
   - Double-cliquez sur **`Installer-Sans-Admin.bat`**.
   - L'application est copiée dans `%LOCALAPPDATA%\RelaisOutlook` (toujours accessible sans droits admin).
   - Un raccourci est créé sur votre Bureau.
   - Le script vous propose d'activer le démarrage automatique discret (`--hidden`) via `%APPDATA%\Microsoft\Windows\Start Menu\Programs\Startup`.
3. **Option 2 (Mode 100 % portable sans installation)** :
   - Double-cliquez directement sur **`RelaisOutlook.exe`**.
   - La configuration sera enregistrée automatiquement dans `%LOCALAPPDATA%\RelaisOutlook\config.json`.

---

## Scénario B — Compiler et produire soi-même le package autonome

**Prérequis (poste de build uniquement)** : le SDK .NET 9 et un accès Internet **une seule fois** pour récupérer les *runtime packs* officiels Microsoft (`Microsoft.NETCore.App.Runtime.win-x64` et `Microsoft.WindowsDesktop.App.Runtime.win-x64`). Il ne s'agit pas de bibliothèques tierces : c'est le runtime .NET lui-même, copié dans le package. Le code reste à **0 `<PackageReference>`** et `nuget.config` conserve `<clear />`.

1. Ouvrez un terminal dans le dossier du projet.
2. Lancez :
   ```bat
   scripts\Build-Portable.bat
   ```
   Ce script exécute automatiquement :
   - la compilation Release de toute la solution ;
   - les tests unitaires autonomes ;
   - la récupération des runtime packs .NET 9 (depuis le cache local ou nuget.org) ;
   - la publication **autonome mono-fichier** dans `publish\win-x64-self-contained\`.
3. Distribuez ce dossier (il contient déjà `Installer-Sans-Admin.bat` et `Desinstaller-Sans-Admin.bat`).

**Depuis Visual Studio** : clic droit sur `RelaisOutlook.Desktop` → **Publier** → profil **Autonome-win-x64** → **Publier**.

---

## Scénario C — Détail technique de la publication autonome

Le profil `src/RelaisOutlook.Desktop/Properties/PublishProfiles/Autonome-win-x64.pubxml` équivaut à :

```powershell
dotnet publish src/RelaisOutlook.Desktop/RelaisOutlook.Desktop.csproj `
  -c Release -r win-x64 --self-contained true `
  -p:PublishSingleFile=true -p:EnableCompressionInSingleFile=true `
  -p:IncludeNativeLibrariesForSelfExtract=false `
  -p:TargetPlatformDisplayName="Windows 10.0" `
  -o publish/win-x64-self-contained
```

Résultat (≈ 70 Mo) : `RelaisOutlook.exe` (code + runtime .NET compressés) et 5 petites DLL natives WPF (`wpfgfx_cor3.dll`, `PresentationNative_cor3.dll`, `D3DCompiler_47_cor3.dll`, `PenImc_cor3.dll`, `vcruntime140_cor3.dll`). Ces DLL restent à côté de l'exécutable : **rien n'est extrait dans `%TEMP%`**, ce qui évite les blocages AppLocker/antivirus fréquents en entreprise.

> **Outlook 32 bits** : aucune version spéciale n'est nécessaire. Outlook est un serveur COM *hors processus*, l'exécutable 64 bits dialogue donc normalement avec un Outlook 32 bits. La variante `-r win-x86` n'est utile que pour une édition 32 bits de Windows 10.

---

## Désinstallation propre (sans droits administrateur)

Double-cliquez sur **`Desinstaller-Sans-Admin.bat`** (présent dans `%LOCALAPPDATA%\RelaisOutlook` ou dans `scripts\`).
Il arrête l'application, supprime le raccourci Bureau, supprime les entrées de démarrage (dossier Startup + `HKCU\Run`) et vous demande si vous souhaitez conserver votre fichier `config.json`.

---

## Dépannage fréquent

| Symptôme | Cause probable | Solution |
| --- | --- | --- |
| L'application affiche « Outlook non connecté » sur Windows | **Nouvel Outlook (Windows Store / Web)** utilisé au lieu d'**Outlook Classic (Bureau)**, ou Outlook non configuré | Microsoft limite l'API COM/MAPI à **Outlook Classic (Bureau)**. Installez/ouvrez Outlook Classic puis cliquez sur *Reconnecter COM natif* dans l'onglet *Déploiement Bureau*. |
| Le démarrage automatique `HKCU\Run` échoue | Clé registre verrouillée par GPO d'entreprise | Dans *Redirections & Règles*, choisissez la stratégie **« Dossier Démarrage utilisateur uniquement »** (n'accède jamais au registre). |
| Alerte sécurité Outlook lors de `Send()` | Politique *Object Model Guard* d'Outlook activée sur un poste sans antivirus reconnu par Windows Security Center | Vérifiez que Windows Defender / l'antivirus d'entreprise est à jour et reconnu dans le Centre de gestion de la confidentialité Outlook (*Accès programmatique*). |
