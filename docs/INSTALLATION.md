# Guide d'installation — Windows 10 & Windows 11 (Sans droits administrateur)

Ce guide explique comment compiler, publier et installer **Relais Outlook** sur une machine Windows 10 ou Windows 11 d'entreprise où :
- Les droits administrateur sont **interdits** ;
- L'import / téléchargement de bibliothèques externes (NuGet, npm, pip) est **interdit** ;
- Le registre Windows ou PowerShell peuvent être restreints par GPO.

---

## Scénario A — Installation rapide depuis un dossier portable déjà compilé (Recommandé)

Si vous disposez du dossier `publish\win-x64-self-contained\` (ou `publish\win-x64-portable\`) généré sur votre poste de build :

1. Copiez ce dossier sur la machine cible Windows 10 ou Windows 11 (par exemple sur le Bureau ou dans `Documents`).
2. **Option 1 (Installation complète dans le profil utilisateur)** :
   - Double-cliquez sur **`Installer-Sans-Admin.bat`**.
   - L'application est copiée dans `%LOCALAPPDATA%\RelaisOutlook` (toujours accessible sans droits admin).
   - Un raccourci est créé sur votre Bureau.
   - Le script vous propose d'activer le démarrage automatique discret (`--hidden`) via `%APPDATA%\Microsoft\Windows\Start Menu\Programs\Startup`.
3. **Option 2 (Mode 100 % portable sans installation)** :
   - Double-cliquez directement sur **`RelaisOutlook.exe`**.
   - La configuration sera enregistrée automatiquement dans `%LOCALAPPDATA%\RelaisOutlook\config.json`.

---

## Scénario B — Compilation hors-ligne directement sur la machine cible (0 NuGet)

**Prérequis** : le SDK .NET 9 (ou Runtime Desktop correspondant) déjà présent sur le poste. Aucune connexion Internet ni source NuGet n'est nécessaire (`nuget.config` contient `<clear />`).

1. Ouvrez un terminal (Invite de commandes ou PowerShell) dans le dossier du projet.
2. Lancez le script de build et de test :
   ```bat
   scripts\Build-Portable.bat
   ```
   Ce script exécute automatiquement :
   - La compilation Release de toute la solution (`RelaisOutlook.sln`) sans aucun appel NuGet ;
   - L'exécution des 8 tests unitaires et d'intégration autonomes ;
   - La publication d'un dossier portable prêt à l'emploi dans `publish\`.
3. Lancez ensuite `scripts\Installer-Sans-Admin.bat`.

---

## Scénario C — Générer un exécutable mono-fichier autonome (Self-Contained)

Pour une machine cible qui ne possède **aucun Runtime .NET installé**, exécutez sur une machine de build disposant du SDK .NET 9 et des packs runtime `win-x64` :

```powershell
dotnet publish src/RelaisOutlook.Desktop/RelaisOutlook.Desktop.csproj `
  -c Release -r win-x64 --self-contained true `
  -p:PublishSingleFile=true `
  -p:TargetPlatformDisplayName="Windows 10.0" `
  -o publish/win-x64-self-contained
```

Copiez ensuite le contenu de `publish/win-x64-self-contained` (ainsi que `scripts\Installer-Sans-Admin.bat`) sur la machine cible. Aucune installation de Runtime .NET n'est alors nécessaire sur le poste cible.

> **Architecture 32 bits (`win-x86`)** : si le poste cible utilise une édition 32 bits de Windows ou d'Outlook nécessitant un processus 32 bits, remplacez simplement `-r win-x64` par `-r win-x86`.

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
