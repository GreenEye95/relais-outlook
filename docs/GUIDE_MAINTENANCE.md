# Guide de maintenance développeur — Relais Outlook (.NET 9)

Ce guide permet à tout développeur de maintenir, étendre et déboguer **Relais Outlook** en respectant l'architecture Clean Code et la contrainte absolue **zéro package NuGet / zéro droit administrateur**.

---

## 1. Règles d'or à respecter lors de toute évolution

1. **Ne jamais ajouter de `<PackageReference>`** dans aucun `.csproj` et ne jamais modifier `nuget.config` pour ajouter une source distante. *(Seule exception, ponctuelle et hors code : `scripts\Build-Portable.bat` passe `--source nuget.org` à la restauration des **runtime packs officiels .NET 9** nécessaires à la publication autonome.)*
2. **Toujours distribuer la version autonome** (`publish\win-x64-self-contained`, profil `Autonome-win-x64`) afin que l'utilisateur final n'ait aucun runtime .NET à installer.
3. **Ne jamais modifier `app.manifest`** vers `requireAdministrator` : `asInvoker` est obligatoire.
4. **Respecter le sens des dépendances** :
   - `Domain` ne référence aucun autre projet.
   - `Application` référence uniquement `Domain`.
   - `Infrastructure` référence `Domain` et `Application` (cible pure `net9.0` avec gardes `OperatingSystem.IsWindows()`).
   - `Desktop` référence `Domain`, `Application` et `Infrastructure`.
5. **Commenter chaque ligne ajoutée** en français clair et conserver des méthodes courtes à responsabilité unique.
6. **Toujours exécuter la suite de tests** après chaque modification :
   ```powershell
   dotnet build RelaisOutlook.sln -c Release -p:TargetPlatformDisplayName="Windows 10.0"
   dotnet run --project tests/RelaisOutlook.Tests/RelaisOutlook.Tests.csproj -c Release --no-build
   ```

---

## 2. Où intervenir selon le besoin ?

| Besoin d'évolution | Fichier(s) à modifier |
| --- | --- |
| Ajouter une règle de filtrage (ex. filtrer par objet ou taille max) | 1. Ajouter la propriété dans `src/RelaisOutlook.Domain/Entities/ForwardingRules.cs`<br>2. Évaluer la règle dans `src/RelaisOutlook.Domain/Services/ForwardingEligibilityEvaluator.cs`<br>3. Exposer le contrôle dans `RecipientsViewModel.cs` & `RecipientsView.xaml`<br>4. Ajouter un test dans `tests/RelaisOutlook.Tests/Program.cs` |
| Modifier une constante (limite de scan, catégorie Outlook, port) | `src/RelaisOutlook.Domain/Constants/OutlookConstants.cs` |
| Faire évoluer l'accès Outlook COM / MAPI | `src/RelaisOutlook.Infrastructure/Outlook/WindowsComOutlookGateway.cs` (toujours exécuter sur `_staDispatcher` et libérer chaque référence via `ComInteropHelper.SafeReleaseComObject`) |
| Ajuster le démarrage Windows sans admin | `src/RelaisOutlook.Infrastructure/Startup/WindowsUserStartupService.cs` et `Win32RegistryHelper.cs` |
| Modifier le thème Clair ou Sombre | `src/RelaisOutlook.Desktop/Presentation/Themes/LightTheme.xaml` et `DarkTheme.xaml` |
| Modifier le contenu des scripts exportés (`.ps1` / `.bat` / `.zip`) | `src/RelaisOutlook.Infrastructure/Export/PowerShellAndZipExportService.cs` |

---

## 3. Débogage du pont COM Outlook

- Tous les appels COM passent par `StaComDispatcher` (thread nommé `RelaisOutlook-COM-STA`).
- Si un appel COM échoue lors d'une réception `NewMailEx`, `WindowsComOutlookGateway` émet un `ListenerEventLog` de type `"error"` sans jamais laisser remonter d'exception dans le runtime COM d'Outlook.
- Pour exécuter des tests automatisés sans toucher une boîte Outlook de production, utilisez la suite `tests/RelaisOutlook.Tests` qui injecte une doublure en mémoire isolée (`InMemoryTestOutlookGateway`).

---

## 4. Emplacement des fichiers sur le poste utilisateur

- **Exécutable installé** : `%LOCALAPPDATA%\RelaisOutlook\RelaisOutlook.exe`
- **Configuration & historique JSON** : `%LOCALAPPDATA%\RelaisOutlook\config.json` (écriture atomique via `config.json.tmp`)
- **Lanceur démarrage utilisateur** : `%APPDATA%\Microsoft\Windows\Start Menu\Programs\Startup\RelaisOutlook-Startup.cmd`
- **Clé registre utilisateur (optionnelle)** : `HKCU\Software\Microsoft\Windows\CurrentVersion\Run\RelaisOutlook`
