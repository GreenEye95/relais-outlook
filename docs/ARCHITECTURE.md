# Architecture technique — Relais Outlook (.NET 9)

## 1. Principes directeurs (Clean Architecture & Clean Code)

La solution suit strictement la règle de dépendance de **Clean Architecture** : les couches internes ignorent totalement l'interface graphique WPF, Windows COM et le système de fichiers.

```text
┌───────────────────────────────────────────────────────────┐
│   RelaisOutlook.Desktop (net9.0-windows, WPF + Tray)      │
│   Views (XAML) ──▶ ViewModels (MVVM) ──▶ Composition Root │
└───────────────────────────────┬───────────────────────────┘
                                │ dépend de
┌───────────────────────────────▼───────────────────────────┐
│   RelaisOutlook.Application (net9.0 cross-platform)       │
│   UseCases (Coordinator, RecipientManagement, Batch)      │
│   Interfaces (IOutlookGateway, IConfigurationStore, ...)  │
└───────────────┬───────────────────────────▲───────────────┘
                │ dépend de                 │ implémente
┌───────────────▼───────────────┐ ┌─────────┴───────────────────────────┐
│ RelaisOutlook.Domain (net9.0) │ │ RelaisOutlook.Infrastructure        │
│ Entities, Enums, Constants,   │ │ (net9.0 cross-platform, 0 NuGet)    │
│ Validators, Eligibility Rules │ │ COM STA + NewMailEx Sink, JSON,     │
└───────────────────────────────┘ │ Startup sans admin, ZIP, HTTP local │
                                  └─────────────────────────────────────┘
```

### Règles Clean Code appliquées dans tout le code
- **SRP (Single Responsibility Principle)** : chaque classe possède une unique raison de changer (ex. `EmailAddressValidator`, `ForwardingEligibilityEvaluator`, `ArchiveFolderClassifier`, `BatchExecutionController`, `StaComDispatcher`, `OutlookNewMailEventSink`, `Win32RegistryHelper`).
- **DIP (Dependency Inversion Principle)** : tous les services d'infrastructure passent par des interfaces explicites de `RelaisOutlook.Application.Interfaces` et sont assemblés dans un unique **Composition Root** (`App.xaml.cs`).
- **Zéro valeur magique** : toutes les constantes métier et bornes vivent dans `OutlookConstants.cs`.
- **Clauses de garde & nullabilité stricte** : `<Nullable>enable</Nullable>` actif sur toute la solution, vérification systématique des arguments (`ArgumentNullException.ThrowIfNull`).
- **Commentaires ligne par ligne en français** : chaque fichier C# et XAML est documenté en détail pour une reprise rapide par n'importe quel mainteneur.

---

## 2. Garantie « Zéro import de bibliothèque externe »

1. Aucun fichier `.csproj` ne contient de balise `<PackageReference>`.
2. Le fichier `nuget.config` racine déclare `<packageSources><clear /></packageSources>`, empêchant toute connexion réseau vers `nuget.org`.
3. Tous les besoins techniques sont couverts par la bibliothèque standard intégrée au SDK .NET 9 :
   - Persistance JSON : `System.Text.Json`
   - Compression `.zip` : `System.IO.Compression.ZipArchive`
   - Client/Serveur HTTP local : `System.Net.Http.HttpClient` & `System.Net.HttpListener`
   - Interopérabilité COM Outlook : `Type.GetTypeFromProgID`, `BindingFlags`, `Marshal.ReleaseComObject`, `IConnectionPointContainer` / `IConnectionPoint`
   - Registre utilisateur HKCU : P/Invoke direct `advapi32.dll` (`Win32RegistryHelper`)
   - UI Bureau + System Tray : WPF + `System.Windows.Forms.NotifyIcon` (fournis nativement par `Microsoft.WindowsDesktop.App`).

---

## 3. Fonctionnement de l'accès Outlook COM / MAPI sans PIA ni PowerShell

Microsoft Outlook impose que tous les appels COM s'exécutent dans un appartement **STA** (*Single-Threaded Apartment*) muni d'une pompe de messages Win32 pour livrer les événements entrants.

1. **`StaComDispatcher`** crée un thread d'arrière-plan unique configuré en `ApartmentState.STA` qui alterne `PeekMessageW` / `TranslateMessage` / `DispatchMessageW` (`user32.dll`) et le dépilement des tâches C#. L'interface WPF n'est donc **jamais bloquée** pendant un scan ou un transfert.
2. **`ComInteropHelper`** exécute les accès propriétés/méthodes via `IDispatch` (`Type.InvokeMember`) et libère chaque objet COM (`Marshal.ReleaseComObject`) dans un bloc `finally` afin d'éviter les fuites mémoire ou les processus `OUTLOOK.EXE` zombies.
3. **`OutlookNewMailEventSink`** implémente directement l'interface COM `ApplicationEvents_11` (`{0006304E-0000-0000-C000-000000000046}`, `DispId 0x0000FAB5` = `NewMailEx`) via `IConnectionPoint.Advise()`.
4. **Veille de sécurité (`Watchdog`)** : une minuterie périodique (`PollingIntervalSec`, 60 s par défaut) inspecte également les derniers messages de la boîte de réception pour garantir qu'aucun email ne soit manqué même si Outlook suspend temporairement les événements COM.
5. **`AdaptiveOutlookGateway`** se connecte directement en COM natif sur Windows 10/11 (ou à un agent HTTP local configuré) et bascule en état explicite `ConnectionMode.Disconnected` si Microsoft Outlook Classic n'est pas disponible sur la machine.

---

## 4. Démarrage automatique sans droits administrateur

Le manifeste `app.manifest` impose `requestedExecutionLevel="asInvoker"`. Aucune élévation UAC n'est jamais demandée.

`WindowsUserStartupService` prend en charge trois stratégies 100 % espace utilisateur :
1. **`StartupFolderWithRegistryFallback` (par défaut)** : crée un lanceur léger `RelaisOutlook-Startup.cmd` dans `%APPDATA%\Microsoft\Windows\Start Menu\Programs\Startup` (fonctionne même lorsque le registre est bloqué par GPO), avec repli automatique vers `HKCU\Software\Microsoft\Windows\CurrentVersion\Run`.
2. **`UserStartupFolderOnly`** : n'écrit jamais dans le registre.
3. **`CurrentUserRegistryRunOnly`** : utilise uniquement `HKCU\...\Run` via `Win32RegistryHelper` (P/Invoke `advapi32.dll`).

L'argument `--hidden` démarre `RelaisOutlook.exe` directement dans la zone de notification (System Tray) sans ouvrir la fenêtre principale.
