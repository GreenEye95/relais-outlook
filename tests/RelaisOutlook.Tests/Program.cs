// Importation des types de compression ZIP pour valider les archives exportées.
using System.IO.Compression;
// Importation des cas d'usage et modèles applicatifs testés.
using RelaisOutlook.Application.Interfaces;
using RelaisOutlook.Application.Models;
using RelaisOutlook.Application.UseCases;
// Importation des constantes, entités, énumérations et services métier du domaine.
using RelaisOutlook.Domain.Constants;
using RelaisOutlook.Domain.Entities;
using RelaisOutlook.Domain.Enums;
using RelaisOutlook.Domain.Services;
using RelaisOutlook.Domain.ValueObjects;
// Importation des implémentations d'infrastructure testées.
using RelaisOutlook.Infrastructure.Export;
using RelaisOutlook.Infrastructure.Persistence;
using RelaisOutlook.Infrastructure.Startup;
// Importation de nos assertions locales zéro dépendance.
using RelaisOutlook.Tests.Framework;

// Déclaration de l'espace de noms principal de la suite de tests.
namespace RelaisOutlook.Tests;

/// <summary>
/// Point d'entrée de la suite autonome de tests unitaires et d'intégration (0 NuGet, 100 % hors-ligne).
/// Retourne le code de sortie 0 si tous les tests passent, ou 1 dès qu'un test échoue.
/// </summary>
public static class Program
{
    /// <summary>
    /// Exécute tous les scénarios de test et affiche un rapport détaillé en console.
    /// </summary>
    public static async Task<int> Main()
    {
        // Enregistre la liste ordonnée de tous les tests à exécuter.
        List<(string Name, Func<Task> TestAction)> tests = new()
        {
            ("Domaine — Validation groupée d'adresses email, doublons et normalisation", TestEmailBatchValidationAsync),
            ("Domaine — Normalisation et détection des domaines exclus", TestExcludedDomainsAsync),
            ("Domaine — Évaluateur d'éligibilité au transfert (Classe 43, exclusions, doublons)", TestForwardingEligibilityAsync),
            ("Domaine — Classification des magasins/dossiers d'archives et catégorie Outlook", TestArchiveClassifierAsync),
            ("Infrastructure — Persistance JSON atomique et reprise sur fichier corrompu", TestJsonConfigurationStoreAsync),
            ("Infrastructure — Démarrage utilisateur sans droits admin (dossier Startup isolé)", TestNonAdminStartupServiceAsync),
            ("Infrastructure — Génération scripts PowerShell, Batch sans admin et archive ZIP valide", TestScriptAndZipExportAsync),
            ("Application — Scénario complet Coordinateur (destinataires, scan, PST, lot, auto-démontage, écoute)", TestCoordinatorEndToEndAsync),
            ("Application — Comportement sécurisé en état déconnecté (sans Outlook COM)", TestCoordinatorDisconnectedAsync)
        };

        // Compteurs de bilan.
        int passed = 0;
        int failed = 0;

        Console.WriteLine("=== Suite de tests Relais Outlook (.NET 9 — 0 NuGet) ===");

        // Exécute chaque test individuellement et journalise son statut.
        foreach ((string name, Func<Task> action) in tests)
        {
            try
            {
                await action();
                passed++;
                Console.WriteLine($"  [OK]   {name}");
            }
            catch (Exception ex)
            {
                failed++;
                Console.WriteLine($"  [FAIL] {name}");
                Console.WriteLine($"         -> {ex.Message}");
            }
        }

        // Affiche le résumé final et retourne le code de sortie approprié.
        Console.WriteLine($"Résultat : {passed} réussi(s), {failed} échoué(s) sur {tests.Count}.");
        return failed == 0 ? 0 : 1;
    }

    /// <summary>
    /// Vérifie la validation groupée d'adresses email, la normalisation et le rejet des doublons/invalides.
    /// </summary>
    private static Task TestEmailBatchValidationAsync()
    {
        string[] existing = { "backup@atelier-nord.fr" };

        // Cas 1 : ajout groupé valide avec séparateurs mixtes et doublon ignoré.
        EmailBatchValidationResult validBatch = EmailAddressValidator.ParseAndValidateBatch(
            "Secours@Domaine.FR; archives@entreprise.com, backup@atelier-nord.fr",
            existing);

        Assert.True(validBatch.IsSuccess, "Le lot valide doit réussir.");
        Assert.Equal(2, validBatch.ValidEmails.Count, "Nombre de nouvelles adresses valides");
        Assert.Equal("secours@domaine.fr", validBatch.ValidEmails[0], "Normalisation minuscules");
        Assert.Equal(1, validBatch.DuplicateTokens.Count, "Détection doublon existant");

        // Cas 2 : rejet d'une adresse syntaxiquement invalide.
        EmailBatchValidationResult invalidBatch = EmailAddressValidator.ParseAndValidateBatch("pas-un-email", existing);
        Assert.False(invalidBatch.IsSuccess, "Une adresse invalide doit échouer.");
        Assert.Equal(1, invalidBatch.InvalidTokens.Count, "Nombre d'invalides");

        return Task.CompletedTask;
    }

    /// <summary>
    /// Vérifie la normalisation de domaine et le filtrage d'expéditeur exclu.
    /// </summary>
    private static Task TestExcludedDomainsAsync()
    {
        Assert.Equal("spam-news.org", EmailAddressValidator.NormalizeDomain(" @SPAM-NEWS.ORG "), "Normalisation domaine");
        Assert.True(
            EmailAddressValidator.IsSenderDomainExcluded("offre@spam-news.org", new[] { "spam-news.org" }),
            "L'expéditeur du domaine exclu doit être détecté.");
        Assert.False(
            EmailAddressValidator.IsSenderDomainExcluded("client@partenaire.fr", new[] { "spam-news.org" }),
            "Un expéditeur légitime ne doit pas être exclu.");

        return Task.CompletedTask;
    }

    /// <summary>
    /// Vérifie toutes les règles métier d'éligibilité au transfert.
    /// </summary>
    private static Task TestForwardingEligibilityAsync()
    {
        ForwardingRules rules = new()
        {
            OnlyStandardMailClass43 = true,
            SkipAlreadyForwarded = true,
            ExcludedDomains = new List<string> { "pub.test" }
        };

        // Email standard légitime -> autorisé.
        OutlookEmail validMail = new()
        {
            EntryId = "id-1",
            SenderEmail = "alice@client.fr",
            MessageClass = OutlookConstants.StandardMailMessageClass,
            Status = EmailTransferStatus.Pending
        };
        Assert.True(ForwardingEligibilityEvaluator.Evaluate(validMail, rules, 1, true).ShouldForward, "Email légitime");

        // Classe non-43 (ex. invitation calendrier 53) -> ignoré.
        OutlookEmail calendarItem = validMail.Clone();
        calendarItem.MessageClass = 53;
        Assert.False(ForwardingEligibilityEvaluator.Evaluate(calendarItem, rules, 1, true).ShouldForward, "Classe non-43");

        // Expéditeur d'un domaine exclu -> ignoré.
        OutlookEmail excludedMail = validMail.Clone();
        excludedMail.SenderEmail = "noreply@pub.test";
        Assert.False(ForwardingEligibilityEvaluator.Evaluate(excludedMail, rules, 1, true).ShouldForward, "Domaine exclu");

        // Déjà transféré -> ignoré lorsque l'anti-doublon est actif.
        OutlookEmail alreadyForwarded = validMail.Clone();
        alreadyForwarded.Status = EmailTransferStatus.Forwarded;
        Assert.False(ForwardingEligibilityEvaluator.Evaluate(alreadyForwarded, rules, 1, true).ShouldForward, "Anti-doublon");

        return Task.CompletedTask;
    }

    /// <summary>
    /// Vérifie la classification des magasins/dossiers d'archives et l'étiquetage de catégorie sans doublon.
    /// </summary>
    private static Task TestArchiveClassifierAsync()
    {
        Assert.Equal(StoreKind.Pst, ArchiveFolderClassifier.ClassifyStore("MonArchive", @"D:\old.pst"), "Store PST");
        Assert.Equal(StoreKind.Archive, ArchiveFolderClassifier.ClassifyStore("Archives en ligne", ""), "Store Archive");
        Assert.Equal(StoreKind.Primary, ArchiveFolderClassifier.ClassifyStore("direction@societe.fr", @"C:\box.ost"), "Store Primary");
        Assert.True(ArchiveFolderClassifier.IsArchiveFolder(StoreKind.Primary, "Ancien courrier 2023"), "Dossier ancien");
        Assert.Equal("2025", ArchiveFolderClassifier.ExtractYearTag("Factures fournisseurs 2025"), "Extraction année");

        string taggedOnce = ArchiveFolderClassifier.AppendForwardedCategory("Urgent");
        string taggedTwice = ArchiveFolderClassifier.AppendForwardedCategory(taggedOnce);
        Assert.Equal(taggedOnce, taggedTwice, "Idempotence catégorie RelaisOutlookTransfere");
        Assert.True(ArchiveFolderClassifier.HasForwardedCategory(taggedTwice), "Détection catégorie");

        return Task.CompletedTask;
    }

    /// <summary>
    /// Vérifie la sauvegarde atomique, le rechargement JSON et la tolérance à un fichier corrompu.
    /// </summary>
    private static async Task TestJsonConfigurationStoreAsync()
    {
        string tempDir = Path.Combine(Path.GetTempPath(), $"RelaisOutlook_Test_{Guid.NewGuid():N}");
        string configPath = Path.Combine(tempDir, "config.json");
        try
        {
            JsonFileConfigurationStore store = new(configPath);
            AppConfiguration config = AppConfiguration.CreateDefault();
            Assert.Equal(0, config.Recipients.Count, "La configuration par défaut ne doit contenir aucun destinataire fictif.");

            config.DarkMode = true;
            config.Rules.PollingIntervalSec = 45;
            config.Rules.ExcludedDomains.Add("newsletter.test");

            await store.SaveAsync(config);
            Assert.True(File.Exists(configPath), "Le fichier config.json doit être créé.");

            AppConfiguration reloaded = await store.LoadAsync();
            Assert.True(reloaded.DarkMode, "Le thème sombre doit être persisté.");
            Assert.Equal(45, reloaded.Rules.PollingIntervalSec, "Intervalle persisté");
            Assert.Equal(1, reloaded.Rules.ExcludedDomains.Count, "Domaine exclu persisté");

            // Vérifie la récupération propre sur JSON invalide.
            await File.WriteAllTextAsync(configPath, "{ invalid json !!!");
            AppConfiguration recovered = await store.LoadAsync();
            Assert.Equal(0, recovered.Recipients.Count, "Reprise propre vierge sur JSON corrompu.");
            Assert.Equal(OutlookConstants.DefaultPollingIntervalSeconds, recovered.Rules.PollingIntervalSec, "Règles par défaut restaurées.");
        }
        finally
        {
            if (Directory.Exists(tempDir))
            {
                Directory.Delete(tempDir, recursive: true);
            }
        }
    }

    /// <summary>
    /// Vérifie l'activation et la désactivation du démarrage utilisateur sans droits administrateur dans un dossier Startup isolé.
    /// </summary>
    private static async Task TestNonAdminStartupServiceAsync()
    {
        string tempStartupDir = Path.Combine(Path.GetTempPath(), $"RelaisOutlook_Startup_{Guid.NewGuid():N}");
        try
        {
            WindowsUserStartupService service = new(@"C:\Users\Test\AppData\Local\RelaisOutlook\RelaisOutlook.exe", tempStartupDir);

            // Active via dossier Startup utilisateur uniquement (zéro admin, zéro écriture registre).
            OperationResult enableRes = await service.ConfigureStartupAsync(
                enabled: true,
                startMinimized: true,
                strategy: StartupRegistrationStrategy.UserStartupFolderOnly);

            Assert.True(enableRes.Ok, "Activation Startup sans admin");
            Assert.True(File.Exists(service.StartupLauncherPath), "Fichier lanceur Startup créé");

            string launcherContent = await File.ReadAllTextAsync(service.StartupLauncherPath);
            Assert.Contains(OutlookConstants.HiddenLaunchArgument, launcherContent, "Argument --hidden présent");

            // Désactive et vérifie la suppression propre.
            OperationResult disableRes = await service.ConfigureStartupAsync(
                enabled: false,
                startMinimized: true,
                strategy: StartupRegistrationStrategy.UserStartupFolderOnly);

            Assert.True(disableRes.Ok, "Désactivation Startup sans admin");
            Assert.False(File.Exists(service.StartupLauncherPath), "Fichier lanceur Startup supprimé");
        }
        finally
        {
            if (Directory.Exists(tempStartupDir))
            {
                Directory.Delete(tempStartupDir, recursive: true);
            }
        }
    }

    /// <summary>
    /// Vérifie la génération des scripts PowerShell, des scripts Batch sans admin et la validité de l'archive ZIP générée.
    /// </summary>
    private static Task TestScriptAndZipExportAsync()
    {
        PowerShellAndZipExportService exportService = new();
        AppConfiguration cfg = AppConfiguration.CreateDefault();
        cfg.Recipients.Add(new RecipientConfig
        {
            Id = "rec-test-1",
            Email = "relais@entreprise.fr",
            Label = "Boîte de secours",
            Enabled = true
        });
        cfg.Rules.LaunchAtStartup = true;
        cfg.Rules.ExcludedDomains.Add("pub.exemple.fr");

        List<PstArchiveFile> psts = new()
        {
            new() { FileName = "Archive2024.pst", FilePath = @"D:\Archives\Archive2024.pst" }
        };

        string ps1 = exportService.GenerateStandalonePowerShellScript(cfg.Recipients, cfg.Rules, psts);
        Assert.Contains("relais@entreprise.fr", ps1, "Destinataire injecté dans le PS1");
        Assert.Contains(@"D:\Archives\Archive2024.pst", ps1, "Chemin PST injecté dans le PS1");
        Assert.Contains("pub.exemple.fr", ps1, "Domaine exclu injecté dans le PS1");

        // Génère le ZIP en mémoire et vérifie qu'il est parfaitement lisible par System.IO.Compression.ZipArchive.
        IReadOnlyList<ExportBundleEntry> bundle = exportService.BuildWindowsAgentBundle(cfg.Recipients, cfg.Rules, psts, 47891);
        byte[] zipBytes = exportService.CreateZipArchiveBytes(bundle);
        Assert.True(zipBytes.Length > 100, "Archive ZIP non vide");

        using MemoryStream ms = new(zipBytes);
        using ZipArchive archive = new(ms, ZipArchiveMode.Read);
        Assert.Equal(bundle.Count, archive.Entries.Count, "Nombre d'entrées dans l'archive ZIP");
        Assert.True(archive.GetEntry("Activer-Demarrage-Windows.bat") is not null, "Présence du script Startup sans admin");

        return Task.CompletedTask;
    }

    /// <summary>
    /// Teste le coordinateur applicatif de bout en bout avec une doublure de test isolée en mémoire.
    /// </summary>
    private static async Task TestCoordinatorEndToEndAsync()
    {
        string tempDir = Path.Combine(Path.GetTempPath(), $"RelaisOutlook_Coord_{Guid.NewGuid():N}");
        string configPath = Path.Combine(tempDir, "config.json");
        string startupDir = Path.Combine(tempDir, "Startup");
        try
        {
            JsonFileConfigurationStore configStore = new(configPath);
            WindowsUserStartupService startupService = new(@"C:\Temp\RelaisOutlook.exe", startupDir);
            RecipientManagementService recipientService = new(configStore, startupService);
            InMemoryTestOutlookGateway testGateway = new(connected: true);

            using RelaisOutlookCoordinator coordinator = new(testGateway, configStore, recipientService);
            await coordinator.InitializeAsync();

            Assert.Equal(ConnectionMode.NativeWindowsCom, coordinator.EnvironmentInfo.Mode, "Mode connecté");
            Assert.True(coordinator.Stores.Count >= 2, "Magasins initiaux chargés");
            Assert.True(coordinator.Emails.Count >= 2, "Emails initiaux chargés");

            // Ajoute un destinataire actif (aucun destinataire par défaut en production).
            (EmailBatchValidationResult validation, _) = await coordinator.Recipients.AddRecipientsBatchAsync(
                coordinator.Configuration,
                "secours@entreprise.fr",
                "Boîte de secours");
            Assert.True(validation.IsSuccess, "Ajout destinataire réussi");

            // Monte un nouveau .pst avec auto-démontage après transfert.
            MountPstResult mountRes = await coordinator.MountPstFileAsync(new MountPstRequest
            {
                FileName = "Ancien2021.pst",
                FilePath = @"D:\Backups\Ancien2021.pst",
                SizeMB = 250,
                UnmountAfterForward = true
            });
            Assert.True(mountRes.Ok && mountRes.Store is not null, "Montage PST réussi");

            // Redirige tous les emails de ce .pst en lot et vérifie le démontage automatique final.
            List<string> pstEmailIds = mountRes.Emails.Select(static e => e.EntryId).ToList();
            OperationResult batchRes = await coordinator.ExecuteArchiveBatchAsync(new BatchForwardOptions
            {
                EntryIds = pstEmailIds,
                MarkAsRead = true,
                SkipAlreadyForwarded = true
            });
            Assert.True(batchRes.Ok, "Lot d'archives PST exécuté avec succès");
            Assert.False(
                coordinator.Configuration.PstFiles.Any(p => p.FileName == "Ancien2021.pst"),
                "Le fichier .pst configuré avec UnmountAfterForward doit être démonté automatiquement.");

            // Vérifie l'écoute temps réel et le traitement d'un nouvel email remonté par la passerelle.
            OperationResult startRes = await coordinator.StartListenerAsync();
            Assert.True(startRes.Ok && coordinator.IsListening, "Écoute activée");

            int transferredBefore = coordinator.Emails.Count(static e => e.Status == EmailTransferStatus.Forwarded);
            TaskCompletionSource<bool> processedTcs = new(TaskCreationOptions.RunContinuationsAsynchronously);
            coordinator.StateChanged += (_, _) =>
            {
                if (coordinator.Emails.Count(static e => e.Status == EmailTransferStatus.Forwarded) > transferredBefore)
                {
                    processedTcs.TrySetResult(true);
                }
            };

            testGateway.RaiseIncomingMail(new OutlookEmail
            {
                EntryId = "entry-live-001",
                StoreId = "store-primary",
                FolderId = "folder-inbox",
                FolderPath = @"Boîte principale\Boîte de réception",
                SenderName = "Client Test",
                SenderEmail = "client@partenaire.fr",
                Subject = "Commande urgente",
                Preview = "Bonjour, merci de traiter cette commande.",
                ReceivedAt = DateTimeOffset.UtcNow,
                Unread = true,
                MessageClass = OutlookConstants.StandardMailMessageClass,
                Status = EmailTransferStatus.Pending
            });

            Task completed = await Task.WhenAny(processedTcs.Task, Task.Delay(3000));
            Assert.True(completed == processedTcs.Task, "Le nouvel email entrant doit être automatiquement transféré.");

            await coordinator.StopListenerAsync();
            Assert.False(coordinator.IsListening, "Écoute arrêtée proprement");
        }
        finally
        {
            if (Directory.Exists(tempDir))
            {
                Directory.Delete(tempDir, recursive: true);
            }
        }
    }

    /// <summary>
    /// Vérifie qu'en l'absence d'Outlook COM, aucune donnée fictive n'est générée et les opérations échouent proprement.
    /// </summary>
    private static async Task TestCoordinatorDisconnectedAsync()
    {
        string tempDir = Path.Combine(Path.GetTempPath(), $"RelaisOutlook_Disconn_{Guid.NewGuid():N}");
        string configPath = Path.Combine(tempDir, "config.json");
        string startupDir = Path.Combine(tempDir, "Startup");
        try
        {
            JsonFileConfigurationStore configStore = new(configPath);
            WindowsUserStartupService startupService = new(@"C:\Temp\RelaisOutlook.exe", startupDir);
            RecipientManagementService recipientService = new(configStore, startupService);
            InMemoryTestOutlookGateway disconnectedGateway = new(connected: false);

            using RelaisOutlookCoordinator coordinator = new(disconnectedGateway, configStore, recipientService);
            await coordinator.InitializeAsync();

            Assert.Equal(ConnectionMode.Disconnected, coordinator.EnvironmentInfo.Mode, "Mode déconnecté attendu");
            Assert.Equal(0, coordinator.Stores.Count, "Aucun magasin fictif");
            Assert.Equal(0, coordinator.Emails.Count, "Aucun email fictif");
            Assert.Equal(0, coordinator.Configuration.PstFiles.Count, "Aucun fichier PST fictif");

            await coordinator.Recipients.AddRecipientsBatchAsync(coordinator.Configuration, "secours@entreprise.fr", "Secours");

            OperationResult listenRes = await coordinator.StartListenerAsync();
            Assert.False(listenRes.Ok, "Le démarrage de l'écoute doit échouer sans Outlook COM.");
            Assert.False(coordinator.IsListening, "L'écoute ne doit pas être marquée active.");

            OperationResult scanRes = await coordinator.ScanMailboxesAsync();
            Assert.False(scanRes.Ok, "Le scan doit échouer proprement sans Outlook COM.");

            MountPstResult mountRes = await coordinator.MountPstFileAsync(new MountPstRequest
            {
                FileName = "Test.pst",
                FilePath = @"D:\Test.pst"
            });
            Assert.False(mountRes.Ok, "Le montage PST doit échouer proprement sans Outlook COM.");
        }
        finally
        {
            if (Directory.Exists(tempDir))
            {
                Directory.Delete(tempDir, recursive: true);
            }
        }
    }

    /// <summary>
    /// Doublure déterministe en mémoire réservée exclusivement à la suite de tests unitaires.
    /// </summary>
    private sealed class InMemoryTestOutlookGateway : IOutlookGateway
    {
        private readonly bool _connected;
        public event EventHandler<OutlookEmail>? IncomingMailDetected;
        public event EventHandler<ListenerEventLog>? LogRecorded { add { } remove { } }

        public InMemoryTestOutlookGateway(bool connected)
        {
            _connected = connected;
        }

        public void RaiseIncomingMail(OutlookEmail email) => IncomingMailDetected?.Invoke(this, email);

        public Task<SystemEnvironmentInfo> DetectEnvironmentAsync(string? agentUrl = null, CancellationToken cancellationToken = default)
        {
            return Task.FromResult(_connected
                ? new SystemEnvironmentInfo
                {
                    PlatformLabel = "Windows 11",
                    OutlookVersion = "Outlook Desktop 16.0",
                    MapiProfile = "Outlook",
                    RuntimeVersion = ".NET 9 (Test)",
                    ComAvailable = true,
                    Mode = ConnectionMode.NativeWindowsCom
                }
                : new SystemEnvironmentInfo
                {
                    PlatformLabel = "Windows 11",
                    OutlookVersion = "Microsoft Outlook Classic non détecté",
                    MapiProfile = "Non connecté",
                    RuntimeVersion = ".NET 9 (Test)",
                    ComAvailable = false,
                    Mode = ConnectionMode.Disconnected
                });
        }

        public Task<ScanResult> ScanMailboxesAsync(CancellationToken cancellationToken = default)
        {
            if (!_connected)
            {
                throw new InvalidOperationException("Outlook non connecté.");
            }

            return Task.FromResult(BuildTestScan(archivesOnly: false));
        }

        public Task<ScanResult> ScanArchivesAsync(CancellationToken cancellationToken = default)
        {
            if (!_connected)
            {
                throw new InvalidOperationException("Outlook non connecté.");
            }

            return Task.FromResult(BuildTestScan(archivesOnly: true));
        }

        public Task<MountPstResult> MountPstFileAsync(MountPstRequest request, CancellationToken cancellationToken = default)
        {
            if (!_connected)
            {
                return Task.FromResult(new MountPstResult { Ok = false, Error = "Outlook non connecté." });
            }

            string storeId = $"store-pst-{Guid.NewGuid():N}";
            string folderId = $"folder-pst-{Guid.NewGuid():N}";

            return Task.FromResult(new MountPstResult
            {
                Ok = true,
                Store = new OutlookStore
                {
                    Id = storeId,
                    DisplayName = Path.GetFileNameWithoutExtension(request.FileName),
                    FilePath = request.FilePath,
                    StoreKind = StoreKind.Pst,
                    TotalItems = 1,
                    SizeMB = request.SizeMB
                },
                Folders = new List<OutlookFolder>
                {
                    new()
                    {
                        Id = folderId,
                        StoreId = storeId,
                        Name = "Archives",
                        FullPath = $"{request.FileName}\\Archives",
                        ItemCount = 1,
                        IsArchive = true
                    }
                },
                Emails = new List<OutlookEmail>
                {
                    new()
                    {
                        EntryId = $"pst-mail-{Guid.NewGuid():N}",
                        StoreId = storeId,
                        FolderId = folderId,
                        FolderPath = $"{request.FileName}\\Archives",
                        SenderName = "Archive Test",
                        SenderEmail = "archive@entreprise.fr",
                        Subject = "Facture archivée",
                        ReceivedAt = DateTimeOffset.UtcNow.AddDays(-30),
                        MessageClass = OutlookConstants.StandardMailMessageClass,
                        IsArchive = true,
                        IsPst = true,
                        Status = EmailTransferStatus.Pending
                    }
                }
            });
        }

        public Task<OperationResult> UnmountPstFileAsync(string storeId, CancellationToken cancellationToken = default)
            => Task.FromResult(_connected
                ? OperationResult.Success("Démonté en test.")
                : OperationResult.Failure("Outlook non connecté."));

        public Task<OperationResult> StartListenerAsync(IReadOnlyList<string> recipients, ForwardingRules rules, CancellationToken cancellationToken = default)
            => Task.FromResult(_connected
                ? OperationResult.Success("Écoute de test activée.")
                : OperationResult.Failure("Outlook non connecté."));

        public Task<OperationResult> StopListenerAsync(CancellationToken cancellationToken = default)
            => Task.FromResult(OperationResult.Success("Écoute de test arrêtée."));

        public Task<IReadOnlyList<ForwardEmailItemResult>> ForwardEmailsAsync(
            IReadOnlyList<string> entryIds,
            IReadOnlyList<string> recipients,
            bool markAsRead,
            bool tagForwardedCategory = true,
            CancellationToken cancellationToken = default)
            => Task.FromResult<IReadOnlyList<ForwardEmailItemResult>>(
                entryIds.Select(id => new ForwardEmailItemResult
                {
                    EntryId = id,
                    Ok = _connected,
                    Error = _connected ? null : "Outlook non connecté."
                }).ToList());

        public void Dispose() { }

        private static ScanResult BuildTestScan(bool archivesOnly)
        {
            List<OutlookStore> stores = new()
            {
                new() { Id = "store-archive", DisplayName = "Archives en ligne", StoreKind = StoreKind.Archive, TotalItems = 1 }
            };
            List<OutlookFolder> folders = new()
            {
                new() { Id = "folder-archive", StoreId = "store-archive", Name = "Archives 2024", FullPath = @"Archives en ligne\Archives 2024", ItemCount = 1, IsArchive = true }
            };
            List<OutlookEmail> emails = new()
            {
                new()
                {
                    EntryId = "entry-archive-1",
                    StoreId = "store-archive",
                    FolderId = "folder-archive",
                    FolderPath = @"Archives en ligne\Archives 2024",
                    SenderName = "Comptabilité",
                    SenderEmail = "compta@entreprise.fr",
                    Subject = "Bilan 2024",
                    ReceivedAt = DateTimeOffset.UtcNow.AddDays(-60),
                    MessageClass = OutlookConstants.StandardMailMessageClass,
                    IsArchive = true,
                    Status = EmailTransferStatus.Pending
                }
            };

            if (!archivesOnly)
            {
                stores.Insert(0, new OutlookStore { Id = "store-primary", DisplayName = "Boîte principale", StoreKind = StoreKind.Primary, TotalItems = 1 });
                folders.Insert(0, new OutlookFolder { Id = "folder-inbox", StoreId = "store-primary", Name = "Boîte de réception", FullPath = @"Boîte principale\Boîte de réception", ItemCount = 1 });
                emails.Insert(0, new OutlookEmail
                {
                    EntryId = "entry-inbox-1",
                    StoreId = "store-primary",
                    FolderId = "folder-inbox",
                    FolderPath = @"Boîte principale\Boîte de réception",
                    SenderName = "Direction",
                    SenderEmail = "direction@entreprise.fr",
                    Subject = "Note interne",
                    ReceivedAt = DateTimeOffset.UtcNow.AddHours(-2),
                    MessageClass = OutlookConstants.StandardMailMessageClass,
                    Status = EmailTransferStatus.Pending
                });
            }

            return new ScanResult { Stores = stores, Folders = folders, Emails = emails };
        }
    }
}
