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
using RelaisOutlook.Infrastructure.Network;
using RelaisOutlook.Infrastructure.Persistence;
using RelaisOutlook.Infrastructure.Security;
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
            ("Application — Comportement sécurisé en état déconnecté (sans Outlook COM)", TestCoordinatorDisconnectedAsync),
            ("Domaine — Sélection boîtes sources, presets SMTP et composition d'email extrait", TestSourceFilterAndEmailCompositionAsync),
            ("Infrastructure — Chiffrement local DPAPI Windows des secrets SMTP", TestDpapiSecretProtectorAsync),
            ("Application — Sélection des boîtes sources et compte expéditeur (DPAPI + persistance)", TestSourceMailboxAndSenderRelayAsync),
            ("Application — Conservation et persistance de la cause d'erreur sur échec de transfert", TestTransferErrorPersistenceAsync),
            ("Domaine — Construction MIME RFC 2822 (UTF-8, HTML, CID, pièces jointes) et Base64Url", TestRfc2822MimeBuilderAsync),
            ("Domaine — Validation OAuth navigateur et détection auto fournisseurs (Gmail, Hotmail, Yahoo, iCloud)", TestOAuthConfigAndProviderPresetsAsync),
            ("Application — Connexion OAuth navigateur (DPAPI), rafraîchissement silencieux et déconnexion", TestOAuthBrowserCoordinatorFlowAsync),
            ("Infrastructure — Normalisation code d'accès Gmail/Yahoo (espaces insécables U+00A0 et invisibles)", TestSmtpAppPasswordNormalizationAsync),
            ("Domaine — Pièce jointe 100 Mo exclue avec note (Nom/Type/Taille) et mise en forme HTML préservée", TestOversizedAttachmentNoteAndHtmlLayoutAsync),
            ("Domaine — Fractionnement optimal multi-pièces jointes ([1/N]..[N/N], max par email)", TestMultiAttachmentOptimalSplittingAsync),
            ("Domaine — Cas mixte (PowerPoint 100 Mo + 2 Word fractionnés) et détection des types de fichiers", TestMixedOversizedAndSplitAttachmentsAsync)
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
        private readonly string? _forcedForwardError;
        public int ForwardCallCount { get; private set; }
        public event EventHandler<OutlookEmail>? IncomingMailDetected;
        public event EventHandler<ListenerEventLog>? LogRecorded { add { } remove { } }

        public InMemoryTestOutlookGateway(bool connected, string? forcedForwardError = null)
        {
            _connected = connected;
            _forcedForwardError = forcedForwardError;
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

        public Task<OperationResult> StartListenerAsync(
            IReadOnlyList<string> recipients,
            ForwardingRules rules,
            SenderRelayConfig? senderRelay = null,
            CancellationToken cancellationToken = default)
            => Task.FromResult(_connected
                ? OperationResult.Success("Écoute de test activée.")
                : OperationResult.Failure("Outlook non connecté."));

        public Task<OperationResult> StopListenerAsync(CancellationToken cancellationToken = default)
            => Task.FromResult(OperationResult.Success("Écoute de test arrêtée."));

        public Task<IReadOnlyList<OutlookAccount>> GetAccountsAsync(CancellationToken cancellationToken = default)
            => Task.FromResult<IReadOnlyList<OutlookAccount>>(_connected
                ? new List<OutlookAccount>
                {
                    new() { DisplayName = "Boîte principale", SmtpAddress = "principal@entreprise.fr", AccountType = "Exchange" },
                    new() { DisplayName = "Compte secondaire", SmtpAddress = "relais@entreprise.fr", AccountType = "IMAP" }
                }
                : new List<OutlookAccount>());

        public Task<IReadOnlyList<ForwardEmailItemResult>> ForwardEmailsAsync(
            IReadOnlyList<string> entryIds,
            IReadOnlyList<string> recipients,
            bool markAsRead,
            bool tagForwardedCategory = true,
            SenderRelayConfig? senderRelay = null,
            CancellationToken cancellationToken = default)
        {
            ForwardCallCount++;
            return Task.FromResult<IReadOnlyList<ForwardEmailItemResult>>(
                entryIds.Select(id => new ForwardEmailItemResult
                {
                    EntryId = id,
                    Ok = _connected && _forcedForwardError is null,
                    Error = !_connected ? "Outlook non connecté." : _forcedForwardError
                }).ToList());
        }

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
                stores.Insert(0, new OutlookStore { Id = "store-secondary", DisplayName = "support@entreprise.fr", StoreKind = StoreKind.Primary, TotalItems = 2 });
                stores.Insert(0, new OutlookStore { Id = "store-primary", DisplayName = "Boîte principale", StoreKind = StoreKind.Primary, IsDefault = true, TotalItems = 1 });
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

            return new ScanResult
            {
                Stores = stores,
                Folders = folders,
                Emails = emails,
                Accounts = archivesOnly ? new List<OutlookAccount>() : new List<OutlookAccount>
                {
                    new() { DisplayName = "Boîte principale", SmtpAddress = "principal@entreprise.fr", AccountType = "Exchange" },
                    new() { DisplayName = "Compte relais", SmtpAddress = "relais@entreprise.fr", AccountType = "IMAP" }
                }
            };
        }
    }

    /// <summary>
    /// Vérifie la sélection des boîtes sources, la détection automatique de presets SMTP et la reconstruction d'emails extraits.
    /// </summary>
    private static Task TestSourceFilterAndEmailCompositionAsync()
    {
        // Vérifie le filtrage des StoreID sources.
        ForwardingRules rules = new();
        Assert.True(rules.IsStoreMonitored("store-a"), "Par défaut toutes les boîtes sont surveillées.");

        rules.FilterSourceMailboxes = true;
        rules.SelectedSourceStoreIds.Add("store-b");
        Assert.False(rules.IsStoreMonitored("store-a"), "Une boîte non cochée doit être ignorée.");
        Assert.True(rules.IsStoreMonitored("store-b"), "Une boîte cochée doit être surveillée.");

        // Vérifie les presets SMTP automatiques.
        SmtpProviderPreset? gmail = SenderRelayConfig.TrySuggestSmtpPreset("mon.relais@gmail.com");
        Assert.True(gmail is { Host: "smtp.gmail.com", Port: 587, UseSsl: true }, "Preset Gmail attendu");

        SmtpProviderPreset? m365 = SenderRelayConfig.TrySuggestSmtpPreset("user@contoso.onmicrosoft.com");
        Assert.True(m365 is { Host: "smtp.office365.com", Port: 587, UseSsl: true }, "Preset Microsoft 365 attendu");

        // Vérifie la validation de SenderRelayConfig.
        SenderRelayConfig invalidSmtp = new() { Mode = SenderRelayMode.ExternalSmtpAccount, SmtpFromEmail = "invalide" };
        Assert.False(invalidSmtp.IsValidForSending(out _), "Email SMTP invalide doit échouer.");

        // Vérifie la reconstruction d'objet, HTML et texte brut d'un email extrait.
        Assert.Equal("TR: Facture Mars", ExtractedEmailComposer.BuildForwardedSubject("Facture Mars"), "Préfixe TR:");
        Assert.Equal("TR: Facture Mars", ExtractedEmailComposer.BuildForwardedSubject("TR: Facture Mars"), "Pas de double TR:");
        Assert.Equal("application/pdf", ExtractedEmailComposer.GuessMimeType("facture.pdf"), "MIME PDF");

        ExtractedEmailContent extracted = new()
        {
            Subject = "Rapport",
            SenderName = "Alice",
            SenderEmail = "alice@client.fr",
            OriginalTo = "moi@societe.fr",
            ReceivedAt = DateTimeOffset.UtcNow,
            IsHtml = true,
            HtmlBody = "<html><body><p>Contenu fidèle</p></body></html>",
            TextBody = "Contenu fidèle"
        };
        string htmlOut = ExtractedEmailComposer.BuildForwardedHtmlBody(extracted);
        Assert.Contains("alice@client.fr", htmlOut, "Expéditeur d'origine présent dans l'en-tête HTML");
        Assert.Contains("<p>Contenu fidèle</p>", htmlOut, "Corps HTML d'origine préservé");

        return Task.CompletedTask;
    }

    /// <summary>
    /// Vérifie le chiffrement et déchiffrement local DPAPI Windows sans jamais stocker le mot de passe en clair.
    /// </summary>
    private static Task TestDpapiSecretProtectorAsync()
    {
        WindowsDpapiSecretProtector protector = new();
        const string secret = "MonMotDePasseApp!2026";

        string cipher = protector.Protect(secret);
        Assert.True(cipher.StartsWith("dpapi:", StringComparison.Ordinal) || cipher.StartsWith("b64:", StringComparison.Ordinal), "Préfixe de chiffrement attendu");
        Assert.False(cipher.Contains(secret, StringComparison.Ordinal), "Le mot de passe en clair ne doit jamais apparaître dans la valeur chiffrée.");

        string decrypted = protector.Unprotect(cipher);
        Assert.Equal(secret, decrypted, "Déchiffrement DPAPI identique au secret initial");

        return Task.CompletedTask;
    }

    /// <summary>
    /// Vérifie la sélection des boîtes sources et l'enregistrement chiffré du compte expéditeur dans le coordinateur.
    /// </summary>
    private static async Task TestSourceMailboxAndSenderRelayAsync()
    {
        string tempDir = Path.Combine(Path.GetTempPath(), $"RelaisOutlook_Relay_{Guid.NewGuid():N}");
        string configPath = Path.Combine(tempDir, "config.json");
        string startupDir = Path.Combine(tempDir, "Startup");
        try
        {
            JsonFileConfigurationStore configStore = new(configPath);
            WindowsUserStartupService startupService = new(@"C:\Temp\RelaisOutlook.exe", startupDir);
            RecipientManagementService recipientService = new(configStore, startupService);
            WindowsDpapiSecretProtector protector = new();
            InMemoryTestOutlookGateway gateway = new(connected: true);

            using RelaisOutlookCoordinator coordinator = new(gateway, configStore, recipientService, smtpRelayService: null, secretProtector: protector);
            await coordinator.InitializeAsync();

            Assert.Equal(2, coordinator.GetActiveSourceMailboxes().Count, "Deux boîtes sources détectées");
            Assert.Equal(2, coordinator.Accounts.Count, "Deux comptes Outlook détectés");

            // Désactive uniquement la boîte secondaire.
            await coordinator.SetSourceMailboxMonitoredAsync("store-secondary", false);
            Assert.True(coordinator.Configuration.Rules.FilterSourceMailboxes, "Filtrage activé");
            Assert.True(coordinator.Configuration.Rules.IsStoreMonitored("store-primary"), "Boîte principale toujours active");
            Assert.False(coordinator.Configuration.Rules.IsStoreMonitored("store-secondary"), "Boîte secondaire désactivée");

            // Si toutes les boîtes sont décochées, le démarrage de l'écoute doit être refusé proprement.
            await coordinator.Recipients.AddRecipientsBatchAsync(coordinator.Configuration, "cible@domaine.fr", "Cible");
            await coordinator.SetSourceMailboxMonitoredAsync("store-primary", false);
            OperationResult blockedStart = await coordinator.StartListenerAsync();
            Assert.False(blockedStart.Ok, "L'écoute ne doit pas démarrer si aucune boîte source n'est sélectionnée.");

            // Réactive toutes les boîtes et enregistre un compte expéditeur SMTP externe (mot de passe chiffré DPAPI).
            await coordinator.MonitorAllSourceMailboxesAsync();
            OperationResult saveSmtp = await coordinator.SaveSenderRelayConfigAsync(
                new SenderRelayConfig
                {
                    Mode = SenderRelayMode.ExternalSmtpAccount,
                    SmtpFromEmail = "relais@gmail.com",
                    SmtpHost = "smtp.gmail.com",
                    SmtpPort = 587,
                    SmtpUseSsl = true
                },
                newPlainTextSmtpPassword: "app-password-secret");
            Assert.True(saveSmtp.Ok, "Enregistrement SMTP réussi");

            // Recharge config.json depuis le disque pour vérifier la persistance et l'absence de mot de passe en clair.
            string rawJson = await File.ReadAllTextAsync(configPath);
            Assert.False(rawJson.Contains("app-password-secret", StringComparison.Ordinal), "Le fichier config.json ne doit jamais contenir le mot de passe en clair.");

            AppConfiguration reloaded = await configStore.LoadAsync();
            Assert.Equal(SenderRelayMode.ExternalSmtpAccount, reloaded.SenderRelay.Mode, "Mode SMTP persisté");
            Assert.Equal("app-password-secret", protector.Unprotect(reloaded.SenderRelay.SmtpPasswordProtected), "Mot de passe déchiffré intact après rechargement");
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
    /// Vérifie qu'un échec de transfert conserve la cause d'erreur exacte dans TransferHistory sans double tentative.
    /// </summary>
    private static async Task TestTransferErrorPersistenceAsync()
    {
        string tempDir = Path.Combine(Path.GetTempPath(), $"RelaisOutlook_Err_{Guid.NewGuid():N}");
        string configPath = Path.Combine(tempDir, "config.json");
        string startupDir = Path.Combine(tempDir, "Startup");
        try
        {
            const string expectedError = "Taille de pièce jointe dépassée (552 Message size exceeds limit).";
            JsonFileConfigurationStore configStore = new(configPath);
            WindowsUserStartupService startupService = new(@"C:\Temp\RelaisOutlook.exe", startupDir);
            RecipientManagementService recipientService = new(configStore, startupService);
            InMemoryTestOutlookGateway failingGateway = new(connected: true, forcedForwardError: expectedError);

            using RelaisOutlookCoordinator coordinator = new(failingGateway, configStore, recipientService);
            await coordinator.InitializeAsync();
            await coordinator.Recipients.AddRecipientsBatchAsync(coordinator.Configuration, "cible@domaine.fr", "Cible");

            // Test 1 : échec d'un transfert manuel -> persisté avec la cause exacte.
            OperationResult forwardRes = await coordinator.ForwardSingleEmailAsync("entry-inbox-1");
            Assert.False(forwardRes.Ok, "Le transfert doit échouer.");

            OutlookEmail? errored = coordinator.Emails.FirstOrDefault(e => e.EntryId == "entry-inbox-1");
            Assert.True(errored is { Status: EmailTransferStatus.Error }, "Statut Erreur attendu");
            Assert.Equal(expectedError, errored!.ErrorMessage ?? string.Empty, "Cause exacte conservée");

            AppConfiguration reloaded = await configStore.LoadAsync();
            Assert.True(
                reloaded.TransferHistory.Any(h => h.EntryId == "entry-inbox-1" && h.Status == EmailTransferStatus.Error && h.ErrorMessage == expectedError),
                "L'erreur doit être persistée dans TransferHistory pour rester visible au redémarrage.");

            // Test 2 : un email déjà en Erreur remonté par la passerelle temps réel ne doit pas être retenté une seconde fois.
            int callsBefore = failingGateway.ForwardCallCount;
            await coordinator.StartListenerAsync();
            TaskCompletionSource<bool> errTcs = new(TaskCreationOptions.RunContinuationsAsynchronously);
            coordinator.StateChanged += (_, _) =>
            {
                if (coordinator.Emails.Any(e => e.EntryId == "entry-live-err" && e.Status == EmailTransferStatus.Error))
                {
                    errTcs.TrySetResult(true);
                }
            };

            failingGateway.RaiseIncomingMail(new OutlookEmail
            {
                EntryId = "entry-live-err",
                Subject = "Gros dossier PDF",
                SenderEmail = "client@test.fr",
                Status = EmailTransferStatus.Error,
                ErrorMessage = expectedError
            });

            Task done = await Task.WhenAny(errTcs.Task, Task.Delay(3000));
            Assert.True(done == errTcs.Task, "L'email temps réel en erreur doit être enregistré.");
            Assert.Equal(callsBefore, failingGateway.ForwardCallCount, "Ne doit pas retenter un email déjà marqué en erreur par la passerelle.");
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
    /// Vérifie la construction MIME RFC 2822 complète (en-têtes UTF-8, texte + HTML, image CID, pièce jointe) et l'encodage Base64Url.
    /// </summary>
    private static Task TestRfc2822MimeBuilderAsync()
    {
        ExtractedEmailContent email = new()
        {
            Subject = "Facture été 2026 — Café",
            SenderName = "Élise Martin",
            SenderEmail = "elise@client.fr",
            OriginalTo = "moi@societe.fr",
            ReceivedAt = DateTimeOffset.UtcNow,
            IsHtml = true,
            HtmlBody = "<html><body><p>Bonjour</p><img src=\"cid:logo01\"/></body></html>",
            TextBody = "Bonjour",
            Attachments = new List<ExtractedAttachment>
            {
                new()
                {
                    FileName = "logo.png",
                    ContentType = "image/png",
                    IsInline = true,
                    ContentId = "logo01",
                    ContentBytes = new byte[] { 137, 80, 78, 71, 13, 10, 26, 10 }
                },
                new()
                {
                    FileName = "Devis final.pdf",
                    ContentType = "application/pdf",
                    IsInline = false,
                    ContentBytes = System.Text.Encoding.UTF8.GetBytes("%PDF-1.4 test")
                }
            }
        };

        string rawMime = Rfc2822MimeBuilder.BuildRawMimeMessage(
            email,
            "mon.relais@gmail.com",
            "Relais Messagerie",
            new[] { "dest1@domaine.fr", "dest2@domaine.fr" },
            includeAttachments: true);

        Assert.Contains("From: Relais Messagerie <mon.relais@gmail.com>", rawMime, "En-tête From");
        Assert.Contains("To: dest1@domaine.fr, dest2@domaine.fr", rawMime, "En-tête To");
        Assert.Contains("Reply-To: =?UTF-8?B?", rawMime, "En-tête Reply-To encodé UTF-8");
        Assert.Contains("Subject: =?UTF-8?B?", rawMime, "Objet UTF-8 encodé RFC 2047");
        Assert.Contains("Content-ID: <logo01>", rawMime, "Image intégrée CID présente");
        Assert.Contains("Content-Disposition: attachment; filename=\"Devis final.pdf\"", rawMime, "Pièce jointe présente");

        string base64Url = Rfc2822MimeBuilder.BuildBase64UrlMime(
            email,
            "mon.relais@gmail.com",
            "Relais Messagerie",
            new[] { "dest1@domaine.fr" });

        Assert.True(base64Url.Length > 100, "MIME Base64Url non vide");
        Assert.False(base64Url.Contains('+', StringComparison.Ordinal), "Base64Url ne doit contenir aucun '+'");
        Assert.False(base64Url.Contains('/', StringComparison.Ordinal), "Base64Url ne doit contenir aucun '/'");
        Assert.False(base64Url.Contains('=', StringComparison.Ordinal), "Base64Url ne doit contenir aucun '='");

        return Task.CompletedTask;
    }

    /// <summary>
    /// Vérifie la validation OAuth 2.0 navigateur et la détection automatique des presets fournisseurs (OAuth recommandé + liens 2FA).
    /// </summary>
    private static Task TestOAuthConfigAndProviderPresetsAsync()
    {
        SmtpProviderPreset? gmail = SenderRelayConfig.TrySuggestSmtpPreset("utilisateur@gmail.com");
        Assert.True(
            gmail is { Host: "smtp.gmail.com", Port: 587, UseSsl: true, RecommendedOAuthProvider: null }
            && !string.IsNullOrWhiteSpace(gmail.AppPasswordHelpUrl)
            && !string.IsNullOrWhiteSpace(gmail.AppPasswordInstructions),
            "Gmail doit auto-configurer SMTP + fournir le guide permanent Mot de passe d'application (sans rediriger vers Google Cloud Console).");

        SmtpProviderPreset? hotmail = SenderRelayConfig.TrySuggestSmtpPreset("perso@hotmail.fr");
        Assert.True(hotmail is { RecommendedOAuthProvider: OAuthMailProvider.Microsoft, Host: "smtp-mail.outlook.com" }, "Hotmail doit recommander OAuth Microsoft.");

        SmtpProviderPreset? yahoo = SenderRelayConfig.TrySuggestSmtpPreset("jean@yahoo.fr");
        Assert.True(yahoo is { Host: "smtp.mail.yahoo.com", Port: 587, UseSsl: true, RecommendedOAuthProvider: null }, "Yahoo doit auto-configurer SMTP.");
        Assert.True(!string.IsNullOrWhiteSpace(yahoo!.AppPasswordHelpUrl), "Yahoo doit fournir le lien d'aide Mot de passe d'application.");

        SmtpProviderPreset? icloud = SenderRelayConfig.TrySuggestSmtpPreset("marie@icloud.com");
        Assert.True(icloud is { Host: "smtp.mail.me.com", Port: 587, UseSsl: true } && !string.IsNullOrWhiteSpace(icloud.AppPasswordHelpUrl), "iCloud doit auto-configurer SMTP + lien 2FA.");

        // Validation OAuth déconnecté vs connecté.
        SenderRelayConfig oauthDisconnected = new() { Mode = SenderRelayMode.OAuthBrowserAccount };
        Assert.False(oauthDisconnected.IsValidForSending(out _), "Un compte OAuth non connecté doit être refusé.");

        SenderRelayConfig oauthConnected = new()
        {
            Mode = SenderRelayMode.OAuthBrowserAccount,
            OAuthProvider = OAuthMailProvider.Microsoft,
            OAuthClientId = "11111111-2222-3333-4444-555555555555",
            OAuthConnectedEmail = "relais@outlook.fr",
            OAuthRefreshTokenProtected = "dpapi:xyz"
        };
        Assert.True(oauthConnected.IsOAuthConnected, "Session OAuth marquée connectée");
        Assert.True(oauthConnected.IsValidForSending(out _), "Session OAuth valide pour envoi");

        return Task.CompletedTask;
    }

    /// <summary>
    /// Vérifie le cycle complet OAuth navigateur dans le coordinateur : connexion DPAPI, rafraîchissement silencieux persisté et déconnexion.
    /// </summary>
    private static async Task TestOAuthBrowserCoordinatorFlowAsync()
    {
        string tempDir = Path.Combine(Path.GetTempPath(), $"RelaisOutlook_OAuth_{Guid.NewGuid():N}");
        string configPath = Path.Combine(tempDir, "config.json");
        string startupDir = Path.Combine(tempDir, "Startup");
        try
        {
            JsonFileConfigurationStore configStore = new(configPath);
            WindowsUserStartupService startupService = new(@"C:\Temp\RelaisOutlook.exe", startupDir);
            RecipientManagementService recipientService = new(configStore, startupService);
            WindowsDpapiSecretProtector protector = new();
            InMemoryTestOutlookGateway gateway = new(connected: true);
            InMemoryTestOAuthRelayService fakeOAuth = new(protector);

            using RelaisOutlookCoordinator coordinator = new(
                gateway,
                configStore,
                recipientService,
                smtpRelayService: null,
                secretProtector: protector,
                oauthRelayService: fakeOAuth);

            await coordinator.InitializeAsync();
            await coordinator.Recipients.AddRecipientsBatchAsync(coordinator.Configuration, "cible@domaine.fr", "Cible");

            // 1. Connexion navigateur Microsoft -> sauvegarde mode OAuth + jetons chiffrés DPAPI.
            OAuthSignInResult signIn = await coordinator.ConnectOAuthBrowserSenderAsync(
                OAuthMailProvider.Microsoft,
                clientId: "client-id-test-001",
                newPlainTextClientSecret: null,
                tenantId: "common",
                loginHintEmail: "expediteur@outlook.fr");

            Assert.True(signIn.Ok, "Connexion OAuth réussie");
            Assert.Equal(SenderRelayMode.OAuthBrowserAccount, coordinator.Configuration.SenderRelay.Mode, "Mode basculé en OAuth");
            Assert.Equal("expediteur@outlook.fr", coordinator.Configuration.SenderRelay.OAuthConnectedEmail, "Email connecté persisté");

            string rawJson = await File.ReadAllTextAsync(configPath);
            Assert.False(rawJson.Contains("secret-access-token-1", StringComparison.Ordinal), "Aucun jeton d'accès en clair dans config.json");
            Assert.False(rawJson.Contains("secret-refresh-token-1", StringComparison.Ordinal), "Aucun jeton refresh en clair dans config.json");

            // 2. Test d'envoi OAuth -> déclenche un rafraîchissement silencieux de jeton et sa persistance sur disque.
            OperationResult testRes = await coordinator.TestOAuthSenderAsync();
            Assert.True(testRes.Ok, "Test OAuth réussi");
            await Task.Delay(150);

            AppConfiguration reloadedAfterRefresh = await configStore.LoadAsync();
            Assert.Equal(
                "secret-access-token-2",
                protector.Unprotect(reloadedAfterRefresh.SenderRelay.OAuthAccessTokenProtected),
                "Jeton rafraîchi silencieusement persisté sur disque");

            // 3. Déconnexion -> efface les jetons et rebascule sur le mode Automatique.
            OperationResult disconnectRes = await coordinator.DisconnectOAuthSenderAsync();
            Assert.True(disconnectRes.Ok, "Déconnexion OAuth réussie");
            Assert.Equal(SenderRelayMode.AutoOriginAccount, coordinator.Configuration.SenderRelay.Mode, "Retour mode Automatique");
            Assert.False(coordinator.Configuration.SenderRelay.IsOAuthConnected, "Jetons effacés");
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
    /// Doublure déterministe en mémoire du service OAuth navigateur réservée aux tests unitaires.
    /// </summary>
    private sealed class InMemoryTestOAuthRelayService : IOAuthBrowserRelayService
    {
        private readonly ISecretProtector _protector;
        public event EventHandler<SenderRelayConfig>? TokensRefreshed;

        public InMemoryTestOAuthRelayService(ISecretProtector protector) => _protector = protector;

        public OAuthDefaultClientConfig LoadBundledDefaults() => new();

        public Task<OAuthSignInResult> SignInInBrowserAsync(
            OAuthMailProvider provider,
            string clientId,
            string? clientSecret,
            string? tenantId,
            string? loginHintEmail = null,
            CancellationToken cancellationToken = default)
        {
            return Task.FromResult(new OAuthSignInResult
            {
                Ok = true,
                Provider = provider,
                ConnectedEmail = string.IsNullOrWhiteSpace(loginHintEmail) ? "compte@outlook.fr" : loginHintEmail,
                ConnectedName = "Compte Test",
                ClientId = clientId,
                ClientSecretProtected = string.IsNullOrWhiteSpace(clientSecret) ? string.Empty : _protector.Protect(clientSecret),
                TenantId = string.IsNullOrWhiteSpace(tenantId) ? "common" : tenantId,
                AccessTokenProtected = _protector.Protect("secret-access-token-1"),
                RefreshTokenProtected = _protector.Protect("secret-refresh-token-1"),
                ExpiresAt = DateTimeOffset.UtcNow.AddHours(1),
                Message = "Compte connecté en test."
            });
        }

        public Task<OperationResult> SendExtractedEmailAsync(
            ExtractedEmailContent email,
            SenderRelayConfig senderConfig,
            IReadOnlyList<string> recipients,
            bool includeAttachments = true,
            CancellationToken cancellationToken = default)
        {
            // Simule un rafraîchissement silencieux de jeton lors de l'envoi.
            SenderRelayConfig rotated = senderConfig.Clone();
            rotated.OAuthAccessTokenProtected = _protector.Protect("secret-access-token-2");
            rotated.OAuthTokenExpiresAt = DateTimeOffset.UtcNow.AddHours(2);
            TokensRefreshed?.Invoke(this, rotated);
            return Task.FromResult(OperationResult.Success("Envoyé en test OAuth."));
        }

        public Task<OperationResult> TestConnectionAsync(
            SenderRelayConfig senderConfig,
            string testRecipientEmail,
            CancellationToken cancellationToken = default)
        {
            return SendExtractedEmailAsync(new ExtractedEmailContent { Subject = "Test" }, senderConfig, new[] { testRecipientEmail }, false, cancellationToken);
        }
    }

    /// <summary>
    /// Vérifie le nettoyage automatique des espaces classiques, insécables (U+00A0) et invisibles dans les codes 16 lettres Gmail/Yahoo.
    /// </summary>
    private static Task TestSmtpAppPasswordNormalizationAsync()
    {
        // Google copie souvent des espaces classiques ou insécables (\u00A0) entre les 4 blocs de 4 lettres.
        string withSpaces = "abcd efgh ijkl mnop";
        string withNbsp = "abcd\u00A0efgh\u00A0ijkl\u00A0mnop\u200B";
        Assert.Equal("abcdefghijklmnop", SmtpEmailRelayService.NormalizeAppPasswordIfNeeded("smtp.gmail.com", withSpaces), "Nettoyage espaces classiques Gmail");
        Assert.Equal("abcdefghijklmnop", SmtpEmailRelayService.NormalizeAppPasswordIfNeeded("smtp.gmail.com", withNbsp), "Nettoyage espaces insécables U+00A0 Gmail");
        Assert.Equal("abcdefghijklmnop", SmtpEmailRelayService.NormalizeAppPasswordIfNeeded("smtp.mail.yahoo.com", withNbsp), "Nettoyage espaces insécables Yahoo");

        // Un mot de passe normal (ex. OVH ou mot de passe avec chiffres/symboles) ne doit jamais être altéré.
        const string normalPwd = "Mon MotDePasse! 2026";
        Assert.Equal(normalPwd, SmtpEmailRelayService.NormalizeAppPasswordIfNeeded("ssl0.ovh.net", normalPwd), "Mot de passe OVH préservé tel quel");
        Assert.Equal(normalPwd, SmtpEmailRelayService.NormalizeAppPasswordIfNeeded("smtp.gmail.com", normalPwd), "Mot de passe non-16-lettres préservé tel quel");

        return Task.CompletedTask;
    }

    /// <summary>
    /// Vérifie qu'une pièce jointe de 100 Mo est exclue avec note explicative (Nom, Type, Taille)
    /// tout en préservant intégralement la mise en forme HTML (couleurs, gras, italique, CSS, image CID).
    /// </summary>
    private static Task TestOversizedAttachmentNoteAndHtmlLayoutAsync()
    {
        const long hundredMiB = 100L * 1024L * 1024L;
        ExtractedEmailContent email = new()
        {
            Subject = "Bilan annuel",
            SenderName = "Direction",
            SenderEmail = "direction@societe.fr",
            OriginalTo = "moi@societe.fr",
            ReceivedAt = DateTimeOffset.UtcNow,
            IsHtml = true,
            TextBody = "Bonjour, voici le bilan.",
            HtmlBody =
                "<html><head><style>.accent{color:#B91C1C;font-weight:bold;}</style></head>" +
                "<body><p class=\"accent\">Important</p>" +
                "<p><span style=\"color:#0066CC\"><b>Texte gras bleu</b></span> et <i>texte italique</i></p>" +
                "<img src=\"cid:logo01\"/></body></html>",
            Attachments = new List<ExtractedAttachment>
            {
                new()
                {
                    FileName = "logo.png",
                    ContentType = "image/png",
                    IsInline = true,
                    ContentId = "logo01",
                    ContentBytes = new byte[] { 137, 80, 78, 71, 13, 10, 26, 10 },
                    SizeBytes = 8
                },
                new()
                {
                    FileName = "Rapport_Annuel.pdf",
                    ContentType = "application/pdf",
                    IsInline = false,
                    ContentBytes = Array.Empty<byte>(),
                    SizeBytes = hundredMiB,
                    SkippedDuringExtractionForSize = true
                }
            }
        };

        SenderRelayConfig gmailCfg = new()
        {
            Mode = SenderRelayMode.ExternalSmtpAccount,
            SmtpFromEmail = "relais@gmail.com",
            SmtpHost = "smtp.gmail.com",
            SmtpPort = 587
        };

        ProviderSizeLimit gmailLimit = AttachmentDeliveryPlanner.ResolveSizeLimit(gmailCfg);
        IReadOnlyList<PlannedEmailDelivery> plan = AttachmentDeliveryPlanner.PlanDelivery(email, gmailLimit, includeAttachments: true);

        Assert.Equal(1, plan.Count, "Un seul email doit être envoyé");
        Assert.Equal("TR: Bilan annuel", plan[0].Subject, "Pas de compteur si un seul email");
        Assert.Equal(1, plan[0].EmailPart.Attachments.Count, "Seule l'image inline CID doit rester attachée");
        Assert.True(plan[0].EmailPart.Attachments[0].IsInline, "L'image inline HTML est préservée");
        Assert.True(plan[0].Annotation is { OversizedAttachments.Count: 1 }, "Annotation de pièce jointe trop lourde présente");

        string htmlOut = ExtractedEmailComposer.BuildForwardedHtmlBody(plan[0].EmailPart, plan[0].Annotation);
        Assert.Contains("La pièce jointe se composant du fichier <strong>Rapport_Annuel.pdf</strong> dont le type est <strong>PDF</strong> (100,0 Mo) n'a pas pu être livrée à cause de sa taille", htmlOut, "Note Relais Outlook conforme");
        Assert.Contains(".accent{color:#B91C1C;font-weight:bold;}", htmlOut, "CSS <style> d'origine conservé");
        Assert.Contains("style=\"color:#0066CC\"", htmlOut, "Couleur inline conservée");
        Assert.Contains("<b>Texte gras bleu</b>", htmlOut, "Gras conservé");
        Assert.Contains("<i>texte italique</i>", htmlOut, "Italique conservé");

        string plainOut = ExtractedEmailComposer.BuildForwardedPlainTextBody(plan[0].EmailPart, plan[0].Annotation);
        Assert.Contains("Rapport_Annuel.pdf", plainOut, "Nom du fichier présent en texte brut");
        Assert.Contains("PDF", plainOut, "Type présent en texte brut");

        return Task.CompletedTask;
    }

    /// <summary>
    /// Vérifie le fractionnement optimal (Best-Fit Decreasing) de plusieurs pièces jointes dont la somme dépasse
    /// la limite Gmail (25 Mo) mais dont chaque fichier peut être envoyé individuellement : objet + compteur dès 1.
    /// </summary>
    private static Task TestMultiAttachmentOptimalSplittingAsync()
    {
        // 4 fichiers : 11 Mo + 11 Mo + 4 Mo + 4 Mo (total 30 Mo > 25 Mo Gmail).
        // Regroupement optimal : [11 Mo + 4 Mo] (~20,6 Mo encodés) et [11 Mo + 4 Mo] (~20,6 Mo encodés) => 2 emails seulement !
        static ExtractedAttachment MakeFile(string name, int megaBytes) => new()
        {
            FileName = name,
            ContentType = ExtractedEmailComposer.GuessMimeType(name),
            ContentBytes = new byte[megaBytes * 1024 * 1024],
            SizeBytes = megaBytes * 1024L * 1024L
        };

        ExtractedEmailContent email = new()
        {
            Subject = "Dossier projet",
            SenderEmail = "client@test.fr",
            ReceivedAt = DateTimeOffset.UtcNow,
            IsHtml = true,
            HtmlBody = "<html><body><p><b>Ci-joint les 4 documents.</b></p></body></html>",
            TextBody = "Ci-joint les 4 documents.",
            Attachments = new List<ExtractedAttachment>
            {
                MakeFile("LotA_11Mo.pdf", 11),
                MakeFile("LotB_11Mo.pdf", 11),
                MakeFile("Annexe1_4Mo.docx", 4),
                MakeFile("Annexe2_4Mo.xlsx", 4)
            }
        };

        ProviderSizeLimit gmailLimit = new(24L * 1024L * 1024L, 25, "Google Gmail");
        IReadOnlyList<PlannedEmailDelivery> plan = AttachmentDeliveryPlanner.PlanDelivery(email, gmailLimit, includeAttachments: true);

        Assert.Equal(2, plan.Count, "Best-Fit Decreasing doit regrouper en 2 emails au lieu de 3");
        Assert.Equal("TR: Dossier projet [1/2]", plan[0].Subject, "Objet partie 1 commençant par 1");
        Assert.Equal("TR: Dossier projet [2/2]", plan[1].Subject, "Objet partie 2");
        Assert.Equal(2, plan[0].EmailPart.Attachments.Count, "Maximum de 2 pièces jointes dans la partie 1");
        Assert.Equal(2, plan[1].EmailPart.Attachments.Count, "Maximum de 2 pièces jointes dans la partie 2");

        int totalDelivered = plan.Sum(static p => p.EmailPart.Attachments.Count);
        Assert.Equal(4, totalDelivered, "Les 4 pièces jointes doivent toutes être livrées");
        Assert.Contains("Partie 1 / 2", ExtractedEmailComposer.BuildForwardedHtmlBody(plan[0].EmailPart, plan[0].Annotation), "Bandeau fractionné partie 1");
        Assert.Contains("<b>Ci-joint les 4 documents.</b>", ExtractedEmailComposer.BuildForwardedHtmlBody(plan[1].EmailPart, plan[1].Annotation), "Mise en forme conservée dans chaque partie");

        return Task.CompletedTask;
    }

    /// <summary>
    /// Vérifie le cas mixte (1 PowerPoint 100 Mo exclu + 2 documents Word fractionnés) ainsi que les libellés de types de fichiers.
    /// </summary>
    private static Task TestMixedOversizedAndSplitAttachmentsAsync()
    {
        Assert.Equal("PDF", ExtractedEmailComposer.DescribeFileType("facture.pdf"), "Type PDF");
        Assert.Equal("Word", ExtractedEmailComposer.DescribeFileType("contrat.docx"), "Type Word");
        Assert.Equal("PowerPoint", ExtractedEmailComposer.DescribeFileType("slides.pptx"), "Type PowerPoint");
        Assert.Equal("Excel", ExtractedEmailComposer.DescribeFileType("budget.xlsx"), "Type Excel");
        Assert.Equal("Archive compressée", ExtractedEmailComposer.DescribeFileType("sauvegarde.zip"), "Type Archive");
        Assert.Equal("Vidéo", ExtractedEmailComposer.DescribeFileType("demo.mp4"), "Type Vidéo");

        ExtractedEmailContent email = new()
        {
            Subject = "Comité de direction",
            SenderEmail = "pm@entreprise.fr",
            ReceivedAt = DateTimeOffset.UtcNow,
            IsHtml = true,
            HtmlBody = "<html><body><p style=\"color:green\">Résumé complet</p></body></html>",
            Attachments = new List<ExtractedAttachment>
            {
                new()
                {
                    FileName = "Presentation_Direction.pptx",
                    SizeBytes = 100L * 1024L * 1024L,
                    SkippedDuringExtractionForSize = true
                },
                new()
                {
                    FileName = "Note_Partie1.docx",
                    ContentBytes = new byte[12 * 1024 * 1024],
                    SizeBytes = 12L * 1024L * 1024L
                },
                new()
                {
                    FileName = "Note_Partie2.docx",
                    ContentBytes = new byte[12 * 1024 * 1024],
                    SizeBytes = 12L * 1024L * 1024L
                }
            }
        };

        ProviderSizeLimit gmailLimit = new(24L * 1024L * 1024L, 25, "Google Gmail");
        IReadOnlyList<PlannedEmailDelivery> plan = AttachmentDeliveryPlanner.PlanDelivery(email, gmailLimit, includeAttachments: true);

        Assert.Equal(2, plan.Count, "Les 2 Word de 12 Mo doivent être répartis sur 2 emails");
        Assert.Equal("TR: Comité de direction [1/2]", plan[0].Subject, "Compteur partie 1");
        Assert.Equal("TR: Comité de direction [2/2]", plan[1].Subject, "Compteur partie 2");
        Assert.Equal(1, plan[0].Annotation!.OversizedAttachments.Count, "Le PowerPoint 100 Mo est signalé non livré");

        string html1 = ExtractedEmailComposer.BuildForwardedHtmlBody(plan[0].EmailPart, plan[0].Annotation);
        Assert.Contains("Presentation_Direction.pptx", html1, "Nom PowerPoint présent dans la note");
        Assert.Contains("PowerPoint", html1, "Type PowerPoint présent dans la note");
        Assert.Contains("100,0 Mo", html1, "Taille 100,0 Mo présente dans la note");
        Assert.Contains("style=\"color:green\"", html1, "Mise en forme couleur verte préservée");

        return Task.CompletedTask;
    }
}
