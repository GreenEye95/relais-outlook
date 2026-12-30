// Importation des collections génériques, concurrentes et types de tâches.
using System.Collections;
using System.Collections.Concurrent;
// Importation de l'attribut de plateforme Windows.
using System.Runtime.Versioning;
// Importation des interfaces et modèles de la couche Application.
using RelaisOutlook.Application.Interfaces;
using RelaisOutlook.Application.Models;
// Importation des constantes, entités, énumérations et services du domaine.
using RelaisOutlook.Domain.Constants;
using RelaisOutlook.Domain.Entities;
using RelaisOutlook.Domain.Enums;
using RelaisOutlook.Domain.Services;

// Déclaration de l'espace de noms dédié à l'accès Outlook COM natif.
namespace RelaisOutlook.Infrastructure.Outlook;

/// <summary>
/// Passerelle 100 % C# native vers Microsoft Outlook Classic sur Windows 10 et Windows 11.
/// Utilise la liaison tardive COM sur un thread STA dédié + sink natif NewMailEx + veille de sécurité,
/// sans aucun package NuGet, sans PIA Office et sans dépendre de PowerShell.
/// </summary>
[SupportedOSPlatform("windows")]
public sealed class WindowsComOutlookGateway : IDisposable
{
    // Identifiant MAPI de la boîte de réception par défaut (olFolderInbox = 6).
    private const int OlFolderInbox = 6;

    // Identifiant MAPI d'un nouvel email vide (olMailItem = 0) et pièce jointe par valeur (olByValue = 1).
    private const int OlMailItem = 0;
    private const int OlAttachByValue = 1;
    // Identifiants MAPI des formats de corps (olFormatPlain = 1, olFormatHTML = 2, olFormatRichText = 3).
    private const int OlFormatPlain = 1;

    // Propriété MAPI Content-ID utilisée pour les images intégrées dans le corps HTML (cid:...).
    private const string PrAttachContentIdSchema = "http://schemas.microsoft.com/mapi/proptag/0x3712001F";

    // Service optionnel de relais SMTP externe (utilisé lorsque l'expéditeur choisi est un compte externe saisi manuellement).
    private readonly ISmtpRelayService? _smtpRelayService;

    // Service optionnel de relais OAuth 2.0 navigateur (Microsoft Graph / Gmail API avec 2FA/MFA).
    private readonly IOAuthBrowserRelayService? _oauthRelayService;

    // Répartiteur STA garantissant que chaque appel COM s'exécute dans le bon appartement.
    private readonly StaComDispatcher _staDispatcher = new();

    // Verrou protégeant l'état d'écoute courant.
    private readonly object _listenerLock = new();

    // Instance COM Outlook.Application maintenue sur le thread STA.
    private object? _outlookApp;

    // Instance COM MAPI Namespace maintenue sur le thread STA.
    private object? _mapiNamespace;

    // Récepteur COM natif pour l'événement NewMailEx.
    private OutlookNewMailEventSink? _newMailSink;

    // Minuterie de veille de sécurité complétant NewMailEx selon PollingIntervalSec.
    private Timer? _watchdogTimer;

    // Ensemble des EntryID déjà traités pendant la session d'écoute pour éviter tout doublon.
    private readonly HashSet<string> _seenListenerEntryIds = new(StringComparer.Ordinal);

    // Cache thread-safe associant chaque EntryID à son StoreID MAPI réel (fiabilise GetItemFromID en multi-boîtes et .pst).
    private readonly ConcurrentDictionary<string, string> _entryStoreMap = new(StringComparer.Ordinal);

    // Liste courante des destinataires actifs pour l'écoute temps réel.
    private IReadOnlyList<string> _activeRecipients = Array.Empty<string>();

    // Règles actives appliquées lors de l'écoute temps réel.
    private ForwardingRules _activeRules = new();

    // Configuration du compte expéditeur responsable des envois lors de l'écoute temps réel.
    private SenderRelayConfig _activeSenderRelay = new();

    // Horodatage UTC de la dernière synchronisation silencieuse SendAndReceive(false) pour éviter les appels trop rapprochés.
    private DateTimeOffset _lastSilentSyncUtc = DateTimeOffset.MinValue;

    // Indique si l'écoute temps réel est actuellement active.
    private bool _isListening;

    // Indique si la passerelle a déjà été libérée.
    private bool _disposed;

    /// <summary>
    /// Initialise la passerelle COM Windows avec les services optionnels de relais SMTP externe et OAuth 2.0 navigateur.
    /// </summary>
    public WindowsComOutlookGateway(
        ISmtpRelayService? smtpRelayService = null,
        IOAuthBrowserRelayService? oauthRelayService = null)
    {
        _smtpRelayService = smtpRelayService;
        _oauthRelayService = oauthRelayService;
        if (_oauthRelayService is not null)
        {
            _oauthRelayService.TokensRefreshed += OnOAuthTokensRefreshed;
        }
    }

    private void OnOAuthTokensRefreshed(object? sender, SenderRelayConfig refreshed)
    {
        lock (_listenerLock)
        {
            if (_activeSenderRelay.Mode == SenderRelayMode.OAuthBrowserAccount
                && string.Equals(_activeSenderRelay.OAuthConnectedEmail, refreshed.OAuthConnectedEmail, StringComparison.OrdinalIgnoreCase))
            {
                _activeSenderRelay.OAuthAccessTokenProtected = refreshed.OAuthAccessTokenProtected;
                _activeSenderRelay.OAuthRefreshTokenProtected = refreshed.OAuthRefreshTokenProtected;
                _activeSenderRelay.OAuthTokenExpiresAt = refreshed.OAuthTokenExpiresAt;
            }
        }
    }

    /// <summary>
    /// Événement déclenché dès qu'un email entrant a été détecté et traité par l'écoute temps réel.
    /// </summary>
    public event EventHandler<OutlookEmail>? IncomingMailDetected;

    /// <summary>
    /// Événement déclenché pour journaliser une activité ou une erreur interne.
    /// </summary>
    public event EventHandler<ListenerEventLog>? LogRecorded;

    /// <summary>
    /// Teste et initialise la connexion COM vers Microsoft Outlook Desktop sur le poste Windows.
    /// </summary>
    public Task<SystemEnvironmentInfo?> TryConnectAndDetectAsync(CancellationToken cancellationToken = default)
    {
        // Exécute la détection sur le thread STA.
        return _staDispatcher.InvokeAsync<SystemEnvironmentInfo?>(() =>
        {
            // Tente d'initialiser ou vérifier Outlook.Application et MAPI.
            if (!EnsureOutlookConnectedOnSta())
            {
                // Outlook Classic COM n'est pas installé ou pas accessible sur cette session.
                return null;
            }

            // Lit la version d'Outlook et le nom du profil MAPI courant.
            string outlookVersion = ComInteropHelper.GetStringProperty(_outlookApp!, "Version");
            string mapiProfile = ComInteropHelper.GetStringProperty(_mapiNamespace!, "CurrentProfileName");

            // Retourne la fiche d'environnement COM natif Windows 10/11.
            return new SystemEnvironmentInfo
            {
                // Décrit la version exacte de Windows 10 / 11 détectée par .NET.
                PlatformLabel = BuildWindowsPlatformLabel(),
                // Formate la version d'Outlook Classic détectée.
                OutlookVersion = string.IsNullOrWhiteSpace(outlookVersion)
                    ? "Microsoft Outlook Classic (COM/MAPI)"
                    : $"Outlook Desktop {outlookVersion}",
                // Affiche le nom du profil MAPI actif.
                MapiProfile = string.IsNullOrWhiteSpace(mapiProfile) ? "Profil par défaut" : mapiProfile,
                // Indique la version exacte du runtime .NET exécutant l'application.
                RuntimeVersion = $".NET {Environment.Version} (C# COM STA natif)",
                // Confirme la disponibilité de COM.
                ComAvailable = true,
                // Active le mode natif Windows COM.
                Mode = ConnectionMode.NativeWindowsCom,
                // Conserve l'URL par défaut du pont local.
                AgentUrl = OutlookConstants.DefaultLocalAgentUrl
            };
        }, cancellationToken);
    }

    /// <summary>
    /// Scanne tous les magasins MAPI ou uniquement les archives et fichiers .pst.
    /// </summary>
    public Task<ScanResult> ScanStoresAsync(bool archivesOnly, CancellationToken cancellationToken = default)
    {
        // Exécute l'intégralité du parcours MAPI sur le thread STA.
        return _staDispatcher.InvokeAsync(() =>
        {
            // Garantit une connexion Outlook active.
            EnsureOutlookConnectedOrThrow();

            // Prépare les collections de sortie.
            List<OutlookStore> storesOut = new();
            List<OutlookFolder> foldersOut = new();
            List<OutlookEmail> emailsOut = new();

            // Récupère la collection MAPI Stores.
            object? storesCollection = ComInteropHelper.GetProperty(_mapiNamespace!, "Stores");
            // Récupère le nom du magasin par défaut pour identifier la boîte principale.
            string defaultStoreName = GetDefaultStoreDisplayNameOnSta();

            // Parcourt chaque magasin MAPI disponible.
            if (storesCollection is IEnumerable enumerableStores)
            {
                // Scanne chaque magasin individuellement.
                foreach (object? store in enumerableStores)
                {
                    // Ignore toute référence nulle.
                    if (store is null)
                    {
                        continue;
                    }

                    try
                    {
                        // Analyse le magasin et fusionne ses résultats.
                        (OutlookStore storeModel, List<OutlookFolder> folders, List<OutlookEmail> emails) =
                            ScanSingleStoreOnSta(store, defaultStoreName, archivesOnly);

                        // En mode archives uniquement, ne garde le magasin que s'il s'agit d'une archive ou qu'il contient des dossiers archives.
                        if (!archivesOnly || storeModel.StoreKind != StoreKind.Primary || folders.Count > 0)
                        {
                            // Ajoute le magasin, ses dossiers et ses emails.
                            storesOut.Add(storeModel);
                            foldersOut.AddRange(folders);
                            emailsOut.AddRange(emails);
                            RegisterEntryStoreMappings(emails);
                        }
                    }
                    finally
                    {
                        // Libère proprement l'objet COM du magasin après analyse.
                        ComInteropHelper.SafeReleaseComObject(store);
                    }
                }
            }

            // Libère la collection Stores.
            ComInteropHelper.SafeReleaseComObject(storesCollection);

            // Liste également les comptes d'envoi configurés dans Outlook lors d'un scan complet.
            List<OutlookAccount> accountsOut = archivesOnly ? new List<OutlookAccount>() : EnumerateAccountsOnSta();

            // Retourne le résultat consolidé.
            return new ScanResult
            {
                Stores = storesOut,
                Folders = foldersOut,
                Emails = emailsOut,
                Accounts = accountsOut
            };
        }, cancellationToken);
    }

    /// <summary>
    /// Liste l'ensemble des comptes d'envoi configurés dans Outlook (Session.Accounts).
    /// </summary>
    public Task<IReadOnlyList<OutlookAccount>> GetAccountsAsync(CancellationToken cancellationToken = default)
    {
        return _staDispatcher.InvokeAsync<IReadOnlyList<OutlookAccount>>(() =>
        {
            EnsureOutlookConnectedOrThrow();
            return EnumerateAccountsOnSta();
        }, cancellationToken);
    }

    /// <summary>
    /// Monte un fichier .pst local via MAPI AddStore() puis scanne immédiatement ses dossiers et messages.
    /// </summary>
    public Task<MountPstResult> MountPstFileAsync(MountPstRequest request, CancellationToken cancellationToken = default)
    {
        // Exécute le montage et le scan sur le thread STA.
        return _staDispatcher.InvokeAsync(() =>
        {
            // Vérifie d'abord la présence physique du fichier .pst sur le disque.
            if (!File.Exists(request.FilePath))
            {
                // Retourne une erreur claire si le fichier n'existe pas.
                return new MountPstResult
                {
                    Ok = false,
                    Error = $"Fichier PST introuvable : {request.FilePath}"
                };
            }

            // Garantit une connexion Outlook active.
            EnsureOutlookConnectedOrThrow();

            // Demande à MAPI d'attacher le fichier .pst au profil Outlook courant.
            ComInteropHelper.InvokeMethod(_mapiNamespace!, "AddStore", request.FilePath);

            // Recherche le magasin fraîchement monté dans la collection MAPI Stores.
            object? storesCollection = ComInteropHelper.GetProperty(_mapiNamespace!, "Stores");
            string defaultStoreName = GetDefaultStoreDisplayNameOnSta();
            object? matchedStore = null;

            try
            {
                // Parcourt les magasins montés pour localiser celui dont le FilePath correspond exactement.
                if (storesCollection is IEnumerable enumerableStores)
                {
                    foreach (object? candidate in enumerableStores)
                    {
                        // Ignore les entrées nulles.
                        if (candidate is null)
                        {
                            continue;
                        }

                        // Compare les chemins de manière insensible à la casse.
                        string candidatePath = ComInteropHelper.GetStringProperty(candidate, "FilePath");
                        if (string.Equals(candidatePath, request.FilePath, StringComparison.OrdinalIgnoreCase))
                        {
                            // Magasin trouvé : on le conserve pour le scan.
                            matchedStore = candidate;
                            break;
                        }

                        // Libère chaque magasin non correspondant.
                        ComInteropHelper.SafeReleaseComObject(candidate);
                    }
                }

                // Si le magasin reste introuvable après AddStore, retourne une erreur explicite.
                if (matchedStore is null)
                {
                    return new MountPstResult
                    {
                        Ok = false,
                        Error = "Le fichier PST a été monté mais reste introuvable dans la session MAPI."
                    };
                }

                // Scanne récursivement tous les dossiers et emails du fichier .pst monté.
                (OutlookStore storeModel, List<OutlookFolder> folders, List<OutlookEmail> emails) =
                    ScanSingleStoreOnSta(matchedStore, defaultStoreName, archivesOnly: false);

                // Enregistre les associations EntryID -> StoreID pour fiabiliser les transferts du .pst.
                RegisterEntryStoreMappings(emails);

                // Retourne le résultat positif complet.
                return new MountPstResult
                {
                    Ok = true,
                    Store = storeModel,
                    Folders = folders,
                    Emails = emails
                };
            }
            finally
            {
                // Libère les objets COM temporaires.
                ComInteropHelper.SafeReleaseComObject(matchedStore);
                ComInteropHelper.SafeReleaseComObject(storesCollection);
            }
        }, cancellationToken);
    }

    /// <summary>
    /// Démonte proprement un magasin .pst d'Outlook via MAPI RemoveStore().
    /// </summary>
    public Task<OperationResult> UnmountPstFileAsync(string storeId, CancellationToken cancellationToken = default)
    {
        // Exécute le démontage sur le thread STA.
        return _staDispatcher.InvokeAsync(() =>
        {
            // Garantit une connexion Outlook active.
            EnsureOutlookConnectedOrThrow();

            // Parcourt les magasins MAPI pour retrouver le StoreID ciblé.
            object? storesCollection = ComInteropHelper.GetProperty(_mapiNamespace!, "Stores");
            bool removed = false;

            try
            {
                if (storesCollection is IEnumerable enumerableStores)
                {
                    foreach (object? store in enumerableStores)
                    {
                        // Ignore les entrées nulles.
                        if (store is null)
                        {
                            continue;
                        }

                        try
                        {
                            // Compare le StoreID du magasin courant avec la cible.
                            string currentId = ComInteropHelper.GetStringProperty(store, "StoreID");
                            if (string.Equals(currentId, storeId, StringComparison.Ordinal))
                            {
                                // Récupère le dossier racine requis par RemoveStore().
                                object? rootFolder = ComInteropHelper.InvokeMethod(store, "GetRootFolder");
                                try
                                {
                                    // Démonte le magasin .pst de la session Outlook.
                                    if (rootFolder is not null)
                                    {
                                        ComInteropHelper.InvokeMethod(_mapiNamespace!, "RemoveStore", rootFolder);
                                        removed = true;
                                    }
                                }
                                finally
                                {
                                    // Libère le dossier racine COM.
                                    ComInteropHelper.SafeReleaseComObject(rootFolder);
                                }
                                break;
                            }
                        }
                        finally
                        {
                            // Libère la référence COM du magasin courant.
                            ComInteropHelper.SafeReleaseComObject(store);
                        }
                    }
                }
            }
            finally
            {
                // Libère la collection Stores.
                ComInteropHelper.SafeReleaseComObject(storesCollection);
            }

            // Retourne le résultat de démontage.
            return removed
                ? OperationResult.Success("Fichier .pst démonté d'Outlook avec succès.")
                : OperationResult.Failure("Magasin .pst introuvable dans Outlook.");
        }, cancellationToken);
    }

    /// <summary>
    /// Active l'écoute temps réel NewMailEx via IConnectionPoint + une minuterie de sécurité périodique multi-boîtes.
    /// </summary>
    public Task<OperationResult> StartListenerAsync(
        IReadOnlyList<string> recipients,
        ForwardingRules rules,
        SenderRelayConfig? senderRelay = null,
        CancellationToken cancellationToken = default)
    {
        SenderRelayConfig effectiveSender = senderRelay?.Clone() ?? new SenderRelayConfig();
        if (!effectiveSender.IsValidForSending(out string? senderError))
        {
            return Task.FromResult(OperationResult.Failure(senderError ?? "Configuration du compte expéditeur invalide."));
        }

        if (effectiveSender.Mode == SenderRelayMode.ExternalSmtpAccount && _smtpRelayService is null)
        {
            return Task.FromResult(OperationResult.Failure("Le service de relais SMTP externe n'est pas initialisé."));
        }

        if (effectiveSender.Mode == SenderRelayMode.OAuthBrowserAccount && _oauthRelayService is null)
        {
            return Task.FromResult(OperationResult.Failure("Le service de relais OAuth navigateur n'est pas initialisé."));
        }

        // Stocke les destinataires, règles et expéditeur actifs de manière thread-safe.
        lock (_listenerLock)
        {
            _activeRecipients = recipients.ToList();
            _activeRules = rules.Clone();
            _activeSenderRelay = effectiveSender;
        }

        // Exécute l'abonnement COM NewMailEx sur le thread STA.
        return _staDispatcher.InvokeAsync(() =>
        {
            // Garantit une connexion Outlook active.
            EnsureOutlookConnectedOrThrow();

            // Mémorise les messages déjà présents dans la boîte de réception de chaque boîte source sélectionnée.
            int monitoredMailboxes = SeedExistingInboxEntryIdsOnSta(rules);
            if (rules.FilterSourceMailboxes && monitoredMailboxes == 0)
            {
                return OperationResult.Failure("Sélectionnez au moins une boîte mail source active avant de démarrer l'écoute.");
            }

            // Détache un éventuel ancien récepteur COM.
            _newMailSink?.Dispose();
            // Crée et attache le nouveau récepteur NewMailEx natif C#.
            _newMailSink = new OutlookNewMailEventSink(HandleNewMailExCollectionOnSta);
            bool sinkAttached = _newMailSink.TryAttach(_outlookApp!);

            // Marque l'écoute comme active.
            lock (_listenerLock)
            {
                _isListening = true;
            }

            // Démarre une minuterie de sécurité selon PollingIntervalSec pour garantir la fiabilité multi-boîtes et Outlook fermé.
            int intervalMs = ForwardingRules.ClampPollingInterval(rules.PollingIntervalSec) * 1000;
            _watchdogTimer?.Dispose();
            _watchdogTimer = new Timer(_ => TriggerWatchdogInboxCheck(), null, intervalMs, intervalMs);

            // Construit un message de statut transparent indiquant boîtes surveillées et expéditeur actif.
            string mailboxLabel = monitoredMailboxes > 1
                ? $"{monitoredMailboxes} boîtes surveillées"
                : "1 boîte surveillée";
            string senderLabel = effectiveSender.Mode switch
            {
                SenderRelayMode.SpecificOutlookAccount => $" · envoi via {effectiveSender.OutlookAccountEmail}",
                SenderRelayMode.OAuthBrowserAccount => $" · envoi OAuth via {effectiveSender.OAuthConnectedEmail}",
                SenderRelayMode.ExternalSmtpAccount => $" · envoi SMTP via {effectiveSender.SmtpFromEmail}",
                _ => string.Empty
            };
            string message = sinkAttached
                ? $"Écoute temps réel activée ({mailboxLabel}{senderLabel})."
                : $"Écoute périodique MAPI activée ({mailboxLabel}{senderLabel}).";

            // Journalise le démarrage.
            LogRecorded?.Invoke(this, new ListenerEventLog
            {
                EventType = "system",
                Title = "Écoute démarrée",
                Detail = message
            });

            // Retourne la confirmation positive.
            return OperationResult.Success(message);
        }, cancellationToken);
    }

    /// <summary>
    /// Arrête proprement l'écoute temps réel et détache le récepteur COM NewMailEx.
    /// </summary>
    public Task<OperationResult> StopListenerAsync(CancellationToken cancellationToken = default)
    {
        // Arrête immédiatement la minuterie de veille et le drapeau d'écoute.
        lock (_listenerLock)
        {
            _isListening = false;
        }

        // Libère la minuterie de sécurité.
        if (_oauthRelayService is not null)
        {
            _oauthRelayService.TokensRefreshed -= OnOAuthTokensRefreshed;
        }

        _watchdogTimer?.Dispose();
        _watchdogTimer = null;

        // Détache le sink COM sur le thread STA.
        return _staDispatcher.InvokeAsync(() =>
        {
            // Libère l'abonnement IConnectionPoint.
            _newMailSink?.Dispose();
            _newMailSink = null;
            // Retourne la confirmation d'arrêt propre.
            return OperationResult.Success("Écoute NewMailEx arrêtée et ressources COM libérées.");
        }, cancellationToken);
    }

    /// <summary>
    /// Transfère une liste d'emails par leur EntryID selon le compte expéditeur configuré
    /// (transfert natif Outlook, extraction + compte Outlook désigné, ou extraction + relais SMTP externe).
    /// </summary>
    public async Task<IReadOnlyList<ForwardEmailItemResult>> ForwardEmailsAsync(
        IReadOnlyList<string> entryIds,
        IReadOnlyList<string> recipients,
        bool markAsRead,
        bool tagForwardedCategory,
        SenderRelayConfig? senderRelay = null,
        CancellationToken cancellationToken = default)
    {
        SenderRelayConfig effectiveSender = senderRelay?.Clone() ?? new SenderRelayConfig();
        if (!effectiveSender.IsValidForSending(out string? validationError))
        {
            return entryIds
                .Select(id => new ForwardEmailItemResult { EntryId = id, Ok = false, Error = validationError ?? "Expéditeur invalide." })
                .ToList();
        }

        // Modes réseau externes (OAuth navigateur ou SMTP externe) : extrait sur STA (rapide), envoie hors STA, puis applique lu + catégorie sur STA.
        if (effectiveSender.Mode is SenderRelayMode.ExternalSmtpAccount or SenderRelayMode.OAuthBrowserAccount)
        {
            bool isOAuth = effectiveSender.Mode == SenderRelayMode.OAuthBrowserAccount;
            if ((isOAuth && _oauthRelayService is null) || (!isOAuth && _smtpRelayService is null))
            {
                string missingMsg = isOAuth ? "Service OAuth navigateur indisponible." : "Service SMTP externe indisponible.";
                return entryIds
                    .Select(id => new ForwardEmailItemResult { EntryId = id, Ok = false, Error = missingMsg })
                    .ToList();
            }

            List<ForwardEmailItemResult> externalResults = new();
            foreach (string entryId in entryIds)
            {
                ForwardEmailItemResult itemResult = await ExtractAndRelayOffStaAsync(
                    entryId,
                    recipients,
                    markAsRead,
                    tagForwardedCategory,
                    effectiveSender,
                    explicitStoreId: null,
                    cancellationToken).ConfigureAwait(false);
                externalResults.Add(itemResult);
            }
            return externalResults;
        }

        // Modes Outlook COM (compte d'origine automatique ou compte Outlook désigné) : exécutés sur le thread STA.
        return await _staDispatcher.InvokeAsync<IReadOnlyList<ForwardEmailItemResult>>(() =>
        {
            // Garantit une connexion Outlook active.
            EnsureOutlookConnectedOrThrow();

            // Prépare la liste des résultats unitaires.
            List<ForwardEmailItemResult> results = new();

            // Traite chaque EntryID indépendamment pour qu'une erreur unitaire n'interrompe pas les autres.
            foreach (string entryId in entryIds)
            {
                results.Add(ForwardSingleItemOnSta(entryId, recipients, markAsRead, tagForwardedCategory, effectiveSender));
            }

            return results;
        }, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>
    /// Extrait un email Outlook sur STA, l'expédie hors STA via OAuth 2.0 (Graph/Gmail) ou SMTP externe puis applique les post-actions MAPI sur STA.
    /// </summary>
    private async Task<ForwardEmailItemResult> ExtractAndRelayOffStaAsync(
        string entryId,
        IReadOnlyList<string> recipients,
        bool markAsRead,
        bool tagForwardedCategory,
        SenderRelayConfig senderConfig,
        string? explicitStoreId,
        CancellationToken cancellationToken)
    {
        ProviderSizeLimit sizeLimit = AttachmentDeliveryPlanner.ResolveSizeLimit(senderConfig);
        (ExtractedEmailContent? Extracted, string? Error) extraction = await _staDispatcher.InvokeAsync(() =>
        {
            EnsureOutlookConnectedOrThrow();
            return TryExtractEmailByIdOnSta(entryId.Trim(), explicitStoreId, includeAttachments: true, sizeLimit.MaxEncodedBytes);
        }, cancellationToken).ConfigureAwait(false);

        if (extraction.Extracted is null)
        {
            return new ForwardEmailItemResult
            {
                EntryId = entryId,
                Ok = false,
                Error = extraction.Error ?? "Impossible d'extraire le message depuis Outlook."
            };
        }

        OperationResult sendResult = senderConfig.Mode == SenderRelayMode.OAuthBrowserAccount
            ? await _oauthRelayService!
                .SendExtractedEmailAsync(extraction.Extracted, senderConfig, recipients, includeAttachments: true, cancellationToken)
                .ConfigureAwait(false)
            : await _smtpRelayService!
                .SendExtractedEmailAsync(extraction.Extracted, senderConfig, recipients, includeAttachments: true, cancellationToken)
                .ConfigureAwait(false);

        if (!sendResult.Ok)
        {
            return new ForwardEmailItemResult { EntryId = entryId, Ok = false, Error = sendResult.Message };
        }

        // L'envoi a réussi : applique le marquage lu + catégorie anti-doublon sur le message source dans Outlook.
        try
        {
            await _staDispatcher.InvokeAsync(() =>
            {
                if (EnsureOutlookConnectedOnSta())
                {
                    ApplyPostForwardActionsByIdOnSta(entryId.Trim(), extraction.Extracted.StoreId, markAsRead, tagForwardedCategory);
                }
            }, cancellationToken).ConfigureAwait(false);
        }
        catch
        {
            // L'email a bien été envoyé ; une erreur de marquage lu/catégorie ne doit pas annuler le succès d'envoi.
        }

        return new ForwardEmailItemResult { EntryId = entryId, Ok = true };
    }

    /// <summary>
    /// Effectue le transfert COM réel d'un email unique sur le thread STA (natif ou via extraction + compte Outlook choisi).
    /// </summary>
    private ForwardEmailItemResult ForwardSingleItemOnSta(
        string entryId,
        IReadOnlyList<string> recipients,
        bool markAsRead,
        bool tagForwardedCategory,
        SenderRelayConfig? senderRelay = null,
        string? explicitStoreId = null)
    {
        // Références COM locales à libérer systématiquement dans finally.
        object? mailItem = null;
        object? forwardDraft = null;
        object? draftRecipients = null;

        try
        {
            // Récupère le message MAPI exact par son EntryID (avec StoreID en multi-boîtes / .pst).
            mailItem = GetItemFromIdWithStoreOnSta(entryId.Trim(), explicitStoreId);

            // Vérifie que l'élément existe toujours dans Outlook.
            if (mailItem is null)
            {
                return new ForwardEmailItemResult { EntryId = entryId, Ok = false, Error = "Message introuvable dans Outlook." };
            }

            // Lit la classe MAPI du message (43 = email standard olMail).
            int itemClass = ComInteropHelper.GetIntProperty(mailItem, "Class");
            if (itemClass != OutlookConstants.StandardMailMessageClass)
            {
                return new ForwardEmailItemResult { EntryId = entryId, Ok = false, Error = $"Classe non-email ({itemClass})." };
            }

            ProviderSizeLimit sizeLimit = AttachmentDeliveryPlanner.ResolveSizeLimit(senderRelay);

            // Si un compte Outlook spécifique est choisi, OU si les pièces jointes dépassent la limite sûre (ex. 100 Mo ou somme > 25 Mo),
            // extrait l'email et applique le planificateur intelligent (note fichier trop lourd / fractionnement [1/N]..[N/N]).
            bool useExplicitAccount = senderRelay is { Mode: SenderRelayMode.SpecificOutlookAccount }
                && !string.IsNullOrWhiteSpace(senderRelay.OutlookAccountEmail);
            bool requiresSmartAttachmentPlan = !useExplicitAccount && ShouldUseSmartAttachmentPlanningOnSta(mailItem, sizeLimit.MaxEncodedBytes);

            if (useExplicitAccount || requiresSmartAttachmentPlan)
            {
                string storeId = explicitStoreId ?? (_entryStoreMap.TryGetValue(entryId, out string? cached) ? cached : string.Empty);
                ExtractedEmailContent extracted = ExtractMailItemOnSta(
                    mailItem,
                    entryId,
                    storeId,
                    string.Empty,
                    includeAttachments: true,
                    maxSingleAttachmentRawBytes: sizeLimit.MaxEncodedBytes);
                string? targetAccount = useExplicitAccount ? senderRelay!.OutlookAccountEmail.Trim() : null;
                SendExtractedViaOutlookAccountOnSta(extracted, targetAccount, recipients, sizeLimit);
            }
            else
            {
                // Mode automatique (pièces jointes dans la limite) : transfert natif Outlook.
                forwardDraft = ComInteropHelper.InvokeMethod(mailItem, "Forward");
                if (forwardDraft is null)
                {
                    return new ForwardEmailItemResult { EntryId = entryId, Ok = false, Error = "Impossible de créer le brouillon de transfert." };
                }

                // Récupère la collection Recipients du brouillon de transfert.
                draftRecipients = ComInteropHelper.GetProperty(forwardDraft, "Recipients");
                if (draftRecipients is not null)
                {
                    // Ajoute chaque adresse destinataire configurée dans le champ "À".
                    foreach (string target in recipients)
                    {
                        object? addedRecipient = ComInteropHelper.InvokeMethod(draftRecipients, "Add", target);
                        ComInteropHelper.SafeReleaseComObject(addedRecipient);
                    }

                    // Résout les adresses avant l'envoi.
                    _ = ComInteropHelper.InvokeMethod(draftRecipients, "ResolveAll");
                }

                // Envoie effectivement le message transféré via Outlook.
                ComInteropHelper.InvokeMethod(forwardDraft, "Send");

                // Si la fenêtre Outlook est fermée, vide immédiatement la Boîte d'envoi vers Exchange.
                if (IsOutlookRunningHeadlessOnSta())
                {
                    TriggerSilentSendAndReceiveOnSta(forceImmediate: true);
                }
            }

            // Applique les post-actions sur l'email d'origine (lu + catégorie anti-doublon).
            ApplyPostForwardActionsOnSta(mailItem, markAsRead, tagForwardedCategory);

            // Retourne le succès pour ce message.
            return new ForwardEmailItemResult { EntryId = entryId, Ok = true };
        }
        catch (Exception ex)
        {
            // Retourne l'erreur COM capturée pour diagnostic.
            return new ForwardEmailItemResult { EntryId = entryId, Ok = false, Error = ex.Message };
        }
        finally
        {
            // Libère chaque référence COM dans l'ordre inverse d'acquisition.
            ComInteropHelper.SafeReleaseComObject(draftRecipients);
            ComInteropHelper.SafeReleaseComObject(forwardDraft);
            ComInteropHelper.SafeReleaseComObject(mailItem);
        }
    }

    /// <summary>
    /// Traite une collection d'EntryID reçue directement depuis l'événement Outlook NewMailEx.
    /// </summary>
    private void HandleNewMailExCollectionOnSta(string entryIdCollection)
    {
        // Vérifie que l'écoute est toujours active et capture un instantané des règles et de l'expéditeur.
        IReadOnlyList<string> recipients;
        ForwardingRules rules;
        SenderRelayConfig senderRelay;
        lock (_listenerLock)
        {
            if (!_isListening)
            {
                return;
            }
            recipients = _activeRecipients;
            rules = _activeRules.Clone();
            senderRelay = _activeSenderRelay.Clone();
        }

        // Découpe la chaîne CSV fournie par Outlook en identifiants individuels.
        string[] entryIds = entryIdCollection.Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);

        // Traite chaque nouvel email reçu.
        foreach (string entryId in entryIds)
        {
            // Évite tout double traitement si le même EntryID a déjà été vu.
            if (!_seenListenerEntryIds.Add(entryId))
            {
                continue;
            }

            // Inspecte et transfère le nouvel email selon toutes les règles métier et la boîte sélectionnée.
            ProcessSingleNewMailOnSta(entryId, recipients, rules, senderRelay);
        }
    }

    /// <summary>
    /// Inspecte un nouvel email par EntryID (sur n'importe quelle boîte sélectionnée du profil), vérifie toutes les
    /// règles métier et exécute le transfert selon le compte expéditeur choisi.
    /// </summary>
    private void ProcessSingleNewMailOnSta(
        string entryId,
        IReadOnlyList<string> recipients,
        ForwardingRules rules,
        SenderRelayConfig senderRelay,
        string? knownStoreId = null,
        string? knownFolderId = null,
        string? knownFolderPath = null)
    {
        // Charge l'email depuis MAPI sur le thread STA.
        object? mailItem = null;
        object? parentFolder = null;
        try
        {
            // Récupère l'objet MAPI correspondant en précisant son StoreID s'il est connu.
            mailItem = GetItemFromIdWithStoreOnSta(entryId, knownStoreId);
            if (mailItem is null)
            {
                return;
            }

            // Résout le vrai magasin / dossier MAPI depuis l'objet Parent si non déjà fourni (cas NewMailEx).
            string resolvedStoreId = knownStoreId ?? string.Empty;
            string resolvedFolderId = knownFolderId ?? string.Empty;
            string resolvedFolderPath = knownFolderPath ?? string.Empty;
            if (string.IsNullOrWhiteSpace(resolvedStoreId) || string.IsNullOrWhiteSpace(resolvedFolderPath))
            {
                try
                {
                    parentFolder = ComInteropHelper.GetProperty(mailItem, "Parent");
                    if (parentFolder is not null)
                    {
                        if (string.IsNullOrWhiteSpace(resolvedStoreId))
                        {
                            resolvedStoreId = ComInteropHelper.GetStringProperty(parentFolder, "StoreID");
                        }
                        if (string.IsNullOrWhiteSpace(resolvedFolderId))
                        {
                            resolvedFolderId = ComInteropHelper.GetStringProperty(parentFolder, "EntryID");
                        }
                        if (string.IsNullOrWhiteSpace(resolvedFolderPath))
                        {
                            resolvedFolderPath = ComInteropHelper.GetStringProperty(parentFolder, "FolderPath");
                        }
                    }
                }
                catch
                {
                    // Conserve les valeurs de secours si Parent est inaccessible.
                }
            }

            // Respecte strictement la sélection des boîtes mail sources choisies par l'utilisateur (y compris pour NewMailEx).
            if (rules.FilterSourceMailboxes && !rules.IsStoreMonitored(resolvedStoreId))
            {
                return;
            }

            if (string.IsNullOrWhiteSpace(resolvedStoreId))
            {
                resolvedStoreId = "store-primary-com";
            }
            if (string.IsNullOrWhiteSpace(resolvedFolderId))
            {
                resolvedFolderId = "fld-inbox-com";
            }
            if (string.IsNullOrWhiteSpace(resolvedFolderPath))
            {
                resolvedFolderPath = "Boîte de réception Outlook";
            }

            // Enregistre l'association EntryID -> StoreID pour d'éventuels renvois manuels ultérieurs.
            _entryStoreMap[entryId] = resolvedStoreId;

            // Convertit l'objet COM en entité domaine propre.
            OutlookEmail emailModel = MapMailItemToDomain(
                mailItem,
                storeId: resolvedStoreId,
                folderId: resolvedFolderId,
                folderPath: resolvedFolderPath,
                isArchive: false,
                isPst: false);

            // Évalue toutes les règles métier (classe 43, domaines exclus, anti-doublon).
            ForwardingEligibilityDecision decision = ForwardingEligibilityEvaluator.Evaluate(
                emailModel,
                rules,
                recipients.Count,
                rules.SkipAlreadyForwarded);

            // Si le message n'est pas éligible, le marque simplement comme ignoré.
            if (!decision.ShouldForward)
            {
                emailModel.Status = EmailTransferStatus.Skipped;
                emailModel.ErrorMessage = decision.SkipReason;
                IncomingMailDetected?.Invoke(this, emailModel);
                return;
            }

            // Modes réseau externes (OAuth navigateur ou SMTP externe) : extrait sur STA immédiatement puis délègue l'envoi réseau hors STA.
            bool useOAuthRelay = senderRelay.Mode == SenderRelayMode.OAuthBrowserAccount && _oauthRelayService is not null;
            bool useSmtpRelay = senderRelay.Mode == SenderRelayMode.ExternalSmtpAccount && _smtpRelayService is not null;
            if (useOAuthRelay || useSmtpRelay)
            {
                ProviderSizeLimit relaySizeLimit = AttachmentDeliveryPlanner.ResolveSizeLimit(senderRelay);
                ExtractedEmailContent extracted = ExtractMailItemOnSta(
                    mailItem,
                    entryId,
                    resolvedStoreId,
                    resolvedFolderPath,
                    rules.IncludeAttachments,
                    maxSingleAttachmentRawBytes: relaySizeLimit.MaxEncodedBytes);

                _ = Task.Run(async () =>
                {
                    OperationResult relayRes = useOAuthRelay
                        ? await _oauthRelayService!
                            .SendExtractedEmailAsync(extracted, senderRelay, recipients, rules.IncludeAttachments)
                            .ConfigureAwait(false)
                        : await _smtpRelayService!
                            .SendExtractedEmailAsync(extracted, senderRelay, recipients, rules.IncludeAttachments)
                            .ConfigureAwait(false);

                    if (relayRes.Ok)
                    {
                        try
                        {
                            await _staDispatcher.InvokeAsync(() =>
                            {
                                if (EnsureOutlookConnectedOnSta())
                                {
                                    ApplyPostForwardActionsByIdOnSta(entryId, resolvedStoreId, rules.MarkAsRead, rules.SkipAlreadyForwarded);
                                }
                            }).ConfigureAwait(false);
                        }
                        catch
                        {
                            // N'invalide pas le transfert réussi.
                        }

                        emailModel.Status = EmailTransferStatus.Forwarded;
                        emailModel.Unread = rules.MarkAsRead ? false : emailModel.Unread;
                        emailModel.ForwardedTo = recipients.ToList();
                        emailModel.ForwardedAt = DateTimeOffset.UtcNow;
                        emailModel.TransferOrigin = EmailTransferOrigin.NewMail;
                    }
                    else
                    {
                        emailModel.Status = EmailTransferStatus.Error;
                        emailModel.ErrorMessage = relayRes.Message;
                    }

                    IncomingMailDetected?.Invoke(this, emailModel);
                });
                return;
            }

            // Modes Outlook COM (auto ou compte Outlook spécifique) : exécute le transfert sur STA.
            ForwardEmailItemResult forwardResult = ForwardSingleItemOnSta(
                entryId,
                recipients,
                rules.MarkAsRead,
                rules.SkipAlreadyForwarded,
                senderRelay,
                resolvedStoreId);

            if (forwardResult.Ok)
            {
                emailModel.Status = EmailTransferStatus.Forwarded;
                emailModel.Unread = rules.MarkAsRead ? false : emailModel.Unread;
                emailModel.ForwardedTo = recipients.ToList();
                emailModel.ForwardedAt = DateTimeOffset.UtcNow;
                emailModel.TransferOrigin = EmailTransferOrigin.NewMail;
            }
            else
            {
                emailModel.Status = EmailTransferStatus.Error;
                emailModel.ErrorMessage = forwardResult.Error;
            }

            // Remonte le message traité vers le coordinateur applicatif.
            IncomingMailDetected?.Invoke(this, emailModel);
        }
        catch (Exception ex)
        {
            // Journalise toute erreur sans interrompre la boucle d'écoute.
            LogRecorded?.Invoke(this, new ListenerEventLog
            {
                EventType = "error",
                Title = "Erreur lors du traitement NewMailEx",
                Detail = ex.Message,
                EntryId = entryId
            });
        }
        finally
        {
            // Libère proprement les objets COM du dossier parent et du message.
            ComInteropHelper.SafeReleaseComObject(parentFolder);
            ComInteropHelper.SafeReleaseComObject(mailItem);
        }
    }

    /// <summary>
    /// Vérification périodique multi-boîtes (watchdog) : garantit que la session MAPI reste connectée même si
    /// Outlook est fermé, synchronise silencieusement Exchange (SendAndReceive) et inspecte la boîte de réception
    /// des boîtes mail sources sélectionnées par l'utilisateur.
    /// </summary>
    private void TriggerWatchdogInboxCheck()
    {
        // Vérifie si l'écoute est toujours active avant de solliciter le thread STA.
        lock (_listenerLock)
        {
            if (!_isListening || _disposed)
            {
                return;
            }
        }

        // Planifie un contrôle léger sur le thread STA.
        _ = _staDispatcher.InvokeAsync(() =>
        {
            // Récupère les paramètres courants d'écoute.
            IReadOnlyList<string> recipients;
            ForwardingRules rules;
            SenderRelayConfig senderRelay;
            lock (_listenerLock)
            {
                if (!_isListening)
                {
                    return;
                }
                recipients = _activeRecipients;
                rules = _activeRules.Clone();
                senderRelay = _activeSenderRelay.Clone();
            }

            // Vérifie que la session COM Outlook répond toujours ; si l'utilisateur a fermé Outlook,
            // relance silencieusement le moteur MAPI en arrière-plan et réattache NewMailEx.
            if (!EnsureOutlookConnectedOnSta(out bool reconnected))
            {
                return;
            }

            if (reconnected)
            {
                ReattachNewMailSinkOnSta();
                LogRecorded?.Invoke(this, new ListenerEventLog
                {
                    EventType = "system",
                    Title = "Reconnexion MAPI arrière-plan",
                    Detail = "Outlook fermé détecté : session MAPI relancée silencieusement en arrière-plan."
                });
            }

            // Synchronise silencieusement Exchange/IMAP (indispensable lorsque la fenêtre Outlook est fermée).
            TriggerSilentSendAndReceiveOnSta(forceImmediate: false);

            try
            {
                // Inspecte la boîte de réception de chaque boîte source sélectionnée.
                ForEachActiveMailboxInboxOnSta(rules, (storeId, storeDisplayName, inbox) =>
                {
                    object? items = null;
                    try
                    {
                        string folderId = ComInteropHelper.GetStringProperty(inbox, "EntryID");
                        string folderPath = ComInteropHelper.GetStringProperty(inbox, "FolderPath");
                        if (string.IsNullOrWhiteSpace(folderPath))
                        {
                            folderPath = $"{storeDisplayName}\\Boîte de réception";
                        }

                        // Parcourt les 25 messages les plus récents pour détecter tout nouvel EntryID non encore vu.
                        items = ComInteropHelper.GetProperty(inbox, "Items");
                        if (items is null)
                        {
                            return;
                        }

                        int totalCount = ComInteropHelper.GetIntProperty(items, "Count");
                        if (totalCount <= 0)
                        {
                            return;
                        }

                        bool sortedDescending = TrySortItemsByReceivedDescendingOnSta(items);
                        int maxToCheck = Math.Min(25, totalCount);

                        for (int offset = 0; offset < maxToCheck; offset++)
                        {
                            int index = sortedDescending ? (offset + 1) : (totalCount - offset);
                            object? item = null;
                            try
                            {
                                item = ComInteropHelper.InvokeMethod(items, "Item", index);
                                if (item is null)
                                {
                                    continue;
                                }

                                string entryId = ComInteropHelper.GetStringProperty(item, "EntryID");
                                if (!string.IsNullOrWhiteSpace(entryId) && _seenListenerEntryIds.Add(entryId))
                                {
                                    ProcessSingleNewMailOnSta(entryId, recipients, rules, senderRelay, storeId, folderId, folderPath);
                                }
                            }
                            finally
                            {
                                ComInteropHelper.SafeReleaseComObject(item);
                            }
                        }
                    }
                    finally
                    {
                        ComInteropHelper.SafeReleaseComObject(items);
                    }
                });
            }
            catch
            {
                // Si Outlook vient d'être fermé pendant l'appel, libère le proxy COM afin qu'il se relance au cycle suivant.
                if (!IsComProxyResponsiveOnSta())
                {
                    ReleaseOutlookObjectsOnSta();
                }
            }
        });
    }

    /// <summary>
    /// Enregistre les EntryID déjà présents dans la boîte de réception de chaque boîte mail sélectionnée.
    /// </summary>
    /// <returns>Le nombre de boîtes mail actives pré-indexées et surveillées.</returns>
    private int SeedExistingInboxEntryIdsOnSta(ForwardingRules rules)
    {
        // Réinitialise l'ensemble des identifiants déjà connus.
        _seenListenerEntryIds.Clear();
        int mailboxCount = 0;

        try
        {
            mailboxCount = ForEachActiveMailboxInboxOnSta(rules, (storeId, _, inbox) =>
            {
                object? items = null;
                try
                {
                    items = ComInteropHelper.GetProperty(inbox, "Items");
                    if (items is null)
                    {
                        return;
                    }

                    int totalCount = ComInteropHelper.GetIntProperty(items, "Count");
                    if (totalCount <= 0)
                    {
                        return;
                    }

                    bool sortedDescending = TrySortItemsByReceivedDescendingOnSta(items);
                    int maxToSeed = Math.Min(60, totalCount);

                    for (int offset = 0; offset < maxToSeed; offset++)
                    {
                        int index = sortedDescending ? (offset + 1) : (totalCount - offset);
                        object? item = null;
                        try
                        {
                            item = ComInteropHelper.InvokeMethod(items, "Item", index);
                            if (item is null)
                            {
                                continue;
                            }

                            string entryId = ComInteropHelper.GetStringProperty(item, "EntryID");
                            if (!string.IsNullOrWhiteSpace(entryId))
                            {
                                _seenListenerEntryIds.Add(entryId);
                                if (!string.IsNullOrWhiteSpace(storeId))
                                {
                                    _entryStoreMap[entryId] = storeId;
                                }
                            }
                        }
                        finally
                        {
                            ComInteropHelper.SafeReleaseComObject(item);
                        }
                    }
                }
                finally
                {
                    ComInteropHelper.SafeReleaseComObject(items);
                }
            });
        }
        catch
        {
            // Ne bloque jamais le démarrage de l'écoute si le pré-remplissage échoue.
        }

        return rules.FilterSourceMailboxes ? mailboxCount : Math.Max(1, mailboxCount);
    }

    /// <summary>
    /// Parcourt la boîte de réception (olFolderInbox = 6) de toutes les boîtes mail actives autorisées par <paramref name="rules"/>
    /// (compte principal, comptes secondaires Exchange/IMAP/POP et boîtes partagées), en excluant les archives et .pst.
    /// </summary>
    private int ForEachActiveMailboxInboxOnSta(ForwardingRules? rules, Action<string, string, object> onInbox)
    {
        int processedCount = 0;
        HashSet<string> visitedInboxIds = new(StringComparer.Ordinal);
        object? storesCollection = null;

        try
        {
            storesCollection = ComInteropHelper.GetProperty(_mapiNamespace!, "Stores");
            if (storesCollection is IEnumerable enumerableStores)
            {
                foreach (object? store in enumerableStores)
                {
                    if (store is null)
                    {
                        continue;
                    }

                    object? inbox = null;
                    try
                    {
                        string storeId = ComInteropHelper.GetStringProperty(store, "StoreID");
                        string displayName = ComInteropHelper.GetStringProperty(store, "DisplayName");
                        string filePath = ComInteropHelper.GetStringProperty(store, "FilePath");

                        // Exclut les magasins d'archives en ligne et les fichiers .pst de l'écoute temps réel.
                        StoreKind kind = ArchiveFolderClassifier.ClassifyStore(displayName, filePath);
                        if (kind is StoreKind.Pst or StoreKind.Archive)
                        {
                            continue;
                        }

                        // Respecte la sélection de boîtes mail sources choisie par l'utilisateur.
                        if (rules is not null && !rules.IsStoreMonitored(storeId))
                        {
                            continue;
                        }

                        // Récupère la boîte de réception propre à ce magasin (fonctionne sur comptes secondaires et boîtes partagées).
                        inbox = ComInteropHelper.InvokeMethod(store, "GetDefaultFolder", OlFolderInbox);
                        if (inbox is null)
                        {
                            continue;
                        }

                        string inboxEntryId = ComInteropHelper.GetStringProperty(inbox, "EntryID");
                        if (!string.IsNullOrWhiteSpace(inboxEntryId) && !visitedInboxIds.Add(inboxEntryId))
                        {
                            continue;
                        }

                        processedCount++;
                        onInbox(storeId, displayName, inbox);
                    }
                    catch
                    {
                        // Ignore un magasin spécial sans boîte de réception (ex. dossiers publics) sans bloquer les autres boîtes.
                    }
                    finally
                    {
                        ComInteropHelper.SafeReleaseComObject(inbox);
                        ComInteropHelper.SafeReleaseComObject(store);
                    }
                }
            }
        }
        finally
        {
            ComInteropHelper.SafeReleaseComObject(storesCollection);
        }

        // Repli sur GetDefaultFolder(6) uniquement si l'utilisateur n'a pas activé de filtre explicite.
        if (processedCount == 0 && (rules is null || !rules.FilterSourceMailboxes))
        {
            object? defaultInbox = null;
            try
            {
                defaultInbox = ComInteropHelper.InvokeMethod(_mapiNamespace!, "GetDefaultFolder", OlFolderInbox);
                if (defaultInbox is not null)
                {
                    string storeId = ComInteropHelper.GetStringProperty(defaultInbox, "StoreID");
                    processedCount = 1;
                    onInbox(storeId, "Boîte principale", defaultInbox);
                }
            }
            finally
            {
                ComInteropHelper.SafeReleaseComObject(defaultInbox);
            }
        }

        return processedCount;
    }

    /// <summary>
    /// Énumère l'ensemble des comptes d'envoi configurés dans Outlook (Session.Accounts).
    /// </summary>
    private List<OutlookAccount> EnumerateAccountsOnSta()
    {
        List<OutlookAccount> result = new();
        HashSet<string> seenEmails = new(StringComparer.OrdinalIgnoreCase);
        object? accountsCollection = null;

        try
        {
            accountsCollection = ComInteropHelper.GetProperty(_mapiNamespace!, "Accounts");
            if (accountsCollection is IEnumerable enumerableAccounts)
            {
                foreach (object? account in enumerableAccounts)
                {
                    if (account is null)
                    {
                        continue;
                    }

                    object? deliveryStore = null;
                    try
                    {
                        string smtp = ComInteropHelper.GetStringProperty(account, "SmtpAddress").Trim();
                        string displayName = ComInteropHelper.GetStringProperty(account, "DisplayName").Trim();
                        if (string.IsNullOrWhiteSpace(smtp) && EmailAddressValidator.IsValidEmail(displayName))
                        {
                            smtp = displayName;
                        }

                        if (string.IsNullOrWhiteSpace(smtp) || !seenEmails.Add(smtp))
                        {
                            continue;
                        }

                        int rawType = ComInteropHelper.GetIntProperty(account, "AccountType", fallback: 5);
                        string accountType = rawType switch
                        {
                            0 => "Exchange",
                            1 => "IMAP",
                            2 => "POP3",
                            3 => "HTTP",
                            4 => "EAS",
                            _ => "Outlook"
                        };

                        string deliveryStoreId = string.Empty;
                        try
                        {
                            deliveryStore = ComInteropHelper.GetProperty(account, "DeliveryStore");
                            if (deliveryStore is not null)
                            {
                                deliveryStoreId = ComInteropHelper.GetStringProperty(deliveryStore, "StoreID");
                            }
                        }
                        catch
                        {
                            // Certains comptes secondaires n'exposent pas DeliveryStore.
                        }

                        result.Add(new OutlookAccount
                        {
                            DisplayName = string.IsNullOrWhiteSpace(displayName) ? smtp : displayName,
                            SmtpAddress = smtp,
                            AccountType = accountType,
                            DeliveryStoreId = deliveryStoreId
                        });
                    }
                    finally
                    {
                        ComInteropHelper.SafeReleaseComObject(deliveryStore);
                        ComInteropHelper.SafeReleaseComObject(account);
                    }
                }
            }
        }
        catch
        {
            // Ignore une erreur d'énumération Accounts sans bloquer le scan principal.
        }
        finally
        {
            ComInteropHelper.SafeReleaseComObject(accountsCollection);
        }

        return result;
    }

    /// <summary>
    /// Extrait un email par son EntryID sur le thread STA afin de pouvoir le réexpédier hors COM (SMTP externe).
    /// </summary>
    private (ExtractedEmailContent? Extracted, string? Error) TryExtractEmailByIdOnSta(
        string entryId,
        string? explicitStoreId,
        bool includeAttachments,
        long? maxSingleAttachmentRawBytes = null)
    {
        object? mailItem = null;
        try
        {
            mailItem = GetItemFromIdWithStoreOnSta(entryId, explicitStoreId);
            if (mailItem is null)
            {
                return (null, "Message introuvable dans Outlook.");
            }

            int itemClass = ComInteropHelper.GetIntProperty(mailItem, "Class");
            if (itemClass != OutlookConstants.StandardMailMessageClass)
            {
                return (null, $"Classe non-email ({itemClass}).");
            }

            string storeId = explicitStoreId ?? (_entryStoreMap.TryGetValue(entryId, out string? cached) ? cached : string.Empty);
            ExtractedEmailContent extracted = ExtractMailItemOnSta(
                mailItem,
                entryId,
                storeId,
                string.Empty,
                includeAttachments,
                maxSingleAttachmentRawBytes);
            return (extracted, null);
        }
        catch (Exception ex)
        {
            return (null, ex.Message);
        }
        finally
        {
            ComInteropHelper.SafeReleaseComObject(mailItem);
        }
    }

    /// <summary>
    /// Extrait l'intégralité d'un MailItem COM (en-têtes, corps HTML/RTF/texte avec toute la mise en forme,
    /// pièces jointes et images inline CID). Évite de charger en RAM les pièces jointes dépassant déjà la limite.
    /// </summary>
    private static ExtractedEmailContent ExtractMailItemOnSta(
        object mailItem,
        string entryId,
        string storeId,
        string folderPath,
        bool includeAttachments,
        long? maxSingleAttachmentRawBytes = null)
    {
        // Lit HTMLBody dès que le format n'est pas explicitement texte brut (couvre HTML = 2, RichText Exchange = 3 et Unspecified = 0)
        // afin de conserver 100 % des couleurs, gras, italique, polices et tableaux d'origine.
        int bodyFormat = ComInteropHelper.GetIntProperty(mailItem, "BodyFormat", fallback: 2);
        string htmlBody = bodyFormat != OlFormatPlain ? ComInteropHelper.GetStringProperty(mailItem, "HTMLBody") : string.Empty;
        string textBody = ComInteropHelper.GetStringProperty(mailItem, "Body");

        ExtractedEmailContent content = new()
        {
            EntryId = entryId,
            StoreId = storeId,
            FolderPath = folderPath,
            Subject = ComInteropHelper.GetStringProperty(mailItem, "Subject"),
            SenderName = ComInteropHelper.GetStringProperty(mailItem, "SenderName"),
            SenderEmail = ResolveSenderSmtpAddressOnSta(mailItem),
            OriginalTo = ComInteropHelper.GetStringProperty(mailItem, "To"),
            OriginalCc = ComInteropHelper.GetStringProperty(mailItem, "CC"),
            ReceivedAt = ComInteropHelper.GetDateTimeProperty(mailItem, "ReceivedTime", DateTimeOffset.UtcNow),
            TextBody = textBody,
            HtmlBody = htmlBody,
            IsHtml = !string.IsNullOrWhiteSpace(htmlBody)
        };

        if (!includeAttachments)
        {
            return content;
        }

        // Extrait les pièces jointes et images inline via un sous-dossier temporaire isolé immédiatement supprimé.
        object? attachmentsCollection = null;
        string tempDir = Path.Combine(Path.GetTempPath(), $"RelaisOutlook_Ext_{Guid.NewGuid():N}");
        try
        {
            attachmentsCollection = ComInteropHelper.GetProperty(mailItem, "Attachments");
            int count = attachmentsCollection is not null ? ComInteropHelper.GetIntProperty(attachmentsCollection, "Count") : 0;
            if (count <= 0)
            {
                return content;
            }

            Directory.CreateDirectory(tempDir);

            for (int index = 1; index <= count; index++)
            {
                object? attachment = null;
                object? propAccessor = null;
                try
                {
                    attachment = ComInteropHelper.InvokeMethod(attachmentsCollection!, "Item", index);
                    if (attachment is null)
                    {
                        continue;
                    }

                    // Ne sauvegarde que les pièces jointes fichier/inline standard (olByValue = 1).
                    int attachType = ComInteropHelper.GetIntProperty(attachment, "Type", fallback: OlAttachByValue);
                    if (attachType != OlAttachByValue)
                    {
                        continue;
                    }

                    string fileName = ComInteropHelper.GetStringProperty(attachment, "FileName");
                    if (string.IsNullOrWhiteSpace(fileName))
                    {
                        fileName = $"piece_jointe_{index}.bin";
                    }

                    // Vérifie la présence d'un Content-ID MAPI (image intégrée dans le HTML via cid:...).
                    string? contentId = null;
                    try
                    {
                        propAccessor = ComInteropHelper.GetProperty(attachment, "PropertyAccessor");
                        if (propAccessor is not null)
                        {
                            string? rawCid = Convert.ToString(ComInteropHelper.InvokeMethod(propAccessor, "GetProperty", PrAttachContentIdSchema));
                            if (!string.IsNullOrWhiteSpace(rawCid))
                            {
                                contentId = rawCid.Trim().Trim('<', '>');
                            }
                        }
                    }
                    catch
                    {
                        // Pas de Content-ID -> pièce jointe fichier classique.
                    }

                    // Lit la taille MAPI avant d'écrire sur disque : si la pièce jointe (non inline) dépasse déjà la limite
                    // encodée du fournisseur (ex. 100 Mo pour Gmail 25 Mo), évite totalement de la charger en RAM.
                    long mapiSizeBytes = Math.Max(0, ComInteropHelper.GetIntProperty(attachment, "Size", fallback: 0));
                    bool isInlineCandidate = !string.IsNullOrWhiteSpace(contentId)
                        && content.IsHtml
                        && content.HtmlBody.Contains($"cid:{contentId}", StringComparison.OrdinalIgnoreCase);

                    if (!isInlineCandidate
                        && maxSingleAttachmentRawBytes.HasValue
                        && mapiSizeBytes > maxSingleAttachmentRawBytes.Value)
                    {
                        content.Attachments.Add(new ExtractedAttachment
                        {
                            FileName = fileName,
                            ContentBytes = Array.Empty<byte>(),
                            SizeBytes = mapiSizeBytes,
                            SkippedDuringExtractionForSize = true,
                            ContentId = contentId,
                            IsInline = false,
                            ContentType = ExtractedEmailComposer.GuessMimeType(fileName)
                        });
                        continue;
                    }

                    string safeName = SanitizeFileName(fileName);
                    string tempPath = Path.Combine(tempDir, $"{index}_{safeName}");
                    ComInteropHelper.InvokeMethod(attachment, "SaveAsFile", tempPath);

                    if (File.Exists(tempPath))
                    {
                        byte[] bytes = File.ReadAllBytes(tempPath);
                        content.Attachments.Add(new ExtractedAttachment
                        {
                            FileName = fileName,
                            ContentBytes = bytes,
                            SizeBytes = bytes.Length,
                            SkippedDuringExtractionForSize = false,
                            ContentId = contentId,
                            IsInline = isInlineCandidate,
                            ContentType = ExtractedEmailComposer.GuessMimeType(fileName)
                        });
                    }
                }
                catch
                {
                    // Ignore une pièce jointe protégée ou OLE non exportable sans bloquer le reste de l'email.
                }
                finally
                {
                    ComInteropHelper.SafeReleaseComObject(propAccessor);
                    ComInteropHelper.SafeReleaseComObject(attachment);
                }
            }
        }
        finally
        {
            ComInteropHelper.SafeReleaseComObject(attachmentsCollection);
            TryDeleteDirectoryQuietly(tempDir);
        }

        return content;
    }

    /// <summary>
    /// Vérifie rapidement via MAPI Attachment.Size si la somme encodée estimée des pièces jointes dépasse la limite sûre
    /// (déclenche alors le planificateur intelligent même en mode Automatique).
    /// </summary>
    private static bool ShouldUseSmartAttachmentPlanningOnSta(object mailItem, long maxEncodedBytes)
    {
        object? attachmentsCollection = null;
        try
        {
            attachmentsCollection = ComInteropHelper.GetProperty(mailItem, "Attachments");
            int count = attachmentsCollection is not null ? ComInteropHelper.GetIntProperty(attachmentsCollection, "Count") : 0;
            if (count <= 0)
            {
                return false;
            }

            long estimatedTotalEncoded = 0;
            for (int i = 1; i <= count; i++)
            {
                object? att = null;
                try
                {
                    att = ComInteropHelper.InvokeMethod(attachmentsCollection!, "Item", i);
                    if (att is null || ComInteropHelper.GetIntProperty(att, "Type", fallback: OlAttachByValue) != OlAttachByValue)
                    {
                        continue;
                    }

                    long size = Math.Max(0, ComInteropHelper.GetIntProperty(att, "Size", fallback: 0));
                    estimatedTotalEncoded += AttachmentDeliveryPlanner.EstimateEncodedAttachmentBytes(size);
                    if (estimatedTotalEncoded > maxEncodedBytes)
                    {
                        return true;
                    }
                }
                finally
                {
                    ComInteropHelper.SafeReleaseComObject(att);
                }
            }

            return false;
        }
        catch
        {
            return false;
        }
        finally
        {
            ComInteropHelper.SafeReleaseComObject(attachmentsCollection);
        }
    }

    /// <summary>
    /// Reconstruit un email extrait dans un ou plusieurs nouveaux MailItem Outlook (avec gestion intelligente des pièces jointes
    /// trop lourdes et fractionnement [1/N]..[N/N]) puis les expédie via le compte Outlook choisi (ou le compte par défaut).
    /// </summary>
    private void SendExtractedViaOutlookAccountOnSta(
        ExtractedEmailContent extracted,
        string? targetAccountEmail,
        IReadOnlyList<string> recipients,
        ProviderSizeLimit? sizeLimit = null)
    {
        ProviderSizeLimit effectiveLimit = sizeLimit ?? new ProviderSizeLimit(24L * 1024L * 1024L, 25, "Outlook");
        IReadOnlyList<PlannedEmailDelivery> plan = AttachmentDeliveryPlanner.PlanDelivery(extracted, effectiveLimit, includeAttachments: true);

        foreach (PlannedEmailDelivery part in plan)
        {
            SendSingleExtractedPartViaOutlookOnSta(part, targetAccountEmail, recipients);
        }

        if (IsOutlookRunningHeadlessOnSta())
        {
            TriggerSilentSendAndReceiveOnSta(forceImmediate: true);
        }
    }

    private void SendSingleExtractedPartViaOutlookOnSta(
        PlannedEmailDelivery part,
        string? targetAccountEmail,
        IReadOnlyList<string> recipients)
    {
        object? newMail = null;
        object? matchedAccount = null;
        object? accountsCollection = null;
        object? newRecipients = null;
        object? newAttachments = null;
        string tempDir = Path.Combine(Path.GetTempPath(), $"RelaisOutlook_Send_{Guid.NewGuid():N}");

        try
        {
            ExtractedEmailContent extracted = part.EmailPart;

            // Crée un nouveau MailItem indépendant de la boîte source (évite les blocages cross-store de Forward()).
            newMail = ComInteropHelper.InvokeMethod(_outlookApp!, "CreateItem", OlMailItem);
            if (newMail is null)
            {
                throw new InvalidOperationException("Impossible de créer un nouveau message dans Outlook.");
            }

            // Recherche le compte Outlook correspondant dans Session.Accounts si une adresse cible est imposée.
            if (!string.IsNullOrWhiteSpace(targetAccountEmail))
            {
                accountsCollection = ComInteropHelper.GetProperty(_mapiNamespace!, "Accounts");
                if (accountsCollection is IEnumerable enumerableAccounts)
                {
                    foreach (object? candidate in enumerableAccounts)
                    {
                        if (candidate is null)
                        {
                            continue;
                        }

                        string smtp = ComInteropHelper.GetStringProperty(candidate, "SmtpAddress").Trim();
                        string display = ComInteropHelper.GetStringProperty(candidate, "DisplayName").Trim();
                        if (string.Equals(smtp, targetAccountEmail, StringComparison.OrdinalIgnoreCase)
                            || string.Equals(display, targetAccountEmail, StringComparison.OrdinalIgnoreCase))
                        {
                            matchedAccount = candidate;
                            break;
                        }

                        ComInteropHelper.SafeReleaseComObject(candidate);
                    }
                }

                if (matchedAccount is not null)
                {
                    ComInteropHelper.SetProperty(newMail, "SendUsingAccount", matchedAccount);
                }
                else
                {
                    // Adresse Exchange saisie manuellement (boîte partagée / alias avec droit Envoyer en tant que ou de la part de).
                    ComInteropHelper.SetProperty(newMail, "SentOnBehalfOfName", targetAccountEmail);
                }
            }

            // Remplit l'objet (éventuellement numéroté [1/N]..[N/N]) et le corps HTML/texte préservant 100 % de la mise en forme.
            ComInteropHelper.SetProperty(newMail, "Subject", part.Subject);
            if (extracted.IsHtml)
            {
                ComInteropHelper.SetProperty(newMail, "HTMLBody", ExtractedEmailComposer.BuildForwardedHtmlBody(extracted, part.Annotation));
            }
            else
            {
                ComInteropHelper.SetProperty(newMail, "Body", ExtractedEmailComposer.BuildForwardedPlainTextBody(extracted, part.Annotation));
            }

            // Ajoute tous les destinataires de redirection.
            newRecipients = ComInteropHelper.GetProperty(newMail, "Recipients");
            if (newRecipients is not null)
            {
                foreach (string target in recipients)
                {
                    object? added = ComInteropHelper.InvokeMethod(newRecipients, "Add", target);
                    ComInteropHelper.SafeReleaseComObject(added);
                }
                _ = ComInteropHelper.InvokeMethod(newRecipients, "ResolveAll");
            }

            // Réattache les pièces jointes affectées à cette partie et restaure les Content-ID pour les images intégrées HTML.
            if (extracted.Attachments.Count > 0)
            {
                Directory.CreateDirectory(tempDir);
                newAttachments = ComInteropHelper.GetProperty(newMail, "Attachments");
                if (newAttachments is not null)
                {
                    for (int i = 0; i < extracted.Attachments.Count; i++)
                    {
                        ExtractedAttachment att = extracted.Attachments[i];
                        if (att.ContentBytes.Length == 0)
                        {
                            continue;
                        }

                        string tempPath = Path.Combine(tempDir, $"{i}_{SanitizeFileName(att.FileName)}");
                        File.WriteAllBytes(tempPath, att.ContentBytes);

                        object? addedAtt = null;
                        object? attPropAccessor = null;
                        try
                        {
                            addedAtt = ComInteropHelper.InvokeMethod(newAttachments, "Add", tempPath, OlAttachByValue, Type.Missing, att.FileName);
                            if (addedAtt is not null && att.IsInline && !string.IsNullOrWhiteSpace(att.ContentId))
                            {
                                attPropAccessor = ComInteropHelper.GetProperty(addedAtt, "PropertyAccessor");
                                if (attPropAccessor is not null)
                                {
                                    _ = ComInteropHelper.InvokeMethod(attPropAccessor, "SetProperty", PrAttachContentIdSchema, att.ContentId);
                                }
                            }
                        }
                        finally
                        {
                            ComInteropHelper.SafeReleaseComObject(attPropAccessor);
                            ComInteropHelper.SafeReleaseComObject(addedAtt);
                        }
                    }
                }
            }

            // Expédie le nouveau message depuis le compte désigné.
            ComInteropHelper.InvokeMethod(newMail, "Send");
        }
        finally
        {
            ComInteropHelper.SafeReleaseComObject(newAttachments);
            ComInteropHelper.SafeReleaseComObject(newRecipients);
            ComInteropHelper.SafeReleaseComObject(matchedAccount);
            ComInteropHelper.SafeReleaseComObject(accountsCollection);
            ComInteropHelper.SafeReleaseComObject(newMail);
            TryDeleteDirectoryQuietly(tempDir);
        }
    }

    /// <summary>
    /// Applique le marquage comme lu et la catégorie anti-doublon sur un MailItem COM déjà ouvert.
    /// </summary>
    private static void ApplyPostForwardActionsOnSta(object mailItem, bool markAsRead, bool tagForwardedCategory)
    {
        bool needsSave = false;
        if (markAsRead)
        {
            ComInteropHelper.SetProperty(mailItem, "UnRead", false);
            needsSave = true;
        }

        if (tagForwardedCategory)
        {
            string existingCategories = ComInteropHelper.GetStringProperty(mailItem, "Categories");
            string updatedCategories = ArchiveFolderClassifier.AppendForwardedCategory(existingCategories);
            ComInteropHelper.SetProperty(mailItem, "Categories", updatedCategories);
            needsSave = true;
        }

        if (needsSave)
        {
            ComInteropHelper.InvokeMethod(mailItem, "Save");
        }
    }

    /// <summary>
    /// Rouvre un MailItem par EntryID/StoreID sur STA pour appliquer lu + catégorie après un envoi SMTP externe réussi.
    /// </summary>
    private void ApplyPostForwardActionsByIdOnSta(string entryId, string? storeId, bool markAsRead, bool tagForwardedCategory)
    {
        if (!markAsRead && !tagForwardedCategory)
        {
            return;
        }

        object? mailItem = null;
        try
        {
            mailItem = GetItemFromIdWithStoreOnSta(entryId, storeId);
            if (mailItem is not null)
            {
                ApplyPostForwardActionsOnSta(mailItem, markAsRead, tagForwardedCategory);
            }
        }
        finally
        {
            ComInteropHelper.SafeReleaseComObject(mailItem);
        }
    }

    private static string SanitizeFileName(string fileName)
    {
        char[] invalid = Path.GetInvalidFileNameChars();
        char[] buffer = fileName.ToCharArray();
        for (int i = 0; i < buffer.Length; i++)
        {
            if (Array.IndexOf(invalid, buffer[i]) >= 0)
            {
                buffer[i] = '_';
            }
        }
        string clean = new(buffer);
        return string.IsNullOrWhiteSpace(clean) ? "attachment.bin" : clean;
    }

    private static void TryDeleteDirectoryQuietly(string path)
    {
        try
        {
            if (Directory.Exists(path))
            {
                Directory.Delete(path, recursive: true);
            }
        }
        catch
        {
            // Ignore un verrou temporaire Windows.
        }
    }

    /// <summary>
    /// Récupère un objet MAPI via GetItemFromID(entryId, storeId) lorsque le StoreID est connu (fiabilité multi-boîtes),
    /// avec repli automatique sur GetItemFromID(entryId).
    /// </summary>
    private object? GetItemFromIdWithStoreOnSta(string entryId, string? explicitStoreId = null)
    {
        string? storeId = !string.IsNullOrWhiteSpace(explicitStoreId)
            ? explicitStoreId
            : (_entryStoreMap.TryGetValue(entryId, out string? cached) ? cached : null);

        if (!string.IsNullOrWhiteSpace(storeId) && !storeId.StartsWith("store-primary-com", StringComparison.Ordinal))
        {
            try
            {
                object? itemWithStore = ComInteropHelper.InvokeMethod(_mapiNamespace!, "GetItemFromID", entryId, storeId);
                if (itemWithStore is not null)
                {
                    return itemWithStore;
                }
            }
            catch
            {
                // Tente le repli sans StoreID.
            }
        }

        return ComInteropHelper.InvokeMethod(_mapiNamespace!, "GetItemFromID", entryId);
    }

    /// <summary>
    /// Enregistre dans le cache interne l'association EntryID -> StoreID pour fiabiliser les transferts multi-boîtes et .pst.
    /// </summary>
    private void RegisterEntryStoreMappings(IEnumerable<OutlookEmail> emails)
    {
        foreach (OutlookEmail email in emails)
        {
            if (!string.IsNullOrWhiteSpace(email.EntryId) && !string.IsNullOrWhiteSpace(email.StoreId))
            {
                _entryStoreMap[email.EntryId] = email.StoreId;
            }
        }
    }

    /// <summary>
    /// Analyse un magasin MAPI complet et retourne le modèle du magasin, ses sous-dossiers et ses emails.
    /// </summary>
    private static (OutlookStore Store, List<OutlookFolder> Folders, List<OutlookEmail> Emails) ScanSingleStoreOnSta(
        object store,
        string defaultStoreName,
        bool archivesOnly)
    {
        // Extrait les métadonnées principales du magasin MAPI.
        string storeId = ComInteropHelper.GetStringProperty(store, "StoreID");
        string displayName = ComInteropHelper.GetStringProperty(store, "DisplayName");
        string filePath = ComInteropHelper.GetStringProperty(store, "FilePath");
        StoreKind storeKind = ArchiveFolderClassifier.ClassifyStore(displayName, filePath);
        bool isPst = storeKind == StoreKind.Pst;

        // Calcule la taille sur disque en mégaoctets si le fichier local existe.
        long sizeMB = 0;
        if (!string.IsNullOrWhiteSpace(filePath) && File.Exists(filePath))
        {
            // Lit la taille exacte du fichier .ost ou .pst.
            sizeMB = (long)Math.Round(new FileInfo(filePath).Length / (1024d * 1024d));
        }

        // Prépare les listes de sortie pour ce magasin.
        List<OutlookFolder> foldersOut = new();
        List<OutlookEmail> emailsOut = new();
        int totalItems = 0;
        int unreadCount = 0;
        int totalFolderCount = 0;

        // Récupère le dossier racine et parcourt récursivement toute son arborescence.
        object? rootFolder = null;
        try
        {
            // Récupère le dossier racine du magasin.
            rootFolder = ComInteropHelper.InvokeMethod(store, "GetRootFolder");
            if (rootFolder is not null)
            {
                // Parcourt récursivement les sous-dossiers en libérant chaque référence COM au fur et à mesure.
                TraverseFoldersRecursivelyOnSta(
                    rootFolder,
                    storeId,
                    storeKind,
                    isPst,
                    archivesOnly,
                    foldersOut,
                    emailsOut,
                    ref totalFolderCount,
                    ref totalItems,
                    ref unreadCount);
            }
        }
        catch
        {
            // Certains magasins système spéciaux ne possèdent pas de dossier racine parcourable.
        }
        finally
        {
            // Libère le dossier racine.
            ComInteropHelper.SafeReleaseComObject(rootFolder);
        }

        // Construit l'entité domaine du magasin scanné.
        OutlookStore storeModel = new()
        {
            Id = storeId,
            DisplayName = displayName,
            EmailAddress = isPst ? "Archive locale (.pst)" : displayName,
            FilePath = filePath,
            StoreKind = storeKind,
            IsDefault = string.Equals(displayName, defaultStoreName, StringComparison.OrdinalIgnoreCase),
            SizeMB = sizeMB,
            FolderCount = totalFolderCount,
            TotalItems = totalItems,
            UnreadCount = unreadCount
        };

        // Retourne le triplet complet du magasin.
        return (storeModel, foldersOut, emailsOut);
    }

    /// <summary>
    /// Parcourt récursivement tous les sous-dossiers d'un dossier MAPI parent.
    /// </summary>
    private static void TraverseFoldersRecursivelyOnSta(
        object parentFolder,
        string storeId,
        StoreKind storeKind,
        bool isPst,
        bool archivesOnly,
        List<OutlookFolder> foldersOut,
        List<OutlookEmail> emailsOut,
        ref int totalFolderCount,
        ref int totalItems,
        ref int unreadCount)
    {
        // Récupère la collection Folders du dossier parent.
        object? subFolders = null;
        try
        {
            subFolders = ComInteropHelper.GetProperty(parentFolder, "Folders");
            if (subFolders is not IEnumerable enumerableSubFolders)
            {
                return;
            }

            // Parcourt chaque sous-dossier direct.
            foreach (object? folder in enumerableSubFolders)
            {
                if (folder is null)
                {
                    continue;
                }

                try
                {
                    // Lit le nom du dossier courant et ignore les dossiers techniques/cachés Exchange ou non-mail.
                    string folderName = ComInteropHelper.GetStringProperty(folder, "Name");
                    if (!IsUserMailFolderOnSta(folder, folderName))
                    {
                        continue;
                    }

                    // Incrémente le compteur global de dossiers du magasin.
                    totalFolderCount++;

                    // Lit les métadonnées du sous-dossier courant.
                    string folderId = ComInteropHelper.GetStringProperty(folder, "EntryID");
                    string folderPath = ComInteropHelper.GetStringProperty(folder, "FolderPath");
                    bool isArchiveFolder = ArchiveFolderClassifier.IsArchiveFolder(storeKind, folderName);

                    // Traite ce dossier si on scanne tout ou s'il s'agit bien d'un dossier d'archive.
                    if (!archivesOnly || isArchiveFolder)
                    {
                        // Lit la collection Items du dossier courant.
                        object? items = null;
                        try
                        {
                            items = ComInteropHelper.GetProperty(folder, "Items");
                            int folderItemCount = items is not null ? ComInteropHelper.GetIntProperty(items, "Count") : 0;
                            int folderUnreadCount = ComInteropHelper.GetIntProperty(folder, "UnReadItemCount");

                            // Agrège les compteurs sur le magasin parent.
                            totalItems += folderItemCount;
                            unreadCount += folderUnreadCount;

                            // Ajoute la fiche dossier au résultat.
                            foldersOut.Add(new OutlookFolder
                            {
                                Id = folderId,
                                StoreId = storeId,
                                Name = folderName,
                                FullPath = folderPath,
                                ItemCount = folderItemCount,
                                UnreadCount = folderUnreadCount,
                                IsArchive = isArchiveFolder,
                                YearTag = ArchiveFolderClassifier.ExtractYearTag(folderName)
                            });

                            // Scanne jusqu'à MaxEmailsScannedPerFolder emails standard (Classe 43) triés du plus récent au plus ancien.
                            if (items is IEnumerable enumerableItems)
                            {
                                try
                                {
                                    // Trie la collection MAPI par date de réception décroissante pour obtenir les messages les plus récents.
                                    _ = ComInteropHelper.InvokeMethod(items, "Sort", "[ReceivedTime]", true);
                                }
                                catch
                                {
                                    // Certains dossiers spéciaux n'autorisent pas le tri MAPI ; poursuit dans l'ordre naturel.
                                }

                                int extractedCount = 0;
                                foreach (object? item in enumerableItems)
                                {
                                    // Respecte la borne de performance par dossier.
                                    if (extractedCount >= OutlookConstants.MaxEmailsScannedPerFolder)
                                    {
                                        ComInteropHelper.SafeReleaseComObject(item);
                                        break;
                                    }

                                    if (item is null)
                                    {
                                        continue;
                                    }

                                    try
                                    {
                                        // Ne retient que les emails standard Outlook (Classe 43).
                                        int itemClass = ComInteropHelper.GetIntProperty(item, "Class");
                                        if (itemClass == OutlookConstants.StandardMailMessageClass)
                                        {
                                            // Mappe le message COM vers l'entité domaine.
                                            emailsOut.Add(MapMailItemToDomain(item, storeId, folderId, folderPath, isArchiveFolder, isPst));
                                            extractedCount++;
                                        }
                                    }
                                    catch
                                    {
                                        // Ignore un élément corrompu ou protégé sans bloquer le reste du dossier.
                                    }
                                    finally
                                    {
                                        // Libère immédiatement chaque MailItem COM pour maîtriser la mémoire.
                                        ComInteropHelper.SafeReleaseComObject(item);
                                    }
                                }
                            }
                        }
                        finally
                        {
                            // Libère la collection Items.
                            ComInteropHelper.SafeReleaseComObject(items);
                        }
                    }

                    // Descend récursivement dans les sous-dossiers éventuels.
                    TraverseFoldersRecursivelyOnSta(
                        folder,
                        storeId,
                        storeKind,
                        isPst,
                        archivesOnly,
                        foldersOut,
                        emailsOut,
                        ref totalFolderCount,
                        ref totalItems,
                        ref unreadCount);
                }
                finally
                {
                    // Libère la référence COM du dossier courant.
                    ComInteropHelper.SafeReleaseComObject(folder);
                }
            }
        }
        catch
        {
            // Ignore un dossier dont les sous-dossiers sont inaccessibles.
        }
        finally
        {
            // Libère la collection Folders.
            ComInteropHelper.SafeReleaseComObject(subFolders);
        }
    }

    /// <summary>
    /// Convertit un objet COM MailItem en entité métier <see cref="OutlookEmail"/>.
    /// </summary>
    private static OutlookEmail MapMailItemToDomain(
        object mailItem,
        string storeId,
        string folderId,
        string folderPath,
        bool isArchive,
        bool isPst)
    {
        // Lit le corps texte et extrait un aperçu propre sur une seule ligne.
        string rawBody = ComInteropHelper.GetStringProperty(mailItem, "Body");
        int previewLength = Math.Min(OutlookConstants.EmailPreviewMaxLength, rawBody.Length);
        string preview = rawBody[..previewLength].Replace("\r\n", " ").Replace("\n", " ").Trim();

        // Vérifie la présence de la catégorie anti-doublon RelaisOutlookTransfere.
        string categories = ComInteropHelper.GetStringProperty(mailItem, "Categories");
        bool alreadyForwarded = ArchiveFolderClassifier.HasForwardedCategory(categories);

        // Vérifie si le message contient au moins une pièce jointe.
        bool hasAttachments = false;
        object? attachments = ComInteropHelper.GetProperty(mailItem, "Attachments");
        try
        {
            // Lit le compteur de pièces jointes.
            hasAttachments = attachments is not null && ComInteropHelper.GetIntProperty(attachments, "Count") > 0;
        }
        finally
        {
            // Libère la collection Attachments.
            ComInteropHelper.SafeReleaseComObject(attachments);
        }

        // Calcule la taille du message en kilooctets.
        long sizeBytes = ComInteropHelper.GetLongProperty(mailItem, "Size");
        long sizeKB = (long)Math.Round(sizeBytes / 1024d);

        // Résout l'adresse SMTP réelle lorsque l'expéditeur est un compte Exchange/Office 365 (type EX).
        string senderEmail = ResolveSenderSmtpAddressOnSta(mailItem);

        // Retourne l'entité domaine complète.
        return new OutlookEmail
        {
            EntryId = ComInteropHelper.GetStringProperty(mailItem, "EntryID"),
            StoreId = storeId,
            FolderId = folderId,
            FolderPath = folderPath,
            SenderName = ComInteropHelper.GetStringProperty(mailItem, "SenderName"),
            SenderEmail = senderEmail,
            Subject = ComInteropHelper.GetStringProperty(mailItem, "Subject"),
            Preview = preview,
            ReceivedAt = ComInteropHelper.GetDateTimeProperty(mailItem, "ReceivedTime", DateTimeOffset.UtcNow),
            Unread = ComInteropHelper.GetBoolProperty(mailItem, "UnRead"),
            HasAttachments = hasAttachments,
            SizeKB = sizeKB,
            MessageClass = ComInteropHelper.GetIntProperty(mailItem, "Class", OutlookConstants.StandardMailMessageClass),
            IsArchive = isArchive,
            IsPst = isPst,
            Status = alreadyForwarded ? EmailTransferStatus.Forwarded : EmailTransferStatus.Pending,
            ForwardedTo = new List<string>()
        };
    }

    // Propriétés MAPI standard utilisées pour détecter les dossiers cachés et résoudre les adresses SMTP Exchange.
    private const string PrAttrHiddenSchema = "http://schemas.microsoft.com/mapi/proptag/0x10F4000B";
    private const string PrSenderSmtpAddressSchema = "http://schemas.microsoft.com/mapi/proptag/0x5D01001F";
    private const string PrSentRepresentingSmtpSchema = "http://schemas.microsoft.com/mapi/proptag/0x5D02001F";
    private const string PrSmtpAddressSchema = "http://schemas.microsoft.com/mapi/proptag/0x39FE001E";

    // Noms de dossiers système internes Outlook/Exchange à masquer de l'explorateur de boîtes.
    private static readonly HashSet<string> SystemFolderBlocklist = new(StringComparer.OrdinalIgnoreCase)
    {
        "Recipient Cache",
        "Social Activity Notifications",
        "Yammer Root",
        "Racine de Yammer",
        "Outbound",
        "Inbound",
        "Feeds",
        "ExternalContacts",
        "Files",
        "Fichiers",
        "Conversation Action Settings",
        "Quick Step Settings",
        "Paramètres d'action de conversation",
        "Paramètres d'action rapide",
        "Sync Issues",
        "Problèmes de synchronisation",
        "Local Failures",
        "Échecs locaux",
        "Server Failures",
        "Échecs du serveur",
        "Conflicts",
        "Conflits",
        "RSS Feeds",
        "Flux RSS",
        "Suggested Contacts",
        "Contacts suggérés",
        "Calendar Logging"
    };

    /// <summary>
    /// Détermine si un dossier MAPI est un véritable dossier de messagerie visible par l'utilisateur.
    /// Écarte les dossiers Contacts/Tâches/Calendrier, les dossiers cachés Exchange (PR_ATTR_HIDDEN) et les GUID techniques.
    /// </summary>
    private static bool IsUserMailFolderOnSta(object folder, string folderName)
    {
        // Rejette tout dossier sans nom ou dont le nom est un GUID technique (ex. "{06967759-...}").
        if (string.IsNullOrWhiteSpace(folderName) || Guid.TryParse(folderName.Trim(), out _))
        {
            return false;
        }

        // Rejette les dossiers techniques connus d'Exchange / Office 365.
        if (SystemFolderBlocklist.Contains(folderName.Trim()))
        {
            return false;
        }

        // Ne conserve que les dossiers d'emails standard (olMailItem = 0).
        int defaultItemType = ComInteropHelper.GetIntProperty(folder, "DefaultItemType", fallback: -1);
        if (defaultItemType != 0)
        {
            return false;
        }

        // Vérifie l'attribut MAPI PR_ATTR_HIDDEN pour masquer les dossiers internes cachés d'Outlook.
        object? propAccessor = null;
        try
        {
            propAccessor = ComInteropHelper.GetProperty(folder, "PropertyAccessor");
            if (propAccessor is not null)
            {
                object? hiddenVal = ComInteropHelper.InvokeMethod(propAccessor, "GetProperty", PrAttrHiddenSchema);
                if (hiddenVal is bool isHidden && isHidden)
                {
                    return false;
                }
            }
        }
        catch
        {
            // L'attribut PR_ATTR_HIDDEN est souvent absent sur les dossiers normaux / PST : considéré comme visible.
        }
        finally
        {
            ComInteropHelper.SafeReleaseComObject(propAccessor);
        }

        return true;
    }

    /// <summary>
    /// Résout l'adresse SMTP lisible d'un email (convertit les chemins internes Exchange "/O=EXCHANGELABS/..." en SMTP).
    /// </summary>
    private static string ResolveSenderSmtpAddressOnSta(object mailItem)
    {
        string rawAddress = ComInteropHelper.GetStringProperty(mailItem, "SenderEmailAddress").Trim();
        string addressType = ComInteropHelper.GetStringProperty(mailItem, "SenderEmailType").Trim();

        bool isExchangeDn = string.Equals(addressType, "EX", StringComparison.OrdinalIgnoreCase)
            || rawAddress.StartsWith("/O=", StringComparison.OrdinalIgnoreCase);

        // Si l'adresse est déjà une adresse SMTP standard, la retourne directement.
        if (!isExchangeDn && rawAddress.Contains('@'))
        {
            return rawAddress;
        }

        // 1. Tente la lecture directe de PR_SENDER_SMTP_ADDRESS / PR_SENT_REPRESENTING_SMTP_ADDRESS sur le MailItem.
        object? mailPropAccessor = null;
        try
        {
            mailPropAccessor = ComInteropHelper.GetProperty(mailItem, "PropertyAccessor");
            if (mailPropAccessor is not null)
            {
                foreach (string schema in new[] { PrSenderSmtpAddressSchema, PrSentRepresentingSmtpSchema })
                {
                    try
                    {
                        string? smtp = Convert.ToString(ComInteropHelper.InvokeMethod(mailPropAccessor, "GetProperty", schema));
                        if (!string.IsNullOrWhiteSpace(smtp) && smtp.Contains('@'))
                        {
                            return smtp.Trim();
                        }
                    }
                    catch
                    {
                        // Propriété non présente sur cet item, passe à la suivante.
                    }
                }
            }
        }
        catch
        {
            // Ignore les erreurs PropertyAccessor et tente l'objet Sender.
        }
        finally
        {
            ComInteropHelper.SafeReleaseComObject(mailPropAccessor);
        }

        // 2. Fallback via l'objet COM Sender (AddressEntry) -> PR_SMTP_ADDRESS ou GetExchangeUser().PrimarySmtpAddress.
        object? sender = null;
        object? senderPropAccessor = null;
        object? exchangeUser = null;
        try
        {
            sender = ComInteropHelper.GetProperty(mailItem, "Sender");
            if (sender is not null)
            {
                try
                {
                    senderPropAccessor = ComInteropHelper.GetProperty(sender, "PropertyAccessor");
                    if (senderPropAccessor is not null)
                    {
                        string? smtp = Convert.ToString(ComInteropHelper.InvokeMethod(senderPropAccessor, "GetProperty", PrSmtpAddressSchema));
                        if (!string.IsNullOrWhiteSpace(smtp) && smtp.Contains('@'))
                        {
                            return smtp.Trim();
                        }
                    }
                }
                catch
                {
                    // Poursuit vers GetExchangeUser().
                }

                exchangeUser = ComInteropHelper.InvokeMethod(sender, "GetExchangeUser");
                if (exchangeUser is not null)
                {
                    string primarySmtp = ComInteropHelper.GetStringProperty(exchangeUser, "PrimarySmtpAddress").Trim();
                    if (!string.IsNullOrWhiteSpace(primarySmtp) && primarySmtp.Contains('@'))
                    {
                        return primarySmtp;
                    }
                }
            }
        }
        catch
        {
            // Ignore toute indisponibilité GAL/Exchange hors-ligne.
        }
        finally
        {
            ComInteropHelper.SafeReleaseComObject(exchangeUser);
            ComInteropHelper.SafeReleaseComObject(senderPropAccessor);
            ComInteropHelper.SafeReleaseComObject(sender);
        }

        // Si aucune adresse SMTP n'est résoluble et que l'adresse brute est un DN technique Exchange, retourne vide plutôt que /O=EXCHANGELABS/...
        return isExchangeDn ? string.Empty : rawAddress;
    }

    /// <summary>
    /// Récupère le nom d'affichage du magasin par défaut MAPI en libérant proprement l'objet COM.
    /// </summary>
    private string GetDefaultStoreDisplayNameOnSta()
    {
        object? defaultStore = null;
        try
        {
            defaultStore = ComInteropHelper.GetProperty(_mapiNamespace!, "DefaultStore");
            return defaultStore is not null ? ComInteropHelper.GetStringProperty(defaultStore, "DisplayName") : string.Empty;
        }
        catch
        {
            return string.Empty;
        }
        finally
        {
            ComInteropHelper.SafeReleaseComObject(defaultStore);
        }
    }

    /// <summary>
    /// Initialise les objets COM Outlook.Application et MAPI sur le thread STA (y compris en mode arrière-plan
    /// silencieux lorsque la fenêtre Outlook est fermée).
    /// </summary>
    private bool EnsureOutlookConnectedOnSta() => EnsureOutlookConnectedOnSta(out _);

    /// <summary>
    /// Initialise ou reconnecte silencieusement Outlook COM et MAPI sur le thread STA.
    /// </summary>
    private bool EnsureOutlookConnectedOnSta(out bool reconnected)
    {
        reconnected = false;

        // Si déjà initialisé, vérifie réellement (sans avaler les exceptions COM) que le proxy répond encore.
        if (_outlookApp is not null && _mapiNamespace is not null)
        {
            if (IsComProxyResponsiveOnSta())
            {
                return true;
            }

            // Outlook a été fermé ou redémarré : libère les anciens proxies COM devenus invalides.
            ReleaseOutlookObjectsOnSta();
        }

        try
        {
            // Résout le ProgID COM "Outlook.Application" sans aucune bibliothèque externe.
            Type? outlookType = Type.GetTypeFromProgID("Outlook.Application", throwOnError: false);
            if (outlookType is null)
            {
                // Outlook Classic n'est pas enregistré sur ce poste.
                return false;
            }

            // Se rattache à Outlook ou démarre silencieusement le moteur Outlook en arrière-plan (sans fenêtre).
            _outlookApp = Activator.CreateInstance(outlookType);
            if (_outlookApp is null)
            {
                return false;
            }

            // Ouvre l'espace de noms MAPI interne d'Outlook.
            _mapiNamespace = ComInteropHelper.InvokeMethod(_outlookApp, "GetNamespace", "MAPI");
            if (_mapiNamespace is null)
            {
                ReleaseOutlookObjectsOnSta();
                return false;
            }

            // Ouvre explicitement la session MAPI sur le profil par défaut sans boîte de dialogue (ShowDialog = false, NewSession = false).
            // Indispensable lorsque la fenêtre Outlook est fermée pour activer les magasins Exchange et SendAndReceive.
            try
            {
                _ = ComInteropHelper.InvokeMethod(_mapiNamespace, "Logon", Type.Missing, Type.Missing, false, false);
            }
            catch
            {
                // Si une session MAPI est déjà ouverte sur ce processus Outlook, Logon peut être ignoré sans impact.
            }

            reconnected = true;
            return true;
        }
        catch
        {
            // Nettoie toute ressource partiellement créée en cas d'échec.
            ReleaseOutlookObjectsOnSta();
            return false;
        }
    }

    /// <summary>
    /// Vérifie activement que les proxies COM Outlook et MAPI répondent encore (détecte RPC_E_DISCONNECTED si Outlook est fermé).
    /// </summary>
    private bool IsComProxyResponsiveOnSta()
    {
        if (_outlookApp is null || _mapiNamespace is null)
        {
            return false;
        }

        try
        {
            // Appelle GetProperty directement (sans avaler les exceptions COM contrairement à GetStringProperty).
            _ = ComInteropHelper.GetProperty(_outlookApp, "Version");
            _ = ComInteropHelper.GetProperty(_mapiNamespace, "CurrentProfileName");
            return true;
        }
        catch
        {
            return false;
        }
    }

    /// <summary>
    /// Indique si Outlook tourne actuellement sans fenêtre visible (mode arrière-plan COM pur).
    /// </summary>
    private bool IsOutlookRunningHeadlessOnSta()
    {
        if (_outlookApp is null)
        {
            return false;
        }

        object? explorers = null;
        try
        {
            explorers = ComInteropHelper.GetProperty(_outlookApp, "Explorers");
            return explorers is null || ComInteropHelper.GetIntProperty(explorers, "Count") == 0;
        }
        catch
        {
            return true;
        }
        finally
        {
            ComInteropHelper.SafeReleaseComObject(explorers);
        }
    }

    /// <summary>
    /// Déclenche une synchronisation Envoi/Réception silencieuse (ShowProgressDialog = false) afin de recevoir
    /// les emails Exchange et vider la Boîte d'envoi même lorsque la fenêtre Outlook est fermée.
    /// </summary>
    private void TriggerSilentSendAndReceiveOnSta(bool forceImmediate)
    {
        if (_mapiNamespace is null)
        {
            return;
        }

        DateTimeOffset now = DateTimeOffset.UtcNow;
        if (!forceImmediate && (now - _lastSilentSyncUtc).TotalSeconds < 10)
        {
            return;
        }

        try
        {
            _ = ComInteropHelper.InvokeMethod(_mapiNamespace, "SendAndReceive", false);
            _lastSilentSyncUtc = now;
        }
        catch
        {
            // Ignore silencieusement les erreurs transitoires réseau/Exchange.
        }
    }

    /// <summary>
    /// Réattache le récepteur d'événements NewMailEx après une reconnexion silencieuse à Outlook.
    /// </summary>
    private void ReattachNewMailSinkOnSta()
    {
        if (_outlookApp is null)
        {
            return;
        }

        _newMailSink?.Dispose();
        _newMailSink = new OutlookNewMailEventSink(HandleNewMailExCollectionOnSta);
        _ = _newMailSink.TryAttach(_outlookApp);
    }

    /// <summary>
    /// Trie une collection MAPI Items par date de réception décroissante si le fournisseur le permet.
    /// </summary>
    private static bool TrySortItemsByReceivedDescendingOnSta(object items)
    {
        try
        {
            _ = ComInteropHelper.InvokeMethod(items, "Sort", "[ReceivedTime]", true);
            return true;
        }
        catch
        {
            return false;
        }
    }

    /// <summary>
    /// Vérifie la connexion Outlook COM ou lève une exception explicite en français.
    /// </summary>
    private void EnsureOutlookConnectedOrThrow()
    {
        if (!EnsureOutlookConnectedOnSta())
        {
            throw new InvalidOperationException(
                "Impossible de se connecter à Microsoft Outlook Classic (COM/MAPI). Vérifiez qu'Outlook Bureau est installé et configuré.");
        }
    }

    /// <summary>
    /// Libère proprement les références COM Outlook principales sur le thread STA.
    /// </summary>
    private void ReleaseOutlookObjectsOnSta()
    {
        // Détache d'abord le sink d'événements NewMailEx.
        _newMailSink?.Dispose();
        _newMailSink = null;

        // Libère MAPI puis Outlook.Application.
        ComInteropHelper.SafeReleaseComObject(_mapiNamespace);
        ComInteropHelper.SafeReleaseComObject(_outlookApp);
        _mapiNamespace = null;
        _outlookApp = null;
    }

    /// <summary>
    /// Formate un libellé lisible distinguant Windows 10 et Windows 11 d'après le numéro de build.
    /// </summary>
    private static string BuildWindowsPlatformLabel()
    {
        // Récupère la version exacte du noyau Windows.
        Version osVersion = Environment.OSVersion.Version;
        // Windows 11 commence officiellement au numéro de build 22000.
        string marketingName = osVersion.Build >= 22000 ? "Windows 11" : "Windows 10";
        // Retourne un libellé clair incluant le numéro de build exact.
        return $"{marketingName} (Build {osVersion.Build})";
    }

    /// <summary>
    /// Libère la minuterie, les abonnements COM et arrête proprement le thread STA.
    /// </summary>
    public void Dispose()
    {
        // Évite toute double libération.
        if (_disposed)
        {
            return;
        }

        // Coupe immédiatement le drapeau d'écoute et la minuterie.
        lock (_listenerLock)
        {
            _isListening = false;
        }

        if (_oauthRelayService is not null)
        {
            _oauthRelayService.TokensRefreshed -= OnOAuthTokensRefreshed;
        }

        _watchdogTimer?.Dispose();
        _watchdogTimer = null;

        try
        {
            // Demande la libération déterministe des objets COM sur le thread STA avant sa fermeture.
            _staDispatcher.InvokeAsync(ReleaseOutlookObjectsOnSta).GetAwaiter().GetResult();
        }
        catch
        {
            // Ignore si le répartiteur est déjà en cours d'arrêt.
        }

        // Arrête le thread STA.
        _staDispatcher.Dispose();
        // Marque l'instance comme libérée.
        _disposed = true;
    }
}
