// Importation des interfaces de la couche Application.
using RelaisOutlook.Application.Interfaces;
// Importation des modèles de résultats et requêtes.
using RelaisOutlook.Application.Models;
// Importation des constantes métier.
using RelaisOutlook.Domain.Constants;
// Importation des entités du domaine.
using RelaisOutlook.Domain.Entities;
// Importation des énumérations du domaine.
using RelaisOutlook.Domain.Enums;
// Importation des règles métier pures d'éligibilité.
using RelaisOutlook.Domain.Services;

// Déclaration de l'espace de noms dédié aux cas d'usage applicatifs.
namespace RelaisOutlook.Application.UseCases;

/// <summary>
/// Orchestrateur principal de la couche Application coordonnant la configuration, les scans Outlook,
/// le montage .pst, les transferts unitaires/par lots et l'écoute temps réel NewMailEx.
/// </summary>
public sealed class RelaisOutlookCoordinator : IDisposable
{
    // Passerelle d'accès à Outlook (COM natif Windows ou agent HTTP local).
    private readonly IOutlookGateway _outlookGateway;

    // Magasin de persistance locale JSON.
    private readonly IConfigurationStore _configurationStore;

    // Service dédié à la gestion des destinataires, règles et démarrage Windows.
    private readonly RecipientManagementService _recipientService;

    // Service optionnel d'envoi SMTP externe (utilisé pour tester et relayer via un compte externe saisi manuellement).
    private readonly ISmtpRelayService? _smtpRelayService;

    // Service optionnel OAuth 2.0 navigateur (connexion 2FA Microsoft / Google + envoi Graph/Gmail API).
    private readonly IOAuthBrowserRelayService? _oauthRelayService;

    // Protecteur local des secrets (DPAPI Windows) pour chiffrer les mots de passe SMTP et jetons OAuth.
    private readonly ISecretProtector? _secretProtector;

    // Contrôleur Pause / Reprise / Annulation pour les transferts par lots d'archives.
    private readonly BatchExecutionController _batchController = new();

    // Verrou interne protégeant la cohérence des listes en mémoire lors d'événements asynchrones.
    private readonly object _stateLock = new();

    // Indique si l'objet a déjà été libéré.
    private bool _disposed;

    // Configuration utilisateur active (destinataires, règles, expéditeur, fichiers .pst, thème, historique).
    public AppConfiguration Configuration { get; private set; } = AppConfiguration.CreateDefault();

    // Informations techniques sur l'environnement détecté.
    public SystemEnvironmentInfo EnvironmentInfo { get; private set; } = new();

    // Liste des magasins Outlook découverts.
    public List<OutlookStore> Stores { get; private set; } = new();

    // Liste des comptes d'envoi configurés dans le profil Outlook courant (Session.Accounts).
    public List<OutlookAccount> Accounts { get; private set; } = new();

    // Liste des dossiers Outlook découverts.
    public List<OutlookFolder> Folders { get; private set; } = new();

    // Liste consolidée des emails connus (boîtes actives, archives, .pst et historique transféré).
    public List<OutlookEmail> Emails { get; private set; } = new();

    // Indique si l'écoute temps réel NewMailEx est actuellement active.
    public bool IsListening { get; private set; }

    // Horodatage du dernier scan des boîtes locales.
    public DateTimeOffset? LastMailboxScanAt { get; private set; }

    // Horodatage du dernier scan des archives et fichiers .pst.
    public DateTimeOffset? LastArchiveScanAt { get; private set; }

    // Progression courante d'un transfert par lot d'archives (null si aucun lot actif).
    public ArchiveBatchProgress? CurrentBatchProgress { get; private set; }

    /// <summary>
    /// Événement émis chaque fois que l'état applicatif (emails, magasins, écoute, destinataires) change.
    /// </summary>
    public event EventHandler? StateChanged;

    /// <summary>
    /// Événement émis lorsqu'une notification utilisateur doit être affichée dans l'interface ou le System Tray.
    /// </summary>
    public event EventHandler<string>? NoticeRaised;

    /// <summary>
    /// Événement émis lorsqu'un scan d'archives ou montage .pst découvre des emails à proposer à la redirection.
    /// </summary>
    public event EventHandler<IReadOnlyList<string>>? ArchiveRedirectPromptRequested;

    /// <summary>
    /// Événement émis à chaque mise à jour de progression d'un lot de transfert d'archives.
    /// </summary>
    public event EventHandler<ArchiveBatchProgress?>? BatchProgressChanged;

    /// <summary>
    /// Initialise le coordinateur principal avec ses dépendances injectées.
    /// </summary>
    public RelaisOutlookCoordinator(
        IOutlookGateway outlookGateway,
        IConfigurationStore configurationStore,
        RecipientManagementService recipientService,
        ISmtpRelayService? smtpRelayService = null,
        ISecretProtector? secretProtector = null,
        IOAuthBrowserRelayService? oauthRelayService = null)
    {
        // Valide la dépendance passerelle Outlook.
        _outlookGateway = outlookGateway ?? throw new ArgumentNullException(nameof(outlookGateway));
        // Valide la dépendance de persistance JSON.
        _configurationStore = configurationStore ?? throw new ArgumentNullException(nameof(configurationStore));
        // Valide la dépendance de gestion des destinataires.
        _recipientService = recipientService ?? throw new ArgumentNullException(nameof(recipientService));
        // Conserve les dépendances optionnelles pour le relais SMTP externe, le relais OAuth et le chiffrement DPAPI.
        _smtpRelayService = smtpRelayService;
        _secretProtector = secretProtector;
        _oauthRelayService = oauthRelayService;

        // S'abonne aux réceptions d'emails temps réel remontées par la passerelle Outlook.
        _outlookGateway.IncomingMailDetected += OnGatewayIncomingMailDetected;

        // Persiste automatiquement tout jeton OAuth renouvelé silencieusement lors d'un envoi.
        if (_oauthRelayService is not null)
        {
            _oauthRelayService.TokensRefreshed += OnOAuthTokensRefreshed;
        }
    }

    /// <summary>
    /// Retourne la liste des boîtes mail actives détectées dans Outlook (hors archives en ligne et .pst).
    /// </summary>
    public IReadOnlyList<OutlookStore> GetActiveSourceMailboxes()
    {
        lock (_stateLock)
        {
            return Stores.Where(static s => s.StoreKind == StoreKind.Primary).ToList();
        }
    }

    /// <summary>
    /// Active ou désactive le transfert automatique pour une boîte mail source détectée, persiste et recharge l'écoute si active.
    /// </summary>
    public async Task<OperationResult> SetSourceMailboxMonitoredAsync(
        string storeId,
        bool isMonitored,
        CancellationToken cancellationToken = default)
    {
        if (string.IsNullOrWhiteSpace(storeId))
        {
            return OperationResult.Failure("Identifiant de boîte mail source invalide.");
        }

        int monitoredCount;
        lock (_stateLock)
        {
            List<string> allPrimaryIds = Stores
                .Where(static s => s.StoreKind == StoreKind.Primary)
                .Select(static s => s.Id)
                .ToList();

            // Passe en mode sélection explicite en initialisant d'abord avec toutes les boîtes actives détectées.
            if (!Configuration.Rules.FilterSourceMailboxes)
            {
                Configuration.Rules.FilterSourceMailboxes = true;
                Configuration.Rules.SelectedSourceStoreIds = new List<string>(allPrimaryIds);
            }

            if (isMonitored)
            {
                if (!Configuration.Rules.SelectedSourceStoreIds.Any(id => string.Equals(id, storeId, StringComparison.Ordinal)))
                {
                    Configuration.Rules.SelectedSourceStoreIds.Add(storeId);
                }
            }
            else
            {
                Configuration.Rules.SelectedSourceStoreIds.RemoveAll(id => string.Equals(id, storeId, StringComparison.Ordinal));
            }

            monitoredCount = allPrimaryIds.Count(id => Configuration.Rules.IsStoreMonitored(id));
        }

        await _configurationStore.SaveAsync(Configuration, cancellationToken).ConfigureAwait(false);
        RaiseStateChanged();

        if (IsListening)
        {
            if (monitoredCount == 0)
            {
                await StopListenerAsync(cancellationToken).ConfigureAwait(false);
                RaiseNotice("Écoute arrêtée : aucune boîte mail source n'est sélectionnée.");
            }
            else
            {
                await StartListenerAsync(cancellationToken).ConfigureAwait(false);
            }
        }

        return OperationResult.Success($"Sélection des boîtes sources mise à jour ({monitoredCount} boîte(s) active(s)).");
    }

    /// <summary>
    /// Réactive le transfert automatique sur toutes les boîtes mail actives détectées.
    /// </summary>
    public async Task<OperationResult> MonitorAllSourceMailboxesAsync(CancellationToken cancellationToken = default)
    {
        lock (_stateLock)
        {
            Configuration.Rules.FilterSourceMailboxes = false;
            Configuration.Rules.SelectedSourceStoreIds.Clear();
        }

        await _configurationStore.SaveAsync(Configuration, cancellationToken).ConfigureAwait(false);
        RaiseStateChanged();

        if (IsListening)
        {
            await StartListenerAsync(cancellationToken).ConfigureAwait(false);
        }

        string msg = "Transfert automatique activé sur toutes les boîtes mail détectées.";
        RaiseNotice(msg);
        return OperationResult.Success(msg);
    }

    /// <summary>
    /// Valide, chiffre le mot de passe SMTP éventuel via DPAPI, sauvegarde le compte expéditeur choisi et recharge l'écoute si active.
    /// </summary>
    public async Task<OperationResult> SaveSenderRelayConfigAsync(
        SenderRelayConfig updatedConfig,
        string? newPlainTextSmtpPassword = null,
        CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(updatedConfig);

        SenderRelayConfig candidate = updatedConfig.Clone();
        if (!string.IsNullOrEmpty(newPlainTextSmtpPassword))
        {
            candidate.SmtpPasswordProtected = _secretProtector is not null
                ? _secretProtector.Protect(newPlainTextSmtpPassword)
                : newPlainTextSmtpPassword;
        }
        else if (string.IsNullOrEmpty(candidate.SmtpPasswordProtected))
        {
            // Préserve le mot de passe déjà chiffré si l'utilisateur modifie uniquement hôte, port ou adresse.
            candidate.SmtpPasswordProtected = Configuration.SenderRelay.SmtpPasswordProtected;
        }

        // Préserve les jetons OAuth déjà connectés si l'utilisateur bascule entre modes sans se déconnecter.
        if (string.IsNullOrEmpty(candidate.OAuthAccessTokenProtected))
        {
            candidate.OAuthAccessTokenProtected = Configuration.SenderRelay.OAuthAccessTokenProtected;
        }
        if (string.IsNullOrEmpty(candidate.OAuthRefreshTokenProtected))
        {
            candidate.OAuthRefreshTokenProtected = Configuration.SenderRelay.OAuthRefreshTokenProtected;
        }
        if (string.IsNullOrEmpty(candidate.OAuthClientSecretProtected))
        {
            candidate.OAuthClientSecretProtected = Configuration.SenderRelay.OAuthClientSecretProtected;
        }
        if (string.IsNullOrWhiteSpace(candidate.OAuthConnectedEmail))
        {
            candidate.OAuthConnectedEmail = Configuration.SenderRelay.OAuthConnectedEmail;
            candidate.OAuthConnectedName = Configuration.SenderRelay.OAuthConnectedName;
            candidate.OAuthTokenExpiresAt = Configuration.SenderRelay.OAuthTokenExpiresAt;
        }

        if (!candidate.IsValidForSending(out string? validationError))
        {
            OperationResult invalid = OperationResult.Failure(validationError ?? "Configuration du compte expéditeur invalide.");
            RaiseNotice(invalid.Message);
            return invalid;
        }

        lock (_stateLock)
        {
            Configuration.SenderRelay = candidate;
        }

        await _configurationStore.SaveAsync(Configuration, cancellationToken).ConfigureAwait(false);
        RaiseStateChanged();

        if (IsListening)
        {
            await StartListenerAsync(cancellationToken).ConfigureAwait(false);
        }

        string summary = candidate.Mode switch
        {
            SenderRelayMode.SpecificOutlookAccount => $"Compte expéditeur enregistré : {candidate.OutlookAccountEmail} (via Outlook).",
            SenderRelayMode.OAuthBrowserAccount => $"Compte expéditeur navigateur actif : {candidate.OAuthConnectedEmail} ({(candidate.OAuthProvider == OAuthMailProvider.Microsoft ? "Microsoft Graph" : "Gmail API")}).",
            SenderRelayMode.ExternalSmtpAccount => $"Compte expéditeur SMTP enregistré : {candidate.SmtpFromEmail} ({candidate.SmtpHost}:{candidate.SmtpPort}).",
            _ => "Compte expéditeur défini sur Automatique (boîte d'origine)."
        };
        RaiseNotice(summary);
        return OperationResult.Success(summary);
    }

    /// <summary>
    /// Charge les identifiants OAuth facultatifs pré-déployés (oauth-defaults.json) s'ils existent sur le poste.
    /// </summary>
    public OAuthDefaultClientConfig GetOAuthBundledDefaults()
    {
        return _oauthRelayService?.LoadBundledDefaults() ?? new OAuthDefaultClientConfig();
    }

    /// <summary>
    /// Lance la connexion OAuth 2.0 PKCE dans le navigateur (compatible 2FA/MFA), persiste les jetons chiffrés DPAPI
    /// et active automatiquement ce compte comme expéditeur responsable des transferts.
    /// </summary>
    public async Task<OAuthSignInResult> ConnectOAuthBrowserSenderAsync(
        OAuthMailProvider provider,
        string clientId,
        string? newPlainTextClientSecret,
        string? tenantId,
        string? loginHintEmail = null,
        CancellationToken cancellationToken = default)
    {
        if (_oauthRelayService is null)
        {
            OAuthSignInResult unavailable = OAuthSignInResult.Failure(provider, "Le service de connexion navigateur OAuth n'est pas disponible.");
            RaiseNotice(unavailable.Message);
            return unavailable;
        }

        // Réutilise le Client Secret déjà chiffré si l'utilisateur reconduit une connexion sans le ressaisir.
        string? effectiveSecret = newPlainTextClientSecret;
        if (string.IsNullOrWhiteSpace(effectiveSecret)
            && Configuration.SenderRelay.OAuthProvider == provider
            && !string.IsNullOrWhiteSpace(Configuration.SenderRelay.OAuthClientSecretProtected))
        {
            effectiveSecret = _secretProtector is not null
                ? _secretProtector.Unprotect(Configuration.SenderRelay.OAuthClientSecretProtected)
                : Configuration.SenderRelay.OAuthClientSecretProtected;
        }

        // Si toujours vide, applique un éventuel secret pré-déployé pour Google depuis oauth-defaults.json.
        OAuthDefaultClientConfig defaults = _oauthRelayService.LoadBundledDefaults();
        string effectiveClientId = string.IsNullOrWhiteSpace(clientId)
            ? (provider == OAuthMailProvider.Microsoft ? defaults.MicrosoftClientId : defaults.GoogleClientId)
            : clientId.Trim();
        string effectiveTenant = string.IsNullOrWhiteSpace(tenantId)
            ? (string.IsNullOrWhiteSpace(defaults.MicrosoftTenantId) ? "common" : defaults.MicrosoftTenantId)
            : tenantId.Trim();
        if (string.IsNullOrWhiteSpace(effectiveSecret) && provider == OAuthMailProvider.Google)
        {
            effectiveSecret = defaults.GoogleClientSecret;
        }

        OAuthSignInResult signIn = await _oauthRelayService.SignInInBrowserAsync(
            provider,
            effectiveClientId,
            effectiveSecret,
            effectiveTenant,
            loginHintEmail,
            cancellationToken).ConfigureAwait(false);

        if (!signIn.Ok)
        {
            RaiseNotice(signIn.Message);
            return signIn;
        }

        lock (_stateLock)
        {
            SenderRelayConfig updated = Configuration.SenderRelay.Clone();
            updated.Mode = SenderRelayMode.OAuthBrowserAccount;
            updated.OAuthProvider = signIn.Provider;
            updated.OAuthClientId = signIn.ClientId;
            updated.OAuthClientSecretProtected = signIn.ClientSecretProtected;
            updated.OAuthTenantId = string.IsNullOrWhiteSpace(signIn.TenantId) ? "common" : signIn.TenantId;
            updated.OAuthConnectedEmail = signIn.ConnectedEmail;
            updated.OAuthConnectedName = signIn.ConnectedName;
            updated.OAuthAccessTokenProtected = signIn.AccessTokenProtected;
            updated.OAuthRefreshTokenProtected = signIn.RefreshTokenProtected;
            updated.OAuthTokenExpiresAt = signIn.ExpiresAt;
            Configuration.SenderRelay = updated;
        }

        await _configurationStore.SaveAsync(Configuration, cancellationToken).ConfigureAwait(false);
        RaiseStateChanged();

        if (IsListening)
        {
            await StartListenerAsync(cancellationToken).ConfigureAwait(false);
        }

        RaiseNotice(signIn.Message);
        return signIn;
    }

    /// <summary>
    /// Déconnecte le compte OAuth navigateur, efface les jetons chiffrés locaux et rebascule sur le mode Automatique.
    /// </summary>
    public async Task<OperationResult> DisconnectOAuthSenderAsync(CancellationToken cancellationToken = default)
    {
        string previousEmail;
        lock (_stateLock)
        {
            previousEmail = Configuration.SenderRelay.OAuthConnectedEmail;
            Configuration.SenderRelay.OAuthConnectedEmail = string.Empty;
            Configuration.SenderRelay.OAuthConnectedName = string.Empty;
            Configuration.SenderRelay.OAuthAccessTokenProtected = string.Empty;
            Configuration.SenderRelay.OAuthRefreshTokenProtected = string.Empty;
            Configuration.SenderRelay.OAuthTokenExpiresAt = null;
            if (Configuration.SenderRelay.Mode == SenderRelayMode.OAuthBrowserAccount)
            {
                Configuration.SenderRelay.Mode = SenderRelayMode.AutoOriginAccount;
            }
        }

        await _configurationStore.SaveAsync(Configuration, cancellationToken).ConfigureAwait(false);
        RaiseStateChanged();

        if (IsListening)
        {
            await StartListenerAsync(cancellationToken).ConfigureAwait(false);
        }

        string msg = string.IsNullOrWhiteSpace(previousEmail)
            ? "Session OAuth déconnectée."
            : $"Compte OAuth {previousEmail} déconnecté. Retour sur l'expéditeur automatique.";
        RaiseNotice(msg);
        return OperationResult.Success(msg);
    }

    /// <summary>
    /// Envoie un email de diagnostic depuis le compte OAuth actuellement connecté afin de confirmer son fonctionnement.
    /// </summary>
    public async Task<OperationResult> TestOAuthSenderAsync(CancellationToken cancellationToken = default)
    {
        if (_oauthRelayService is null)
        {
            return OperationResult.Failure("Le service OAuth navigateur n'est pas disponible.");
        }

        SenderRelayConfig snapshot;
        lock (_stateLock)
        {
            snapshot = Configuration.SenderRelay.Clone();
        }

        if (!snapshot.IsOAuthConnected)
        {
            OperationResult notConnected = OperationResult.Failure("Connectez d'abord votre compte dans le navigateur avant de lancer un test.");
            RaiseNotice(notConnected.Message);
            return notConnected;
        }

        snapshot.Mode = SenderRelayMode.OAuthBrowserAccount;
        string testTarget = GetActiveRecipientEmails().FirstOrDefault() ?? snapshot.OAuthConnectedEmail;
        OperationResult result = await _oauthRelayService
            .TestConnectionAsync(snapshot, testTarget, cancellationToken)
            .ConfigureAwait(false);

        RaiseNotice(result.Message);
        return result;
    }

    private void OnOAuthTokensRefreshed(object? sender, SenderRelayConfig refreshed)
    {
        bool changed = false;
        lock (_stateLock)
        {
            if (string.Equals(Configuration.SenderRelay.OAuthConnectedEmail, refreshed.OAuthConnectedEmail, StringComparison.OrdinalIgnoreCase))
            {
                Configuration.SenderRelay.OAuthAccessTokenProtected = refreshed.OAuthAccessTokenProtected;
                Configuration.SenderRelay.OAuthRefreshTokenProtected = refreshed.OAuthRefreshTokenProtected;
                Configuration.SenderRelay.OAuthTokenExpiresAt = refreshed.OAuthTokenExpiresAt;
                changed = true;
            }
        }

        if (changed)
        {
            _ = PersistConfigSilentlyAsync();
        }
    }

    private async Task PersistConfigSilentlyAsync()
    {
        try
        {
            await _configurationStore.SaveAsync(Configuration).ConfigureAwait(false);
        }
        catch
        {
            // Ignore une erreur ponctuelle de sauvegarde après rafraîchissement silencieux de jeton.
        }
    }

    /// <summary>
    /// Teste l'envoi réel d'un message via la configuration SMTP externe saisie.
    /// </summary>
    public async Task<OperationResult> TestExternalSmtpAsync(
        SenderRelayConfig candidateConfig,
        string? newPlainTextSmtpPassword = null,
        CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(candidateConfig);

        if (_smtpRelayService is null)
        {
            return OperationResult.Failure("Le service de relais SMTP n'est pas disponible.");
        }

        SenderRelayConfig effective = candidateConfig.Clone();
        if (!string.IsNullOrEmpty(newPlainTextSmtpPassword))
        {
            effective.SmtpPasswordProtected = _secretProtector is not null
                ? _secretProtector.Protect(newPlainTextSmtpPassword)
                : newPlainTextSmtpPassword;
        }
        else if (string.IsNullOrEmpty(effective.SmtpPasswordProtected))
        {
            effective.SmtpPasswordProtected = Configuration.SenderRelay.SmtpPasswordProtected;
        }

        string testTarget = GetActiveRecipientEmails().FirstOrDefault() ?? effective.SmtpFromEmail;
        OperationResult result = await _smtpRelayService
            .TestConnectionAsync(effective, testTarget, cancellationToken)
            .ConfigureAwait(false);

        RaiseNotice(result.Message);
        return result;
    }

    /// <summary>
    /// Retourne la liste des adresses email des destinataires actuellement activés.
    /// </summary>
    public IReadOnlyList<string> GetActiveRecipientEmails()
    {
        // Protège la lecture de la configuration contre tout accès concurrent.
        lock (_stateLock)
        {
            // Filtre les destinataires activés et projette leur adresse email.
            return Configuration.Recipients
                .Where(static recipient => recipient.Enabled)
                .Select(static recipient => recipient.Email)
                .ToList();
        }
    }

    /// <summary>
    /// Initialise le coordinateur au démarrage : charge la configuration, détecte Outlook et charge les données initiales.
    /// </summary>
    public async Task InitializeAsync(CancellationToken cancellationToken = default)
    {
        // Charge la configuration utilisateur sauvegardée localement (ou crée les valeurs par défaut).
        Configuration = await _configurationStore.LoadAsync(cancellationToken).ConfigureAwait(false);

        // Détecte automatiquement l'environnement Outlook (COM natif Windows).
        EnvironmentInfo = await _outlookGateway.DetectEnvironmentAsync(cancellationToken: cancellationToken).ConfigureAwait(false);

        // Si Outlook est connecté, effectue un scan initial afin d'alimenter les vues dès l'ouverture.
        if (EnvironmentInfo.Mode != ConnectionMode.Disconnected)
        {
            try
            {
                // Scanne les boîtes locales Outlook via MAPI.
                ScanResult initialScan = await _outlookGateway.ScanMailboxesAsync(cancellationToken).ConfigureAwait(false);

                // Fusionne les résultats du scan avec l'historique des transferts persistés.
                MergeScanResults(initialScan, replaceStoresAndFolders: true);

                // Enregistre l'horodatage initial de scan pour les deux vues.
                DateTimeOffset now = DateTimeOffset.UtcNow;
                LastMailboxScanAt = now;
                LastArchiveScanAt = now;

                // Démarre automatiquement l'écoute NewMailEx si la règle utilisateur l'exige et qu'au moins un destinataire est actif.
                if (Configuration.Rules.AutoStartListenerOnLaunch && GetActiveRecipientEmails().Count > 0)
                {
                    // Tente de démarrer l'écoute sans bloquer l'ouverture de l'application en cas d'erreur.
                    await StartListenerAsync(cancellationToken).ConfigureAwait(false);
                }
            }
            catch (Exception ex)
            {
                // Charge au minimum l'historique persisté et informe l'utilisateur de l'erreur de scan initial.
                MergeScanResults(new ScanResult(), replaceStoresAndFolders: true);
                RaiseNotice($"Erreur lors du scan initial d'Outlook : {ex.Message}");
            }
        }
        else
        {
            // Charge l'historique persisté même lorsqu'Outlook Classic n'est pas encore démarré.
            MergeScanResults(new ScanResult(), replaceStoresAndFolders: true);
            RaiseNotice("Microsoft Outlook Classic (COM/MAPI) n'a pas été détecté. Ouvrez Outlook Classic puis cliquez sur Reconnecter COM natif.");
        }

        // Notifie la couche présentation que les données initiales sont prêtes.
        RaiseStateChanged();
    }

    /// <summary>
    /// Teste ou réinitialise la connexion à Outlook local ou à une URL d'agent HTTP personnalisée.
    /// </summary>
    public async Task<SystemEnvironmentInfo> TestConnectionAsync(string? agentUrl, CancellationToken cancellationToken = default)
    {
        // Interroge la passerelle pour détecter l'environnement avec l'URL éventuellement saisie.
        EnvironmentInfo = await _outlookGateway.DetectEnvironmentAsync(agentUrl, cancellationToken).ConfigureAwait(false);

        // Notifie l'interface du nouvel état de liaison.
        RaiseStateChanged();

        // Retourne les informations d'environnement détectées.
        return EnvironmentInfo;
    }

    /// <summary>
    /// Démarre l'écoute temps réel des nouveaux emails entrants (NewMailEx).
    /// </summary>
    public async Task<OperationResult> StartListenerAsync(CancellationToken cancellationToken = default)
    {
        // Récupère les adresses actives configurées.
        IReadOnlyList<string> activeRecipients = GetActiveRecipientEmails();

        // Empêche le démarrage de l'écoute s'il n'y a aucune adresse de redirection active.
        if (activeRecipients.Count == 0)
        {
            // Informe l'utilisateur de la condition préalable manquante.
            OperationResult missingResult = OperationResult.Failure("Ajoutez et activez au moins une adresse de redirection.");
            RaiseNotice(missingResult.Message);
            return missingResult;
        }

        // Valide la configuration du compte expéditeur responsable des envois.
        if (!Configuration.SenderRelay.IsValidForSending(out string? senderError))
        {
            OperationResult invalidSender = OperationResult.Failure(senderError ?? "Configurez un compte expéditeur valide dans Redirections & Règles.");
            RaiseNotice(invalidSender.Message);
            return invalidSender;
        }

        // Si l'utilisateur filtre explicitement les boîtes sources, vérifie qu'au moins une boîte détectée est cochée.
        IReadOnlyList<OutlookStore> primaryStores = GetActiveSourceMailboxes();
        if (Configuration.Rules.FilterSourceMailboxes
            && primaryStores.Count > 0
            && !primaryStores.Any(s => Configuration.Rules.IsStoreMonitored(s.Id)))
        {
            OperationResult noSource = OperationResult.Failure("Sélectionnez au moins une boîte mail source à surveiller.");
            RaiseNotice(noSource.Message);
            return noSource;
        }

        // Si Outlook était déconnecté, retente une détection automatique avant de démarrer l'écoute.
        if (!await EnsureConnectedAsync(cancellationToken).ConfigureAwait(false))
        {
            OperationResult disconnected = OperationResult.Failure("Microsoft Outlook Classic (COM/MAPI) n'est pas connecté. Ouvrez Outlook Classic puis réessayez.");
            RaiseNotice(disconnected.Message);
            return disconnected;
        }

        // Demande à la passerelle Outlook d'activer l'écoute temps réel avec les règles et le compte expéditeur actifs.
        OperationResult result = await _outlookGateway
            .StartListenerAsync(activeRecipients, Configuration.Rules.Clone(), Configuration.SenderRelay.Clone(), cancellationToken)
            .ConfigureAwait(false);

        // Met à jour l'état d'écoute en cas de succès.
        if (result.Ok)
        {
            // Marque l'écoute comme active.
            IsListening = true;
            // Émet une notification positive.
            RaiseNotice(result.Message);
            // Rafraîchit l'interface.
            RaiseStateChanged();
        }
        else
        {
            // Informe l'utilisateur de la raison de l'échec.
            RaiseNotice(result.Message);
        }

        // Retourne le résultat de l'opération.
        return result;
    }

    /// <summary>
    /// Arrête proprement l'écoute temps réel Outlook.
    /// </summary>
    public async Task<OperationResult> StopListenerAsync(CancellationToken cancellationToken = default)
    {
        // Demande à la passerelle Outlook de couper l'écoute et libérer les abonnements COM.
        OperationResult result = await _outlookGateway.StopListenerAsync(cancellationToken).ConfigureAwait(false);

        // Marque l'écoute comme inactive.
        IsListening = false;

        // Diffuse le message de confirmation.
        RaiseNotice(result.Ok ? result.Message : "Erreur lors de l'arrêt de l'écoute.");

        // Rafraîchit l'interface.
        RaiseStateChanged();

        // Retourne le résultat.
        return result;
    }

    /// <summary>
    /// Scanne toutes les boîtes Outlook locales et met à jour les magasins, dossiers et messages.
    /// </summary>
    public async Task<OperationResult> ScanMailboxesAsync(CancellationToken cancellationToken = default)
    {
        // Vérifie ou retente la connexion Outlook avant le scan MAPI.
        if (!await EnsureConnectedAsync(cancellationToken).ConfigureAwait(false))
        {
            OperationResult disconnected = OperationResult.Failure("Microsoft Outlook Classic (COM/MAPI) n'est pas connecté. Ouvrez Outlook Classic puis réessayez.");
            RaiseNotice(disconnected.Message);
            return disconnected;
        }

        ScanResult result;
        try
        {
            // Exécute le scan complet via la passerelle.
            result = await _outlookGateway.ScanMailboxesAsync(cancellationToken).ConfigureAwait(false);
        }
        catch (Exception ex)
        {
            OperationResult failed = OperationResult.Failure($"Impossible de scanner Outlook : {ex.Message}");
            RaiseNotice(failed.Message);
            return failed;
        }

        // Remplace la liste des magasins et dossiers tout en préservant l'état des emails déjà transférés.
        MergeScanResults(result, replaceStoresAndFolders: true);

        // Met à jour l'horodatage du dernier scan des boîtes.
        LastMailboxScanAt = DateTimeOffset.UtcNow;

        // Prépare un message de synthèse clair.
        string summary = $"Scan terminé : {result.Stores.Count} magasin(s) et {result.Folders.Count} dossier(s).";

        // Notifie l'interface et la barre d'état.
        RaiseNotice(summary);
        RaiseStateChanged();

        // Retourne le résultat positif.
        return OperationResult.Success(summary);
    }

    /// <summary>
    /// Scanne les archives en ligne et les fichiers .pst, puis propose automatiquement la redirection si configuré.
    /// </summary>
    public async Task<OperationResult> ScanArchivesAsync(CancellationToken cancellationToken = default)
    {
        // Vérifie ou retente la connexion Outlook avant le scan MAPI des archives.
        if (!await EnsureConnectedAsync(cancellationToken).ConfigureAwait(false))
        {
            OperationResult disconnected = OperationResult.Failure("Microsoft Outlook Classic (COM/MAPI) n'est pas connecté. Ouvrez Outlook Classic puis réessayez.");
            RaiseNotice(disconnected.Message);
            return disconnected;
        }

        ScanResult result;
        try
        {
            // Exécute le scan filtré sur les archives et .pst.
            result = await _outlookGateway.ScanArchivesAsync(cancellationToken).ConfigureAwait(false);
        }
        catch (Exception ex)
        {
            OperationResult failed = OperationResult.Failure($"Impossible de scanner les archives Outlook : {ex.Message}");
            RaiseNotice(failed.Message);
            return failed;
        }

        // Fusionne les résultats dans l'état global et collecte les archives encore en attente.
        List<string> discoveredPendingIds = MergeScanResults(result, replaceStoresAndFolders: false);

        // Met à jour l'horodatage du dernier scan d'archives.
        LastArchiveScanAt = DateTimeOffset.UtcNow;

        // Rafraîchit les vues.
        RaiseStateChanged();

        // Si des archives non transférées sont trouvées et que l'invitation automatique est active, demande l'ouverture de la modale.
        if (discoveredPendingIds.Count > 0 && Configuration.Rules.AutoPromptArchivesOnScan)
        {
            // Déclenche l'événement d'ouverture de la modale de redirection.
            ArchiveRedirectPromptRequested?.Invoke(this, discoveredPendingIds);
        }
        else
        {
            // Sinon, affiche simplement un résumé dans la barre de notification.
            RaiseNotice($"Scan des archives terminé ({result.Emails.Count} message(s) analysé(s)).");
        }

        // Retourne le succès de l'analyse.
        return OperationResult.Success($"Scan des archives terminé ({result.Emails.Count} message(s)).");
    }

    /// <summary>
    /// Monte un fichier d'archive local .pst dans Outlook via MAPI (AddStore), le scanne et met à jour la configuration.
    /// </summary>
    public async Task<MountPstResult> MountPstFileAsync(MountPstRequest request, CancellationToken cancellationToken = default)
    {
        // Vérifie la validité de la requête.
        ArgumentNullException.ThrowIfNull(request);

        // Vérifie ou retente la connexion Outlook avant le montage MAPI.
        if (!await EnsureConnectedAsync(cancellationToken).ConfigureAwait(false))
        {
            MountPstResult disconnected = new()
            {
                Ok = false,
                Error = "Microsoft Outlook Classic (COM/MAPI) n'est pas connecté. Ouvrez Outlook Classic pour monter un fichier .pst."
            };
            RaiseNotice(disconnected.Error);
            return disconnected;
        }

        // Exécute le montage et le scan initial du fichier .pst via la passerelle.
        MountPstResult mountResult = await _outlookGateway.MountPstFileAsync(request, cancellationToken).ConfigureAwait(false);

        // En cas d'échec, informe l'utilisateur et retourne immédiatement.
        if (!mountResult.Ok || mountResult.Store is null)
        {
            // Affiche la cause de l'échec dans la barre de notification.
            RaiseNotice(mountResult.Error ?? "Impossible de monter ce fichier .pst.");
            return mountResult;
        }

        // Force les marqueurs Archive et PST sur tous les emails issus de ce fichier .pst.
        foreach (OutlookEmail email in mountResult.Emails)
        {
            // Marque le message comme archive.
            email.IsArchive = true;
            // Marque le message comme provenant d'un .pst.
            email.IsPst = true;
        }

        // Construit un ScanResult temporaire pour fusionner proprement le nouveau magasin .pst.
        ScanResult partialScan = new()
        {
            // Ajoute le magasin .pst fraîchement monté.
            Stores = new List<OutlookStore> { mountResult.Store },
            // Ajoute les dossiers découverts dans le .pst.
            Folders = mountResult.Folders,
            // Ajoute les emails découverts dans le .pst.
            Emails = mountResult.Emails
        };

        // Fusionne le contenu du .pst dans l'état global.
        MergeScanResults(partialScan, replaceStoresAndFolders: false);

        // Identifie les emails du .pst encore en attente de transfert.
        List<string> pendingInPst = mountResult.Emails
            .Where(static email => email.Status == EmailTransferStatus.Pending)
            .Select(static email => email.EntryId)
            .ToList();

        // Met à jour ou insère l'entrée correspondante dans Configuration.PstFiles.
        lock (_stateLock)
        {
            // Recherche si ce chemin .pst figurait déjà dans la liste persistée.
            PstArchiveFile? existing = Configuration.PstFiles.FirstOrDefault(
                item => string.Equals(item.FilePath, request.FilePath, StringComparison.OrdinalIgnoreCase));

            // Crée la fiche mise à jour du fichier .pst.
            PstArchiveFile updated = new()
            {
                // Conserve l'ID existant ou en génère un nouveau.
                Id = existing?.Id ?? $"pst-{Guid.NewGuid():N}",
                // Enregistre le nom court du fichier.
                FileName = request.FileName,
                // Enregistre le chemin complet Windows.
                FilePath = request.FilePath,
                // Enregistre la taille détectée par MAPI ou fournie.
                SizeMB = mountResult.Store.SizeMB > 0 ? mountResult.Store.SizeMB : request.SizeMB,
                // Marque le fichier comme monté.
                Mounted = true,
                // Associe le StoreID MAPI retourné par Outlook.
                StoreId = mountResult.Store.Id,
                // Enregistre le nombre d'éléments total.
                ItemCount = mountResult.Store.TotalItems > 0 ? mountResult.Store.TotalItems : mountResult.Emails.Count,
                // Enregistre le nombre d'emails en attente.
                PendingCount = pendingInPst.Count,
                // Conserve la date d'ajout initiale ou utilise la date courante.
                AddedAt = existing?.AddedAt ?? DateTimeOffset.UtcNow,
                // Enregistre la préférence de démontage automatique après transfert.
                UnmountAfterForward = request.UnmountAfterForward
            };

            // Remplace la fiche existante ou l'insère en tête de liste.
            if (existing is not null)
            {
                // Calcule l'indice de remplacement.
                int index = Configuration.PstFiles.IndexOf(existing);
                // Remplace la fiche au même emplacement.
                Configuration.PstFiles[index] = updated;
            }
            else
            {
                // Insère le nouveau fichier .pst en tête de liste.
                Configuration.PstFiles.Insert(0, updated);
            }
        }

        // Sauvegarde la liste actualisée des fichiers .pst sur disque.
        await _configurationStore.SaveAsync(Configuration, cancellationToken).ConfigureAwait(false);

        // Notifie l'utilisateur du montage réussi.
        RaiseNotice($"Archive .pst montée : {request.FileName} ({pendingInPst.Count} email(s) à rediriger).");
        RaiseStateChanged();

        // Propose automatiquement la redirection si des emails en attente ont été détectés.
        if (pendingInPst.Count > 0 && Configuration.Rules.AutoPromptArchivesOnScan)
        {
            // Déclenche l'ouverture de la modale de confirmation.
            ArchiveRedirectPromptRequested?.Invoke(this, pendingInPst);
        }

        // Retourne le résultat complet du montage.
        return mountResult;
    }

    /// <summary>
    /// Démonte proprement un fichier .pst d'Outlook via MAPI (RemoveStore) tout en conservant l'historique des emails déjà transférés.
    /// </summary>
    public async Task<OperationResult> UnmountPstFileAsync(string pstId, CancellationToken cancellationToken = default)
    {
        // Recherche la fiche du fichier .pst ciblé.
        PstArchiveFile? target;
        lock (_stateLock)
        {
            // Localise le .pst par son identifiant interne.
            target = Configuration.PstFiles.FirstOrDefault(p => string.Equals(p.Id, pstId, StringComparison.Ordinal));
        }

        // Retourne une erreur propre si le fichier .pst n'est plus présent.
        if (target is null)
        {
            // Aucun fichier correspondant trouvé.
            return OperationResult.Failure("Fichier .pst introuvable dans la liste active.");
        }

        // Si un magasin MAPI est associé, demande son démontage à la passerelle Outlook.
        if (!string.IsNullOrWhiteSpace(target.StoreId))
        {
            // Appelle RemoveStore sur Outlook.
            await _outlookGateway.UnmountPstFileAsync(target.StoreId, cancellationToken).ConfigureAwait(false);

            // Nettoie les magasins, dossiers et messages non transférés appartenant à ce .pst.
            lock (_stateLock)
            {
                // Retire le magasin démonté.
                Stores.RemoveAll(store => string.Equals(store.Id, target.StoreId, StringComparison.Ordinal));
                // Retire les dossiers associés à ce magasin.
                Folders.RemoveAll(folder => string.Equals(folder.StoreId, target.StoreId, StringComparison.Ordinal));
                // Conserve les emails déjà transférés pour l'historique mais retire ceux encore en attente.
                Emails.RemoveAll(email => string.Equals(email.StoreId, target.StoreId, StringComparison.Ordinal)
                    && email.Status != EmailTransferStatus.Forwarded);
            }
        }

        // Retire la fiche .pst de la configuration persistée.
        lock (_stateLock)
        {
            // Supprime l'entrée de la liste suivie.
            Configuration.PstFiles.RemoveAll(p => string.Equals(p.Id, pstId, StringComparison.Ordinal));
        }

        // Sauvegarde la configuration mise à jour.
        await _configurationStore.SaveAsync(Configuration, cancellationToken).ConfigureAwait(false);

        // Prépare le message de confirmation.
        string message = $"Fichier .pst démonté d'Outlook : {target.FileName}";
        RaiseNotice(message);
        RaiseStateChanged();

        // Retourne le résultat positif.
        return OperationResult.Success(message);
    }

    /// <summary>
    /// Transfère un email unique vers tous les destinataires actifs configurés.
    /// </summary>
    public async Task<OperationResult> ForwardSingleEmailAsync(string entryId, CancellationToken cancellationToken = default)
    {
        // Récupère les adresses de redirection actives.
        IReadOnlyList<string> activeRecipients = GetActiveRecipientEmails();

        // Refuse le transfert s'il n'y a aucune adresse active.
        if (activeRecipients.Count == 0)
        {
            // Informe l'utilisateur.
            OperationResult noTarget = OperationResult.Failure("Activez au moins une adresse de redirection avant de transférer.");
            RaiseNotice(noTarget.Message);
            return noTarget;
        }

        // Vérifie ou retente la connexion Outlook avant le transfert unitaire.
        if (!await EnsureConnectedAsync(cancellationToken).ConfigureAwait(false))
        {
            OperationResult disconnected = OperationResult.Failure("Microsoft Outlook Classic (COM/MAPI) n'est pas connecté. Ouvrez Outlook Classic puis réessayez.");
            RaiseNotice(disconnected.Message);
            return disconnected;
        }

        // Déclenche le transfert réel via la passerelle Outlook (avec le compte expéditeur configuré).
        IReadOnlyList<ForwardEmailItemResult> results = await _outlookGateway
            .ForwardEmailsAsync(
                new[] { entryId },
                activeRecipients,
                Configuration.Rules.MarkAsRead,
                Configuration.Rules.SkipAlreadyForwarded,
                Configuration.SenderRelay.Clone(),
                cancellationToken)
            .ConfigureAwait(false);

        // Récupère le résultat du message unique.
        ForwardEmailItemResult? itemResult = results.FirstOrDefault();

        // En cas de succès, met à jour l'état du message, les compteurs et la persistance.
        if (itemResult is { Ok: true })
        {
            // Met à jour l'email et incrémente le compteur de chaque destinataire actif.
            MarkEmailAsForwardedInState(entryId, activeRecipients, Configuration.Rules.MarkAsRead, overrideOrigin: null);
            // Sauvegarde l'historique et les compteurs.
            await PersistTransferHistoryAsync(cancellationToken).ConfigureAwait(false);
            // Notifie l'utilisateur et rafraîchit les vues.
            RaiseNotice("Email transféré avec succès.");
            RaiseStateChanged();
            return OperationResult.Success("Email transféré avec succès.");
        }

        // En cas d'échec, enregistre le statut d'erreur, persiste dans l'historique et informe l'utilisateur.
        string errorDetail = itemResult?.Error ?? "Erreur lors du transfert de cet email.";
        MarkEmailAsErrorInState(entryId, errorDetail);
        await PersistTransferHistoryAsync(cancellationToken).ConfigureAwait(false);
        RaiseNotice(errorDetail);
        RaiseStateChanged();
        return OperationResult.Failure(errorDetail);
    }

    /// <summary>
    /// Exécute un lot de redirection d'emails d'archives ou de fichiers .pst avec suivi en direct, Pause/Reprise et Annulation.
    /// </summary>
    public async Task<OperationResult> ExecuteArchiveBatchAsync(
        BatchForwardOptions options,
        CancellationToken cancellationToken = default)
    {
        // Vérifie la validité des options du lot.
        ArgumentNullException.ThrowIfNull(options);

        // Récupère les destinataires actifs.
        IReadOnlyList<string> activeRecipients = GetActiveRecipientEmails();

        // Quitte immédiatement s'il n'y a aucun message ou aucun destinataire.
        if (options.EntryIds.Count == 0 || activeRecipients.Count == 0)
        {
            // Retourne un échec propre sans lancer de lot.
            return OperationResult.Failure("Aucun email à transférer ou aucun destinataire actif.");
        }

        // Réinitialise le contrôleur Pause / Annulation pour ce nouveau lot.
        _batchController.Reset();

        // Initialise l'objet de progression du lot.
        CurrentBatchProgress = new ArchiveBatchProgress
        {
            // Marque le lot comme actif.
            Active = true,
            // Démarre hors pause.
            Paused = false,
            // Enregistre le volume total à traiter.
            Total = options.EntryIds.Count,
            // Démarre tous les compteurs à zéro.
            Processed = 0,
            Succeeded = 0,
            Skipped = 0,
            Failed = 0,
            // Message initial de progression.
            CurrentSubject = "Initialisation du transfert des archives...",
            // Horodatage de début.
            StartedAt = DateTimeOffset.UtcNow
        };

        // Informe l'interface que le panneau de progression doit apparaître.
        BatchProgressChanged?.Invoke(this, CurrentBatchProgress);

        // Suit les magasins touchés afin de démonter automatiquement les .pst configurés avec UnmountAfterForward.
        HashSet<string> touchedStoreIds = new(StringComparer.Ordinal);

        // Parcourt séquentiellement chaque EntryID du lot.
        for (int index = 0; index < options.EntryIds.Count; index++)
        {
            // Attend de manière coopérative si l'utilisateur a mis le lot en pause.
            await _batchController.WaitWhilePausedAsync(cancellationToken).ConfigureAwait(false);

            // Interrompt proprement la boucle si l'annulation a été demandée.
            if (_batchController.IsCancelled || cancellationToken.IsCancellationRequested)
            {
                // Sort de la boucle de traitement.
                break;
            }

            // Récupère l'identifiant MAPI du message courant.
            string entryId = options.EntryIds[index];

            // Recherche la fiche complète du message dans l'état en mémoire.
            OutlookEmail? email;
            lock (_stateLock)
            {
                // Localise l'email courant par son EntryID.
                email = Emails.FirstOrDefault(e => string.Equals(e.EntryId, entryId, StringComparison.Ordinal));
            }

            // Mémorise le magasin parent si le message est connu.
            if (email is not null)
            {
                // Enregistre le StoreID pour la vérification de démontage automatique en fin de lot.
                touchedStoreIds.Add(email.StoreId);
            }

            // Met à jour l'objet courant affiché dans la barre de progression.
            CurrentBatchProgress.CurrentSubject = email?.Subject ?? entryId;
            BatchProgressChanged?.Invoke(this, CurrentBatchProgress);

            // Évalue l'éligibilité métier (classe 43, domaine exclu, doublon déjà transféré).
            ForwardingEligibilityDecision decision = email is not null
                ? ForwardingEligibilityEvaluator.Evaluate(email, Configuration.Rules, activeRecipients.Count, options.SkipAlreadyForwarded)
                : new ForwardingEligibilityDecision(true, null);

            // Si le message est inéligible, incrémente le compteur d'ignorés.
            if (!decision.ShouldForward)
            {
                // Incrémente les emails ignorés.
                CurrentBatchProgress.Skipped++;
            }
            else
            {
                // Tente le transfert réel du message courant via la passerelle Outlook.
                try
                {
                    // Exécute le transfert unitaire avec marquage lu, catégorie et compte expéditeur configuré.
                    IReadOnlyList<ForwardEmailItemResult> stepResults = await _outlookGateway
                        .ForwardEmailsAsync(
                            new[] { entryId },
                            activeRecipients,
                            options.MarkAsRead,
                            options.SkipAlreadyForwarded,
                            Configuration.SenderRelay.Clone(),
                            cancellationToken)
                        .ConfigureAwait(false);

                    // Vérifie le succès du transfert.
                    if (stepResults.FirstOrDefault() is { Ok: true })
                    {
                        // Incrémente le compteur de succès.
                        CurrentBatchProgress.Succeeded++;
                        // Détermine l'origine PST ou Archive en ligne.
                        EmailTransferOrigin origin = email?.IsPst == true ? EmailTransferOrigin.Pst : EmailTransferOrigin.Archive;
                        // Met à jour l'email et les compteurs destinataires.
                        MarkEmailAsForwardedInState(entryId, activeRecipients, options.MarkAsRead, origin);
                    }
                    else
                    {
                        // Incrémente le compteur d'erreurs.
                        CurrentBatchProgress.Failed++;
                        // Enregistre le message d'erreur sur l'email.
                        MarkEmailAsErrorInState(entryId, stepResults.FirstOrDefault()?.Error ?? "Échec du transfert.");
                    }
                }
                catch (Exception ex)
                {
                    // Capture toute erreur inattendue pour ne pas interrompre le reste du lot.
                    CurrentBatchProgress.Failed++;
                    // Enregistre la cause d'erreur sur le message.
                    MarkEmailAsErrorInState(entryId, ex.Message);
                }
            }

            // Met à jour le nombre de messages traités.
            CurrentBatchProgress.Processed = index + 1;
            // Notifie la vue pour actualiser la barre de progression et les tableaux.
            BatchProgressChanged?.Invoke(this, CurrentBatchProgress);
            RaiseStateChanged();
        }

        // Enregistre si le lot a été interrompu par annulation.
        bool wasCancelled = _batchController.IsCancelled;
        // Conserve le nombre total de succès pour le message final.
        int finalSucceeded = CurrentBatchProgress.Succeeded;

        // Ferme le suivi de progression du lot.
        CurrentBatchProgress = null;
        BatchProgressChanged?.Invoke(this, null);

        // Persiste l'historique et les compteurs mis à jour.
        await PersistTransferHistoryAsync(cancellationToken).ConfigureAwait(false);

        // Si le lot s'est terminé sans annulation, démonte automatiquement les fichiers .pst configurés ainsi.
        if (!wasCancelled)
        {
            // Récupère une copie des identifiants des .pst devant être démontés après transfert.
            List<string> pstIdsToAutoUnmount;
            lock (_stateLock)
            {
                // Sélectionne les .pst touchés portant l'option UnmountAfterForward.
                pstIdsToAutoUnmount = Configuration.PstFiles
                    .Where(p => p.UnmountAfterForward && !string.IsNullOrWhiteSpace(p.StoreId) && touchedStoreIds.Contains(p.StoreId))
                    .Select(static p => p.Id)
                    .ToList();
            }

            // Démonte chaque fichier .pst éligible proprement.
            foreach (string pstId in pstIdsToAutoUnmount)
            {
                // Exécute le démontage via la méthode dédiée.
                await UnmountPstFileAsync(pstId, cancellationToken).ConfigureAwait(false);
            }
        }

        // Construit le message final de notification.
        string finalMessage = wasCancelled
            ? $"Transfert annulé après {finalSucceeded} email(s) transféré(s)."
            : $"{finalSucceeded} email(s) d'archive / .pst redirigé(s) avec succès.";

        // Affiche le bilan final et rafraîchit toutes les vues.
        RaiseNotice(finalMessage);
        RaiseStateChanged();

        // Retourne le résultat de l'opération.
        return OperationResult.Success(finalMessage);
    }

    /// <summary>
    /// Bascule l'état Pause / Reprise du lot d'archives en cours.
    /// </summary>
    public void TogglePauseArchiveBatch()
    {
        // Bascule l'état interne du contrôleur.
        bool paused = _batchController.TogglePause();

        // Répercute l'état de pause sur l'objet de progression actif.
        if (CurrentBatchProgress is not null)
        {
            // Met à jour l'indicateur de pause.
            CurrentBatchProgress.Paused = paused;
            // Notifie l'interface.
            BatchProgressChanged?.Invoke(this, CurrentBatchProgress);
        }
    }

    /// <summary>
    /// Demande l'annulation propre du lot d'archives en cours.
    /// </summary>
    public void CancelArchiveBatch()
    {
        // Signale l'annulation immédiate au contrôleur de lot.
        _batchController.Cancel();
    }

    /// <summary>
    /// Garantit qu'une connexion Outlook active est établie, en retentant la détection si nécessaire.
    /// </summary>
    private async Task<bool> EnsureConnectedAsync(CancellationToken cancellationToken)
    {
        if (EnvironmentInfo.Mode != ConnectionMode.Disconnected)
        {
            return true;
        }

        EnvironmentInfo = await _outlookGateway.DetectEnvironmentAsync(cancellationToken: cancellationToken).ConfigureAwait(false);
        RaiseStateChanged();
        return EnvironmentInfo.Mode != ConnectionMode.Disconnected;
    }

    /// <summary>
    /// Bascule et persiste le thème Clair / Sombre dans la configuration utilisateur.
    /// </summary>
    public async Task SetDarkModeAsync(bool darkMode, CancellationToken cancellationToken = default)
    {
        // Met à jour la préférence de thème.
        Configuration.DarkMode = darkMode;
        // Persiste immédiatement sur disque.
        await _configurationStore.SaveAsync(Configuration, cancellationToken).ConfigureAwait(false);
        // Rafraîchit l'interface.
        RaiseStateChanged();
    }

    /// <summary>
    /// Retourne le service dédié à la gestion des destinataires et règles.
    /// </summary>
    public RecipientManagementService Recipients => _recipientService;

    /// <summary>
    /// Gestionnaire interne appelé lorsque la passerelle Outlook détecte un nouvel email temps réel.
    /// </summary>
    private void OnGatewayIncomingMailDetected(object? sender, OutlookEmail incoming)
    {
        // Lance le traitement asynchrone sans bloquer le thread COM de la passerelle.
        bool alreadyHandledByGateway = incoming.Status is EmailTransferStatus.Forwarded
            or EmailTransferStatus.Error
            or EmailTransferStatus.Skipped;
        _ = ProcessIncomingMailAsync(incoming, isAlreadyHandledByGateway: alreadyHandledByGateway);
    }

    /// <summary>
    /// Applique les règles métier sur un nouvel email entrant, met à jour l'état et persiste l'historique.
    /// </summary>
    private async Task ProcessIncomingMailAsync(
        OutlookEmail incoming,
        bool isAlreadyHandledByGateway,
        CancellationToken cancellationToken = default)
    {
        // Récupère les adresses destinataires actives.
        IReadOnlyList<string> activeRecipients = GetActiveRecipientEmails();

        // Si la passerelle COM a déjà exécuté le traitement (succès, erreur ou ignoré), enregistre simplement le résultat sans relancer.
        if (isAlreadyHandledByGateway)
        {
            if (incoming.Status == EmailTransferStatus.Forwarded)
            {
                InsertOrUpdateIncomingEmail(incoming, incrementRecipients: true);
                await PersistTransferHistoryAsync(cancellationToken).ConfigureAwait(false);
            }
            else if (incoming.Status == EmailTransferStatus.Error)
            {
                incoming.ForwardedAt ??= DateTimeOffset.UtcNow;
                incoming.TransferOrigin ??= EmailTransferOrigin.NewMail;
                InsertOrUpdateIncomingEmail(incoming, incrementRecipients: false);
                await PersistTransferHistoryAsync(cancellationToken).ConfigureAwait(false);
                RaiseNotice($"Échec du transfert ({incoming.Subject}) : {incoming.ErrorMessage}");
            }
            else
            {
                InsertOrUpdateIncomingEmail(incoming, incrementRecipients: false);
            }

            RaiseStateChanged();
            return;
        }

        // Si l'écoute est inactive, ajoute simplement le message en attente dans la boîte.
        if (!IsListening)
        {
            // Ajoute le message tel quel sans le transférer.
            InsertOrUpdateIncomingEmail(incoming, incrementRecipients: false);
            RaiseStateChanged();
            return;
        }

        // Évalue les règles métier d'éligibilité (Classe 43, domaines exclus, destinataires).
        ForwardingEligibilityDecision decision = ForwardingEligibilityEvaluator.Evaluate(
            incoming,
            Configuration.Rules,
            activeRecipients.Count,
            enforceSkipAlreadyForwarded: Configuration.Rules.SkipAlreadyForwarded);

        // Si le message ne respecte pas les règles, le marque comme ignoré.
        if (!decision.ShouldForward)
        {
            // Marque le statut comme ignoré.
            incoming.Status = EmailTransferStatus.Skipped;
            incoming.ErrorMessage = decision.SkipReason;
            // Insère le message dans la liste sans incrémenter les compteurs.
            InsertOrUpdateIncomingEmail(incoming, incrementRecipients: false);
            RaiseStateChanged();
            return;
        }

        // Demande à la passerelle de transférer le message entrant avec le compte expéditeur configuré.
        IReadOnlyList<ForwardEmailItemResult> results = await _outlookGateway
            .ForwardEmailsAsync(
                new[] { incoming.EntryId },
                activeRecipients,
                Configuration.Rules.MarkAsRead,
                Configuration.Rules.SkipAlreadyForwarded,
                Configuration.SenderRelay.Clone(),
                cancellationToken)
            .ConfigureAwait(false);

        // Met à jour l'email selon le résultat du transfert.
        if (results.FirstOrDefault() is { Ok: true })
        {
            // Met à jour les propriétés de transfert réussi.
            incoming.Status = EmailTransferStatus.Forwarded;
            incoming.Unread = Configuration.Rules.MarkAsRead ? false : incoming.Unread;
            incoming.ForwardedTo = new List<string>(activeRecipients);
            incoming.ForwardedAt = DateTimeOffset.UtcNow;
            incoming.TransferOrigin = EmailTransferOrigin.NewMail;
            // Insère l'email et incrémente les compteurs de destinataires.
            InsertOrUpdateIncomingEmail(incoming, incrementRecipients: true);
            await PersistTransferHistoryAsync(cancellationToken).ConfigureAwait(false);
        }
        else
        {
            // Marque le message en erreur, conserve l'horodatage de tentative et persiste pour affichage dans Transferts récents.
            incoming.Status = EmailTransferStatus.Error;
            incoming.ErrorMessage = results.FirstOrDefault()?.Error ?? "Échec du transfert automatique.";
            incoming.ForwardedAt = DateTimeOffset.UtcNow;
            incoming.TransferOrigin = EmailTransferOrigin.NewMail;
            InsertOrUpdateIncomingEmail(incoming, incrementRecipients: false);
            await PersistTransferHistoryAsync(cancellationToken).ConfigureAwait(false);
            RaiseNotice($"Échec du transfert : {incoming.ErrorMessage}");
        }

        // Notifie les vues de la mise à jour.
        RaiseStateChanged();
    }

    /// <summary>
    /// Fusionne un résultat de scan dans l'état interne en préservant les emails déjà transférés.
    /// </summary>
    private List<string> MergeScanResults(ScanResult scanResult, bool replaceStoresAndFolders)
    {
        // Liste des identifiants d'archives encore en attente découverts pendant ce scan.
        List<string> discoveredPendingArchiveIds = new();

        // Verrouille l'état pour garantir une fusion atomique.
        lock (_stateLock)
        {
            // Met à jour les magasins (remplacement complet ou fusion par ID).
            if (replaceStoresAndFolders)
            {
                // Remplace la liste des magasins et dossiers.
                Stores = new List<OutlookStore>(scanResult.Stores);
                Folders = new List<OutlookFolder>(scanResult.Folders);
                if (scanResult.Accounts.Count > 0)
                {
                    Accounts = new List<OutlookAccount>(scanResult.Accounts);
                }
            }
            else
            {
                // Indexe les magasins existants par ID pour mise à jour sans doublon.
                Dictionary<string, OutlookStore> storeMap = Stores.ToDictionary(static s => s.Id, StringComparer.Ordinal);
                foreach (OutlookStore store in scanResult.Stores)
                {
                    // Insère ou remplace le magasin scanné.
                    storeMap[store.Id] = store;
                }
                Stores = storeMap.Values.ToList();

                // Indexe les dossiers existants par ID pour mise à jour sans doublon.
                Dictionary<string, OutlookFolder> folderMap = Folders.ToDictionary(static f => f.Id, StringComparer.Ordinal);
                foreach (OutlookFolder folder in scanResult.Folders)
                {
                    // Insère ou remplace le dossier scanné.
                    folderMap[folder.Id] = folder;
                }
                Folders = folderMap.Values.ToList();
            }

            // Indexe les emails déjà en mémoire et ceux issus de l'historique persistant.
            Dictionary<string, OutlookEmail> emailMap = Emails.ToDictionary(static e => e.EntryId, StringComparer.Ordinal);

            // Réinjecte l'historique persisté pour préserver les transferts réalisés lors de sessions précédentes.
            foreach (OutlookEmail historic in Configuration.TransferHistory)
            {
                // Ajoute l'entrée historique si elle n'est pas déjà chargée en mémoire.
                emailMap.TryAdd(historic.EntryId, historic.Clone());
            }

            // Fusionne chaque email nouvellement scanné sans écraser un statut déjà transféré ou en erreur connue.
            foreach (OutlookEmail scanned in scanResult.Emails)
            {
                // Vérifie si cet email existait déjà en mémoire avec le statut Transféré ou Erreur.
                if (emailMap.TryGetValue(scanned.EntryId, out OutlookEmail? existing)
                    && existing.Status is EmailTransferStatus.Forwarded or EmailTransferStatus.Error)
                {
                    // Conserve la fiche existante avec ses destinataires, son horodatage ou sa cause d'erreur.
                    emailMap[scanned.EntryId] = existing;
                }
                else
                {
                    // Enregistre l'email fraîchement scanné.
                    emailMap[scanned.EntryId] = scanned;
                    // Collecte les emails d'archive encore en attente pour l'invitation de redirection.
                    if (scanned.IsArchive && scanned.Status == EmailTransferStatus.Pending)
                    {
                        // Ajoute l'EntryID à la liste des archives à proposer.
                        discoveredPendingArchiveIds.Add(scanned.EntryId);
                    }
                }
            }

            // Met à jour la liste consolidée des emails.
            Emails = emailMap.Values.ToList();
        }

        // Retourne la liste des archives en attente découvertes.
        return discoveredPendingArchiveIds;
    }

    /// <summary>
    /// Insère un nouvel email entrant en tête de liste et incrémente optionnellement les compteurs destinataires.
    /// </summary>
    private void InsertOrUpdateIncomingEmail(OutlookEmail incoming, bool incrementRecipients)
    {
        // Verrouille l'état pour garantir une mise à jour cohérente.
        lock (_stateLock)
        {
            // Supprime une éventuelle entrée précédente portant le même EntryID.
            Emails.RemoveAll(e => string.Equals(e.EntryId, incoming.EntryId, StringComparison.Ordinal));
            // Insère l'email en tête de liste pour un affichage immédiat.
            Emails.Insert(0, incoming);

            // Incrémente le compteur de chaque destinataire actif si le transfert a réussi.
            if (incrementRecipients)
            {
                // Parcourt tous les destinataires configurés.
                foreach (RecipientConfig recipient in Configuration.Recipients)
                {
                    // Incrémente uniquement les destinataires actifs.
                    if (recipient.Enabled)
                    {
                        // Ajoute 1 au compteur cumulé.
                        recipient.ForwardedCount++;
                    }
                }
            }
        }
    }

    /// <summary>
    /// Marque un email existant comme transféré et incrémente les compteurs des destinataires actifs.
    /// </summary>
    private void MarkEmailAsForwardedInState(
        string entryId,
        IReadOnlyList<string> activeRecipients,
        bool markAsRead,
        EmailTransferOrigin? overrideOrigin)
    {
        // Verrouille l'état pour mettre à jour l'email et les compteurs de manière atomique.
        lock (_stateLock)
        {
            // Recherche l'email dans la liste en mémoire.
            OutlookEmail? email = Emails.FirstOrDefault(e => string.Equals(e.EntryId, entryId, StringComparison.Ordinal));

            // Met à jour ses métadonnées si trouvé.
            if (email is not null)
            {
                // Passe le statut à Transféré.
                email.Status = EmailTransferStatus.Forwarded;
                // Applique le marquage comme lu si demandé.
                if (markAsRead)
                {
                    // Marque l'email comme lu.
                    email.Unread = false;
                }
                // Enregistre la liste des destinataires.
                email.ForwardedTo = new List<string>(activeRecipients);
                // Enregistre l'horodatage UTC du transfert.
                email.ForwardedAt = DateTimeOffset.UtcNow;
                // Détermine l'origine du transfert (forcée ou déduite du type d'email).
                email.TransferOrigin = overrideOrigin
                    ?? (email.IsPst ? EmailTransferOrigin.Pst : email.IsArchive ? EmailTransferOrigin.Archive : EmailTransferOrigin.Manual);
                // Efface toute erreur précédente.
                email.ErrorMessage = null;
            }

            // Incrémente le compteur de chaque destinataire actif.
            foreach (RecipientConfig recipient in Configuration.Recipients)
            {
                // Vérifie que le destinataire est actif.
                if (recipient.Enabled)
                {
                    // Incrémente son compteur de messages transférés.
                    recipient.ForwardedCount++;
                }
            }
        }
    }

    /// <summary>
    /// Enregistre un état d'erreur sur un email en mémoire après un échec de transfert.
    /// </summary>
    private void MarkEmailAsErrorInState(string entryId, string errorMessage)
    {
        // Verrouille l'état pour la mise à jour du message.
        lock (_stateLock)
        {
            // Recherche le message par EntryID.
            OutlookEmail? email = Emails.FirstOrDefault(e => string.Equals(e.EntryId, entryId, StringComparison.Ordinal));
            // Si trouvé, enregistre son statut d'erreur, l'horodatage de tentative et le détail de diagnostic.
            if (email is not null)
            {
                email.Status = EmailTransferStatus.Error;
                email.ErrorMessage = errorMessage;
                email.ForwardedAt = DateTimeOffset.UtcNow;
                email.TransferOrigin ??= email.IsPst
                    ? EmailTransferOrigin.Pst
                    : email.IsArchive
                        ? EmailTransferOrigin.Archive
                        : EmailTransferOrigin.Manual;
            }
        }
    }

    /// <summary>
    /// Synchronise les derniers emails transférés (et tentatives en erreur) dans Configuration.TransferHistory et sauvegarde sur disque.
    /// </summary>
    private async Task PersistTransferHistoryAsync(CancellationToken cancellationToken)
    {
        // Met à jour l'historique limité aux 250 entrées les plus récentes pour garder un fichier JSON léger.
        lock (_stateLock)
        {
            // Extrait et trie les emails transférés ou en erreur du plus récent au plus ancien.
            Configuration.TransferHistory = Emails
                .Where(static e => e.Status is EmailTransferStatus.Forwarded or EmailTransferStatus.Error)
                .OrderByDescending(static e => e.ForwardedAt ?? e.ReceivedAt)
                .Take(250)
                .Select(static e => e.Clone())
                .ToList();
        }

        // Sauvegarde la configuration complète sur disque.
        await _configurationStore.SaveAsync(Configuration, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>
    /// Déclenche l'événement de notification utilisateur.
    /// </summary>
    private void RaiseNotice(string message) => NoticeRaised?.Invoke(this, message);

    /// <summary>
    /// Déclenche l'événement de changement d'état global.
    /// </summary>
    private void RaiseStateChanged() => StateChanged?.Invoke(this, EventArgs.Empty);

    /// <summary>
    /// Libère proprement les abonnements et la passerelle Outlook à la fermeture de l'application.
    /// </summary>
    public void Dispose()
    {
        // Évite toute double libération.
        if (_disposed)
        {
            // Retourne immédiatement si déjà libéré.
            return;
        }

        // Désabonne l'événement entrant de la passerelle et le renouvellement OAuth.
        _outlookGateway.IncomingMailDetected -= OnGatewayIncomingMailDetected;
        if (_oauthRelayService is not null)
        {
            _oauthRelayService.TokensRefreshed -= OnOAuthTokensRefreshed;
        }
        // Libère la passerelle Outlook et ses éventuels objets COM.
        _outlookGateway.Dispose();
        // Marque l'instance comme libérée.
        _disposed = true;
    }
}
