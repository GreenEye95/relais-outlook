// Importation des collections observables WPF et du lancement de liens navigateur.
using System.Collections.ObjectModel;
using System.Diagnostics;
// Importation des modèles et cas d'usage applicatifs.
using RelaisOutlook.Application.Models;
using RelaisOutlook.Application.UseCases;
// Importation des primitives MVVM.
using RelaisOutlook.Desktop.Presentation.Mvvm;
// Importation des entités, énumérations et objets valeur du domaine.
using RelaisOutlook.Domain.Entities;
using RelaisOutlook.Domain.Enums;
using RelaisOutlook.Domain.ValueObjects;

// Déclaration de l'espace de noms dédié aux ViewModels WPF.
namespace RelaisOutlook.Desktop.Presentation.ViewModels;

/// <summary>
/// Représente une option affichable dans la liste déroulante de stratégie de démarrage sans droits admin.
/// </summary>
public sealed record StartupStrategyOption(StartupRegistrationStrategy Strategy, string Label);

/// <summary>
/// Représente une option affichable dans le sélecteur du compte expéditeur responsable des envois.
/// </summary>
public sealed record SenderRelayModeOption(SenderRelayMode Mode, string Label);

/// <summary>
/// Représente un fournisseur OAuth 2.0 navigateur sélectionnable (Microsoft ou Google).
/// </summary>
public sealed record OAuthProviderOption(OAuthMailProvider Provider, string Label);

/// <summary>
/// Représente une boîte mail source détectée dans Outlook avec sa case d'activation du transfert automatique.
/// </summary>
public sealed class SourceMailboxItemViewModel : ObservableObject
{
    private readonly Action<string, bool> _onToggle;
    private bool _isMonitored;

    public OutlookStore Store { get; }
    public string StoreId => Store.Id;
    public string DisplayName => Store.DisplayName;
    public string RoleBadge => Store.IsDefault ? "Boîte principale" : "Secondaire / partagée";
    public string MetaSummary => Store.SizeMB > 0
        ? $"{Store.TotalItems} éléments  ·  {Store.SizeMB / 1024d:0.0} Go"
        : $"{Store.TotalItems} éléments";

    public bool IsMonitored
    {
        get => _isMonitored;
        set
        {
            if (SetProperty(ref _isMonitored, value))
            {
                _onToggle(Store.Id, value);
            }
        }
    }

    public SourceMailboxItemViewModel(OutlookStore store, bool isMonitored, Action<string, bool> onToggle)
    {
        Store = store;
        _isMonitored = isMonitored;
        _onToggle = onToggle;
    }
}

/// <summary>
/// ViewModel de la vue "Redirections &amp; Règles" : sélection des boîtes sources, compte expéditeur
/// (auto, compte Outlook de la machine, connexion navigateur OAuth 2.0/2FA ou SMTP auto-configuré),
/// destinataires, démarrage Windows sans admin et règles MAPI.
/// </summary>
public sealed class RecipientsViewModel : ObservableObject
{
    // Référence vers le coordinateur applicatif.
    private readonly RelaisOutlookCoordinator _coordinator;

    // Rappel permettant d'afficher un bandeau de notification global.
    private readonly Action<string> _raiseNotice;

    // Identifiants OAuth facultatifs pré-déployés via oauth-defaults.json.
    private readonly OAuthDefaultClientConfig _oauthDefaults;

    // Permet d'annuler immédiatement une attente de connexion navigateur en cours.
    private CancellationTokenSource? _oauthConnectCts;

    // Champs du formulaire d'ajout de destinataires.
    private string _emailInput = string.Empty;
    private string _labelInput = string.Empty;
    private string? _formError;

    // Champ du formulaire d'ajout de domaine exclu.
    private string _domainInput = string.Empty;

    // États d'opérations asynchrones.
    private bool _isUpdatingStartup;
    private bool _isRefreshingMailboxes;
    private bool _isTestingSmtp;
    private bool _isConnectingOAuth;
    private bool _isTestingOAuth;
    private bool _isSyncingFromModel;

    // Copies locales liées aux règles MAPI et Windows.
    private bool _launchAtStartup;
    private bool _startMinimizedToTray;
    private bool _autoStartListenerOnLaunch;
    private StartupRegistrationStrategy _startupStrategy;
    private bool _markAsRead;
    private bool _onlyStandardMailClass43;
    private bool _skipAlreadyForwarded;
    private bool _autoPromptArchivesOnScan;
    private int _pollingIntervalSec;

    // Champs de configuration du compte expéditeur responsable des transferts.
    private SenderRelayMode _senderRelayMode = SenderRelayMode.AutoOriginAccount;
    private OutlookAccount? _selectedDetectedOutlookAccount;
    private string _outlookSenderEmailInput = string.Empty;

    // Champs Mode 3 : Connexion via navigateur OAuth 2.0 PKCE (2FA/MFA).
    private OAuthMailProvider _selectedOAuthProvider = OAuthMailProvider.Microsoft;
    private string _oauthLoginHintInput = string.Empty;
    private string _oauthClientIdInput = string.Empty;
    private string _oauthClientSecretInput = string.Empty;
    private string _oauthTenantIdInput = "common";
    private bool _isOAuthConnected;
    private string _oauthConnectedEmail = string.Empty;
    private OAuthMailProvider _oauthConnectedProvider = OAuthMailProvider.Microsoft;
    private bool _hasSavedOAuthClientSecret;
    private bool _isOAuthAdvancedExpanded;

    // Champs Mode 4 : Compte SMTP auto-configuré ou personnalisé.
    private string _smtpFromEmail = string.Empty;
    private string _smtpDisplayName = string.Empty;
    private string _smtpHost = string.Empty;
    private int _smtpPort = 587;
    private bool _smtpUseSsl = true;
    private string _smtpUsername = string.Empty;
    private string _smtpPasswordInput = string.Empty;
    private string? _smtpPresetHint;
    private string? _smtpProviderName;
    private OAuthMailProvider? _smtpRecommendedOAuthProvider;
    private string? _smtpAppPasswordHelpUrl;
    private string? _smtpAppPasswordInstructions;
    private bool _isSmtpAdvancedExpanded;
    private string? _senderFeedback;
    private bool _hasSavedSmtpPassword;
    private bool _isEditingSenderDraft;

    // Collections observables liées aux listes XAML.
    public ObservableCollection<RecipientConfig> Recipients { get; } = new();
    public ObservableCollection<string> ExcludedDomains { get; } = new();
    public ObservableCollection<SourceMailboxItemViewModel> SourceMailboxes { get; } = new();
    public ObservableCollection<OutlookAccount> DetectedOutlookAccounts { get; } = new();

    // Options disponibles pour le démarrage utilisateur sans droits administrateur.
    public IReadOnlyList<StartupStrategyOption> StartupStrategyOptions { get; } = new[]
    {
        new StartupStrategyOption(StartupRegistrationStrategy.StartupFolderWithRegistryFallback, "Dossier Démarrage utilisateur + repli HKCU\\Run (Recommandé, 0 admin)"),
        new StartupStrategyOption(StartupRegistrationStrategy.UserStartupFolderOnly, "Dossier Démarrage utilisateur uniquement (si registre bloqué par GPO)"),
        new StartupStrategyOption(StartupRegistrationStrategy.CurrentUserRegistryRunOnly, "Clé registre utilisateur HKCU\\Run uniquement (0 admin)")
    };

    // Options disponibles pour le choix du compte expéditeur responsable du transfert (les plus simples et pérennes en premier).
    public IReadOnlyList<SenderRelayModeOption> SenderRelayModeOptions { get; } = new[]
    {
        new SenderRelayModeOption(SenderRelayMode.AutoOriginAccount, "Automatique — Boîte Outlook d'origine (transfert natif)"),
        new SenderRelayModeOption(SenderRelayMode.SpecificOutlookAccount, "Compte connecté dans Outlook (Recommandé 2FA — Gmail, Hotmail, Outlook, permanent)"),
        new SenderRelayModeOption(SenderRelayMode.ExternalSmtpAccount, "Connexion directe auto-configurée (Gmail, Yahoo, iCloud, OVH, Orange, Free... — permanent)"),
        new SenderRelayModeOption(SenderRelayMode.OAuthBrowserAccount, "Avancé — Connexion navigateur OAuth 2.0 (Microsoft Entra ID / entreprise)")
    };

    // Fournisseurs officiels compatibles avec la connexion OAuth 2.0 dans le navigateur.
    public IReadOnlyList<OAuthProviderOption> OAuthProviderOptions { get; } = new[]
    {
        new OAuthProviderOption(OAuthMailProvider.Microsoft, "Microsoft (Outlook.com, Hotmail, Live, Microsoft 365)"),
        new OAuthProviderOption(OAuthMailProvider.Google, "Google (Gmail, Google Workspace)")
    };

    // Commandes exposées à la vue XAML.
    public AsyncRelayCommand AddRecipientsCommand { get; }
    public AsyncRelayCommand ToggleRecipientCommand { get; }
    public AsyncRelayCommand RemoveRecipientCommand { get; }
    public AsyncRelayCommand AddExcludedDomainCommand { get; }
    public AsyncRelayCommand RemoveExcludedDomainCommand { get; }
    public AsyncRelayCommand MonitorAllMailboxesCommand { get; }
    public AsyncRelayCommand RefreshMailboxesCommand { get; }
    public AsyncRelayCommand SaveSenderRelayCommand { get; }
    public AsyncRelayCommand TestSmtpCommand { get; }
    public AsyncRelayCommand ConnectOAuthBrowserCommand { get; }
    public RelayCommand CancelOAuthConnectCommand { get; }
    public AsyncRelayCommand DisconnectOAuthCommand { get; }
    public AsyncRelayCommand TestOAuthCommand { get; }
    public RelayCommand CopyOAuthRedirectUriCommand { get; }
    public RelayCommand OpenOAuthPortalCommand { get; }
    public RelayCommand SwitchToRecommendedOAuthCommand { get; }
    public RelayCommand SwitchToOutlookAccountModeCommand { get; }
    public RelayCommand OpenAppPasswordHelpCommand { get; }

    /// <summary>
    /// Initialise le ViewModel de gestion des boîtes sources, expéditeur, destinataires et règles.
    /// </summary>
    public RecipientsViewModel(RelaisOutlookCoordinator coordinator, Action<string> raiseNotice)
    {
        _coordinator = coordinator ?? throw new ArgumentNullException(nameof(coordinator));
        _raiseNotice = raiseNotice ?? throw new ArgumentNullException(nameof(raiseNotice));
        _oauthDefaults = _coordinator.GetOAuthBundledDefaults();

        AddRecipientsCommand = new AsyncRelayCommand(ExecuteAddRecipientsAsync);

        ToggleRecipientCommand = new AsyncRelayCommand(async param =>
        {
            if (param is string id)
            {
                await _coordinator.Recipients.ToggleRecipientAsync(_coordinator.Configuration, id);
                Refresh();
            }
        });

        RemoveRecipientCommand = new AsyncRelayCommand(async param =>
        {
            if (param is string id)
            {
                await _coordinator.Recipients.RemoveRecipientAsync(_coordinator.Configuration, id);
                Refresh();
                _raiseNotice("Destinataire retiré.");
            }
        });

        AddExcludedDomainCommand = new AsyncRelayCommand(ExecuteAddExcludedDomainAsync);

        RemoveExcludedDomainCommand = new AsyncRelayCommand(async param =>
        {
            if (param is string domain)
            {
                await _coordinator.Recipients.RemoveExcludedDomainAsync(_coordinator.Configuration, domain);
                Refresh();
            }
        });

        MonitorAllMailboxesCommand = new AsyncRelayCommand(() => _coordinator.MonitorAllSourceMailboxesAsync());
        RefreshMailboxesCommand = new AsyncRelayCommand(ExecuteRefreshMailboxesAsync);
        SaveSenderRelayCommand = new AsyncRelayCommand(ExecuteSaveSenderRelayAsync);
        TestSmtpCommand = new AsyncRelayCommand(ExecuteTestSmtpAsync);

        ConnectOAuthBrowserCommand = new AsyncRelayCommand(ExecuteConnectOAuthBrowserAsync);
        CancelOAuthConnectCommand = new RelayCommand(ExecuteCancelOAuthConnect);
        DisconnectOAuthCommand = new AsyncRelayCommand(ExecuteDisconnectOAuthAsync);
        TestOAuthCommand = new AsyncRelayCommand(ExecuteTestOAuthAsync);
        CopyOAuthRedirectUriCommand = new RelayCommand(ExecuteCopyOAuthRedirectUri);
        OpenOAuthPortalCommand = new RelayCommand(ExecuteOpenOAuthPortal);
        SwitchToRecommendedOAuthCommand = new RelayCommand(ExecuteSwitchToRecommendedOAuth);
        SwitchToOutlookAccountModeCommand = new RelayCommand(ExecuteSwitchToOutlookAccountMode);
        OpenAppPasswordHelpCommand = new RelayCommand(ExecuteOpenAppPasswordHelp);
    }

    // Saisie d'une ou plusieurs adresses email destinataires.
    public string EmailInput
    {
        get => _emailInput;
        set
        {
            if (SetProperty(ref _emailInput, value) && !string.IsNullOrEmpty(_formError))
            {
                FormError = null;
            }
        }
    }

    public string LabelInput
    {
        get => _labelInput;
        set => SetProperty(ref _labelInput, value);
    }

    public string? FormError
    {
        get => _formError;
        set => SetProperty(ref _formError, value);
    }

    public string DomainInput
    {
        get => _domainInput;
        set => SetProperty(ref _domainInput, value);
    }

    public bool IsUpdatingStartup
    {
        get => _isUpdatingStartup;
        private set
        {
            if (SetProperty(ref _isUpdatingStartup, value))
            {
                OnPropertyChanged(nameof(StartupStatusBadge));
            }
        }
    }

    public bool IsRefreshingMailboxes
    {
        get => _isRefreshingMailboxes;
        private set
        {
            if (SetProperty(ref _isRefreshingMailboxes, value))
            {
                OnPropertyChanged(nameof(RefreshMailboxesButtonLabel));
            }
        }
    }

    public bool IsTestingSmtp
    {
        get => _isTestingSmtp;
        private set
        {
            if (SetProperty(ref _isTestingSmtp, value))
            {
                OnPropertyChanged(nameof(TestSmtpButtonLabel));
            }
        }
    }

    public bool IsConnectingOAuth
    {
        get => _isConnectingOAuth;
        private set
        {
            if (SetProperty(ref _isConnectingOAuth, value))
            {
                OnPropertyChanged(nameof(ConnectOAuthButtonLabel));
            }
        }
    }

    public bool IsTestingOAuth
    {
        get => _isTestingOAuth;
        private set
        {
            if (SetProperty(ref _isTestingOAuth, value))
            {
                OnPropertyChanged(nameof(TestOAuthButtonLabel));
            }
        }
    }

    public string RefreshMailboxesButtonLabel => IsRefreshingMailboxes ? "Détection..." : "Actualiser les boîtes";
    public string TestSmtpButtonLabel => IsTestingSmtp ? "Test en cours..." : "Tester l'envoi";
    public string ConnectOAuthButtonLabel => IsConnectingOAuth
        ? "Attente de validation dans le navigateur..."
        : IsOAuthConnected
            ? "Reconnecter / Changer de compte dans le navigateur"
            : "Connecter le compte dans le navigateur (2FA)";
    public string TestOAuthButtonLabel => IsTestingOAuth ? "Test en cours..." : "Tester l'envoi";

    // === Propriétés du sélecteur de compte expéditeur ===

    public SenderRelayMode SenderRelayMode
    {
        get => _senderRelayMode;
        set
        {
            if (SetProperty(ref _senderRelayMode, value))
            {
                OnPropertyChanged(nameof(IsAutoSenderMode));
                OnPropertyChanged(nameof(IsSpecificOutlookSenderMode));
                OnPropertyChanged(nameof(IsOAuthBrowserSenderMode));
                OnPropertyChanged(nameof(IsExternalSmtpSenderMode));
                OnPropertyChanged(nameof(SenderRelayStatusBadge));

                if (!_isSyncingFromModel)
                {
                    if (value == SenderRelayMode.AutoOriginAccount)
                    {
                        _isEditingSenderDraft = false;
                        _ = ExecuteSaveSenderRelayAsync();
                    }
                    else
                    {
                        _isEditingSenderDraft = true;
                        if (value == SenderRelayMode.OAuthBrowserAccount)
                        {
                            ApplyOAuthDefaultsForSelectedProviderIfNeeded();
                        }
                    }
                }
            }
        }
    }

    public bool IsAutoSenderMode => _senderRelayMode == SenderRelayMode.AutoOriginAccount;
    public bool IsSpecificOutlookSenderMode => _senderRelayMode == SenderRelayMode.SpecificOutlookAccount;
    public bool IsOAuthBrowserSenderMode => _senderRelayMode == SenderRelayMode.OAuthBrowserAccount;
    public bool IsExternalSmtpSenderMode => _senderRelayMode == SenderRelayMode.ExternalSmtpAccount;
    public bool HasDetectedOutlookAccounts => DetectedOutlookAccounts.Count > 0;

    public OutlookAccount? SelectedDetectedOutlookAccount
    {
        get => _selectedDetectedOutlookAccount;
        set
        {
            if (SetProperty(ref _selectedDetectedOutlookAccount, value) && value is not null && !_isSyncingFromModel)
            {
                OutlookSenderEmailInput = value.SmtpAddress;
            }
        }
    }

    public string OutlookSenderEmailInput
    {
        get => _outlookSenderEmailInput;
        set
        {
            if (SetProperty(ref _outlookSenderEmailInput, value) && !_isSyncingFromModel)
            {
                _isEditingSenderDraft = true;
            }
        }
    }

    // === Propriétés Mode 3 : Connexion navigateur OAuth 2.0 PKCE ===

    public OAuthMailProvider SelectedOAuthProvider
    {
        get => _selectedOAuthProvider;
        set
        {
            if (SetProperty(ref _selectedOAuthProvider, value))
            {
                OnPropertyChanged(nameof(IsOAuthMicrosoftProvider));
                OnPropertyChanged(nameof(IsOAuthGoogleProvider));
                OnPropertyChanged(nameof(OAuthSetupInstructions));
                OnPropertyChanged(nameof(OAuthPortalButtonLabel));
                if (!_isSyncingFromModel)
                {
                    _isEditingSenderDraft = true;
                    ApplyOAuthDefaultsForSelectedProviderIfNeeded();
                }
            }
        }
    }

    public bool IsOAuthMicrosoftProvider => _selectedOAuthProvider == OAuthMailProvider.Microsoft;
    public bool IsOAuthGoogleProvider => _selectedOAuthProvider == OAuthMailProvider.Google;

    public string OAuthLoginHintInput
    {
        get => _oauthLoginHintInput;
        set
        {
            if (SetProperty(ref _oauthLoginHintInput, value) && !_isSyncingFromModel)
            {
                _isEditingSenderDraft = true;
                // Bascule automatiquement sur Microsoft ou Google selon le domaine saisi par l'utilisateur.
                SmtpProviderPreset? preset = SenderRelayConfig.TrySuggestSmtpPreset(value);
                if (preset?.RecommendedOAuthProvider is OAuthMailProvider detectedProvider
                    && detectedProvider != _selectedOAuthProvider)
                {
                    SelectedOAuthProvider = detectedProvider;
                }
            }
        }
    }

    public string OAuthClientIdInput
    {
        get => _oauthClientIdInput;
        set
        {
            if (SetProperty(ref _oauthClientIdInput, value) && !_isSyncingFromModel)
            {
                _isEditingSenderDraft = true;
            }
        }
    }

    public string OAuthClientSecretInput
    {
        get => _oauthClientSecretInput;
        set => SetProperty(ref _oauthClientSecretInput, value);
    }

    public string OAuthTenantIdInput
    {
        get => _oauthTenantIdInput;
        set
        {
            if (SetProperty(ref _oauthTenantIdInput, value) && !_isSyncingFromModel)
            {
                _isEditingSenderDraft = true;
            }
        }
    }

    public bool IsOAuthConnected
    {
        get => _isOAuthConnected;
        private set
        {
            if (SetProperty(ref _isOAuthConnected, value))
            {
                OnPropertyChanged(nameof(OAuthConnectedSummary));
                OnPropertyChanged(nameof(ConnectOAuthButtonLabel));
                OnPropertyChanged(nameof(CanActivateExistingOAuth));
            }
        }
    }

    public bool HasSavedOAuthClientSecret
    {
        get => _hasSavedOAuthClientSecret;
        private set => SetProperty(ref _hasSavedOAuthClientSecret, value);
    }

    public bool IsOAuthAdvancedExpanded
    {
        get => _isOAuthAdvancedExpanded;
        set => SetProperty(ref _isOAuthAdvancedExpanded, value);
    }

    public bool CanActivateExistingOAuth =>
        IsOAuthConnected && _coordinator.Configuration.SenderRelay.Mode != SenderRelayMode.OAuthBrowserAccount;

    public string OAuthConnectedSummary
    {
        get
        {
            if (!IsOAuthConnected || string.IsNullOrWhiteSpace(_oauthConnectedEmail))
            {
                return "Aucun compte connecté dans le navigateur.";
            }

            string apiLabel = _oauthConnectedProvider == OAuthMailProvider.Microsoft
                ? "Microsoft Graph API (Outlook / Hotmail / Microsoft 365)"
                : "Google Gmail API";
            return $"{_oauthConnectedEmail}  ·  {apiLabel}";
        }
    }

    public string OAuthPortalButtonLabel => IsOAuthMicrosoftProvider
        ? "Ouvrir le portail Microsoft Entra ID"
        : "Ouvrir Google Cloud Console (OAuth)";

    public string OAuthSetupInstructions => IsOAuthMicrosoftProvider
        ? "Option entreprise / Microsoft Entra ID (2 min, gratuit, jeton permanent) : Inscriptions d'applications → Nouvelle inscription → Comptes d'organisation et personnels → URI de redirection « Client public/natif (mobile et bureau) » = http://localhost → Autorisations déléguées : Mail.Send et User.Read → copiez le Client ID ci-dessous."
        : "Note importante pour Gmail : Google révoque les sessions OAuth en mode Test après 7 jours. Pour un compte Gmail permanent sans Google Cloud Console, utilisez plutôt le mode « Compte connecté dans Outlook » ou « Connexion directe auto-configurée » (code d'accès 16 lettres, permanent).";

    public string OAuthRedirectUriDisplay => "http://localhost";

    // === Propriétés Mode 4 : Compte SMTP auto-configuré ou personnalisé ===

    public string SmtpFromEmail
    {
        get => _smtpFromEmail;
        set
        {
            if (SetProperty(ref _smtpFromEmail, value) && !_isSyncingFromModel)
            {
                _isEditingSenderDraft = true;
                ApplySmtpPresetFromEmail(value, updateHostFields: true);
            }
        }
    }

    public string SmtpDisplayName
    {
        get => _smtpDisplayName;
        set
        {
            if (SetProperty(ref _smtpDisplayName, value) && !_isSyncingFromModel)
            {
                _isEditingSenderDraft = true;
            }
        }
    }

    public string SmtpHost
    {
        get => _smtpHost;
        set
        {
            if (SetProperty(ref _smtpHost, value) && !_isSyncingFromModel)
            {
                _isEditingSenderDraft = true;
            }
        }
    }

    public int SmtpPort
    {
        get => _smtpPort;
        set
        {
            if (SetProperty(ref _smtpPort, value is >= 1 and <= 65535 ? value : 587) && !_isSyncingFromModel)
            {
                _isEditingSenderDraft = true;
            }
        }
    }

    public bool SmtpUseSsl
    {
        get => _smtpUseSsl;
        set
        {
            if (SetProperty(ref _smtpUseSsl, value) && !_isSyncingFromModel)
            {
                _isEditingSenderDraft = true;
            }
        }
    }

    public string SmtpUsername
    {
        get => _smtpUsername;
        set
        {
            if (SetProperty(ref _smtpUsername, value) && !_isSyncingFromModel)
            {
                _isEditingSenderDraft = true;
            }
        }
    }

    public string SmtpPasswordInput
    {
        get => _smtpPasswordInput;
        set => SetProperty(ref _smtpPasswordInput, value);
    }

    public bool HasSavedSmtpPassword
    {
        get => _hasSavedSmtpPassword;
        private set => SetProperty(ref _hasSavedSmtpPassword, value);
    }

    public string? SmtpPresetHint
    {
        get => _smtpPresetHint;
        private set => SetProperty(ref _smtpPresetHint, value);
    }

    // Affiche le raccourci 1-clic OAuth uniquement si un Client ID pré-déployé (oauth-defaults.json) est disponible (zéro console Cloud).
    public bool HasRecommendedOAuthSwitch =>
        _smtpRecommendedOAuthProvider == OAuthMailProvider.Microsoft && _oauthDefaults.HasMicrosoftDefaults;

    public string RecommendedOAuthSwitchLabel => "Connecter en 1 clic dans le navigateur Microsoft (2FA)";

    public bool HasAppPasswordHelpUrl => !string.IsNullOrWhiteSpace(_smtpAppPasswordHelpUrl);

    public string? SmtpAppPasswordInstructions
    {
        get => _smtpAppPasswordInstructions;
        private set => SetProperty(ref _smtpAppPasswordInstructions, value);
    }

    public string AppPasswordHelpButtonLabel => string.IsNullOrWhiteSpace(_smtpProviderName)
        ? "Générer mon code d'accès (30 s)"
        : $"Générer mon code d'accès {_smtpProviderName} (30 s)";

    public bool IsSmtpAdvancedExpanded
    {
        get => _isSmtpAdvancedExpanded;
        set => SetProperty(ref _isSmtpAdvancedExpanded, value);
    }

    public string? SenderFeedback
    {
        get => _senderFeedback;
        private set => SetProperty(ref _senderFeedback, value);
    }

    public string SenderRelayStatusBadge => _coordinator.Configuration.SenderRelay.Mode switch
    {
        SenderRelayMode.SpecificOutlookAccount when !string.IsNullOrWhiteSpace(_coordinator.Configuration.SenderRelay.OutlookAccountEmail)
            => $"Via Outlook : {_coordinator.Configuration.SenderRelay.OutlookAccountEmail}",
        SenderRelayMode.OAuthBrowserAccount when _coordinator.Configuration.SenderRelay.IsOAuthConnected
            => $"Via navigateur (2FA) : {_coordinator.Configuration.SenderRelay.OAuthConnectedEmail}",
        SenderRelayMode.ExternalSmtpAccount when !string.IsNullOrWhiteSpace(_coordinator.Configuration.SenderRelay.SmtpFromEmail)
            => $"Via SMTP : {_coordinator.Configuration.SenderRelay.SmtpFromEmail}",
        _ => "Auto (boîte d'origine)"
    };

    // === Résumés des boîtes sources ===

    public bool HasNoSourceMailboxes => SourceMailboxes.Count == 0;

    public string SourceMailboxesSummary
    {
        get
        {
            if (SourceMailboxes.Count == 0)
            {
                return "Aucune boîte mail détectée (cliquez sur « Actualiser les boîtes » si Outlook vient d'être ouvert)";
            }

            int activeCount = SourceMailboxes.Count(static m => m.IsMonitored);
            return $"{activeCount} boîte(s) surveillée(s) sur {SourceMailboxes.Count} détectée(s)";
        }
    }

    // === Propriétés Démarrage Windows & Règles MAPI ===

    public bool LaunchAtStartup
    {
        get => _launchAtStartup;
        set
        {
            if (SetProperty(ref _launchAtStartup, value) && !_isSyncingFromModel)
            {
                _ = ApplyWindowsStartupAsync(value, _startMinimizedToTray, _startupStrategy);
            }
        }
    }

    public bool StartMinimizedToTray
    {
        get => _startMinimizedToTray;
        set
        {
            if (SetProperty(ref _startMinimizedToTray, value) && !_isSyncingFromModel)
            {
                _ = ApplyWindowsStartupAsync(_launchAtStartup, value, _startupStrategy);
            }
        }
    }

    public StartupRegistrationStrategy StartupStrategy
    {
        get => _startupStrategy;
        set
        {
            if (SetProperty(ref _startupStrategy, value) && !_isSyncingFromModel)
            {
                if (_launchAtStartup)
                {
                    _ = ApplyWindowsStartupAsync(_launchAtStartup, _startMinimizedToTray, value);
                }
                else
                {
                    _coordinator.Configuration.Rules.StartupStrategy = value;
                    _ = _coordinator.Recipients.SaveRulesAsync(_coordinator.Configuration);
                }
            }
        }
    }

    public bool AutoStartListenerOnLaunch
    {
        get => _autoStartListenerOnLaunch;
        set
        {
            if (SetProperty(ref _autoStartListenerOnLaunch, value) && !_isSyncingFromModel)
            {
                _coordinator.Configuration.Rules.AutoStartListenerOnLaunch = value;
                _ = _coordinator.Recipients.SaveRulesAsync(_coordinator.Configuration);
            }
        }
    }

    public bool MarkAsRead
    {
        get => _markAsRead;
        set
        {
            if (SetProperty(ref _markAsRead, value) && !_isSyncingFromModel)
            {
                _coordinator.Configuration.Rules.MarkAsRead = value;
                _ = _coordinator.Recipients.SaveRulesAsync(_coordinator.Configuration);
            }
        }
    }

    public bool OnlyStandardMailClass43
    {
        get => _onlyStandardMailClass43;
        set
        {
            if (SetProperty(ref _onlyStandardMailClass43, value) && !_isSyncingFromModel)
            {
                _coordinator.Configuration.Rules.OnlyStandardMailClass43 = value;
                _ = _coordinator.Recipients.SaveRulesAsync(_coordinator.Configuration);
            }
        }
    }

    public bool SkipAlreadyForwarded
    {
        get => _skipAlreadyForwarded;
        set
        {
            if (SetProperty(ref _skipAlreadyForwarded, value) && !_isSyncingFromModel)
            {
                _coordinator.Configuration.Rules.SkipAlreadyForwarded = value;
                _ = _coordinator.Recipients.SaveRulesAsync(_coordinator.Configuration);
            }
        }
    }

    public bool AutoPromptArchivesOnScan
    {
        get => _autoPromptArchivesOnScan;
        set
        {
            if (SetProperty(ref _autoPromptArchivesOnScan, value) && !_isSyncingFromModel)
            {
                _coordinator.Configuration.Rules.AutoPromptArchivesOnScan = value;
                _ = _coordinator.Recipients.SaveRulesAsync(_coordinator.Configuration);
            }
        }
    }

    public int PollingIntervalSec
    {
        get => _pollingIntervalSec;
        set
        {
            int clamped = ForwardingRules.ClampPollingInterval(value);
            if (SetProperty(ref _pollingIntervalSec, clamped) && !_isSyncingFromModel)
            {
                _coordinator.Configuration.Rules.PollingIntervalSec = clamped;
                _ = _coordinator.Recipients.SaveRulesAsync(_coordinator.Configuration);
            }
        }
    }

    public string RecipientsSummary =>
        $"{Recipients.Count(static r => r.Enabled)} adresse(s) active(s) sur {Recipients.Count}";

    public bool HasNoRecipients => Recipients.Count == 0;
    public bool HasNoExcludedDomains => ExcludedDomains.Count == 0;

    public string StartupStatusBadge => IsUpdatingStartup
        ? "Application en cours..."
        : LaunchAtStartup
            ? "Activé au démarrage (0 admin)"
            : "Désactivé";

    /// <summary>
    /// Synchronise toutes les propriétés et listes depuis l'état courant du coordinateur.
    /// </summary>
    public void Refresh()
    {
        _isSyncingFromModel = true;
        try
        {
            Recipients.Clear();
            foreach (RecipientConfig recipient in _coordinator.Configuration.Recipients)
            {
                Recipients.Add(recipient);
            }

            ExcludedDomains.Clear();
            foreach (string domain in _coordinator.Configuration.Rules.ExcludedDomains)
            {
                ExcludedDomains.Add(domain);
            }

            SourceMailboxes.Clear();
            foreach (OutlookStore store in _coordinator.GetActiveSourceMailboxes())
            {
                bool monitored = _coordinator.Configuration.Rules.IsStoreMonitored(store.Id);
                SourceMailboxes.Add(new SourceMailboxItemViewModel(
                    store,
                    monitored,
                    (storeId, enabled) => _ = _coordinator.SetSourceMailboxMonitoredAsync(storeId, enabled)));
            }

            DetectedOutlookAccounts.Clear();
            foreach (OutlookAccount acc in _coordinator.Accounts)
            {
                DetectedOutlookAccounts.Add(acc);
            }

            SenderRelayConfig sender = _coordinator.Configuration.SenderRelay;
            HasSavedSmtpPassword = !string.IsNullOrWhiteSpace(sender.SmtpPasswordProtected);
            HasSavedOAuthClientSecret = !string.IsNullOrWhiteSpace(sender.OAuthClientSecretProtected);
            _oauthConnectedEmail = sender.OAuthConnectedEmail;
            _oauthConnectedProvider = sender.OAuthProvider;
            IsOAuthConnected = sender.IsOAuthConnected;

            if (!_isEditingSenderDraft)
            {
                SetProperty(ref _senderRelayMode, sender.Mode, nameof(SenderRelayMode));
                SetProperty(ref _outlookSenderEmailInput, sender.OutlookAccountEmail, nameof(OutlookSenderEmailInput));

                SetProperty(ref _selectedOAuthProvider, sender.OAuthProvider, nameof(SelectedOAuthProvider));
                string effectiveClientId = !string.IsNullOrWhiteSpace(sender.OAuthClientId)
                    ? sender.OAuthClientId
                    : (sender.OAuthProvider == OAuthMailProvider.Microsoft ? _oauthDefaults.MicrosoftClientId : _oauthDefaults.GoogleClientId);
                string effectiveTenant = !string.IsNullOrWhiteSpace(sender.OAuthTenantId)
                    ? sender.OAuthTenantId
                    : (string.IsNullOrWhiteSpace(_oauthDefaults.MicrosoftTenantId) ? "common" : _oauthDefaults.MicrosoftTenantId);

                SetProperty(ref _oauthClientIdInput, effectiveClientId, nameof(OAuthClientIdInput));
                SetProperty(ref _oauthTenantIdInput, effectiveTenant, nameof(OAuthTenantIdInput));
                SetProperty(ref _oauthLoginHintInput, sender.OAuthConnectedEmail, nameof(OAuthLoginHintInput));
                SetProperty(ref _isOAuthAdvancedExpanded, string.IsNullOrWhiteSpace(effectiveClientId), nameof(IsOAuthAdvancedExpanded));

                SetProperty(ref _smtpFromEmail, sender.SmtpFromEmail, nameof(SmtpFromEmail));
                SetProperty(ref _smtpDisplayName, sender.SmtpDisplayName, nameof(SmtpDisplayName));
                SetProperty(ref _smtpHost, sender.SmtpHost, nameof(SmtpHost));
                SetProperty(ref _smtpPort, sender.SmtpPort is >= 1 and <= 65535 ? sender.SmtpPort : 587, nameof(SmtpPort));
                SetProperty(ref _smtpUseSsl, sender.SmtpUseSsl, nameof(SmtpUseSsl));
                SetProperty(ref _smtpUsername, sender.SmtpUsername, nameof(SmtpUsername));
                ApplySmtpPresetFromEmail(sender.SmtpFromEmail, updateHostFields: false);

                OutlookAccount? matchedAccount = DetectedOutlookAccounts.FirstOrDefault(
                    a => string.Equals(a.SmtpAddress, sender.OutlookAccountEmail, StringComparison.OrdinalIgnoreCase));
                SetProperty(ref _selectedDetectedOutlookAccount, matchedAccount, nameof(SelectedDetectedOutlookAccount));
            }

            ForwardingRules rules = _coordinator.Configuration.Rules;
            SetProperty(ref _launchAtStartup, rules.LaunchAtStartup, nameof(LaunchAtStartup));
            SetProperty(ref _startMinimizedToTray, rules.StartMinimizedToTray, nameof(StartMinimizedToTray));
            SetProperty(ref _startupStrategy, rules.StartupStrategy, nameof(StartupStrategy));
            SetProperty(ref _autoStartListenerOnLaunch, rules.AutoStartListenerOnLaunch, nameof(AutoStartListenerOnLaunch));
            SetProperty(ref _markAsRead, rules.MarkAsRead, nameof(MarkAsRead));
            SetProperty(ref _onlyStandardMailClass43, rules.OnlyStandardMailClass43, nameof(OnlyStandardMailClass43));
            SetProperty(ref _skipAlreadyForwarded, rules.SkipAlreadyForwarded, nameof(SkipAlreadyForwarded));
            SetProperty(ref _autoPromptArchivesOnScan, rules.AutoPromptArchivesOnScan, nameof(AutoPromptArchivesOnScan));
            SetProperty(ref _pollingIntervalSec, rules.PollingIntervalSec, nameof(PollingIntervalSec));
        }
        finally
        {
            _isSyncingFromModel = false;
        }

        OnPropertyChanged(nameof(RecipientsSummary));
        OnPropertyChanged(nameof(HasNoRecipients));
        OnPropertyChanged(nameof(HasNoExcludedDomains));
        OnPropertyChanged(nameof(HasNoSourceMailboxes));
        OnPropertyChanged(nameof(SourceMailboxesSummary));
        OnPropertyChanged(nameof(HasDetectedOutlookAccounts));
        OnPropertyChanged(nameof(IsAutoSenderMode));
        OnPropertyChanged(nameof(IsSpecificOutlookSenderMode));
        OnPropertyChanged(nameof(IsOAuthBrowserSenderMode));
        OnPropertyChanged(nameof(IsExternalSmtpSenderMode));
        OnPropertyChanged(nameof(IsOAuthMicrosoftProvider));
        OnPropertyChanged(nameof(IsOAuthGoogleProvider));
        OnPropertyChanged(nameof(OAuthSetupInstructions));
        OnPropertyChanged(nameof(OAuthPortalButtonLabel));
        OnPropertyChanged(nameof(OAuthConnectedSummary));
        OnPropertyChanged(nameof(CanActivateExistingOAuth));
        OnPropertyChanged(nameof(SenderRelayStatusBadge));
        OnPropertyChanged(nameof(StartupStatusBadge));
    }

    public async Task ApplyWindowsStartupAsync(bool enabled, bool minimized, StartupRegistrationStrategy strategy)
    {
        IsUpdatingStartup = true;
        try
        {
            OperationResult result = await _coordinator.Recipients
                .UpdateWindowsStartupAsync(_coordinator.Configuration, enabled, minimized, strategy);

            _raiseNotice(result.Message);
            Refresh();
        }
        finally
        {
            IsUpdatingStartup = false;
        }
    }

    private void ApplyOAuthDefaultsForSelectedProviderIfNeeded()
    {
        SenderRelayConfig saved = _coordinator.Configuration.SenderRelay;
        if (saved.OAuthProvider == _selectedOAuthProvider && !string.IsNullOrWhiteSpace(saved.OAuthClientId))
        {
            OAuthClientIdInput = saved.OAuthClientId;
            OAuthTenantIdInput = string.IsNullOrWhiteSpace(saved.OAuthTenantId) ? "common" : saved.OAuthTenantId;
            IsOAuthAdvancedExpanded = false;
            return;
        }

        string bundledId = _selectedOAuthProvider == OAuthMailProvider.Microsoft
            ? _oauthDefaults.MicrosoftClientId
            : _oauthDefaults.GoogleClientId;

        if (!string.IsNullOrWhiteSpace(bundledId))
        {
            OAuthClientIdInput = bundledId;
            if (_selectedOAuthProvider == OAuthMailProvider.Microsoft)
            {
                OAuthTenantIdInput = string.IsNullOrWhiteSpace(_oauthDefaults.MicrosoftTenantId) ? "common" : _oauthDefaults.MicrosoftTenantId;
            }
            IsOAuthAdvancedExpanded = false;
        }
        else if (string.IsNullOrWhiteSpace(_oauthClientIdInput))
        {
            IsOAuthAdvancedExpanded = true;
        }
    }

    private void ApplySmtpPresetFromEmail(string? email, bool updateHostFields)
    {
        SmtpProviderPreset? preset = SenderRelayConfig.TrySuggestSmtpPreset(email);
        if (preset is not null)
        {
            if (updateHostFields)
            {
                SmtpHost = preset.Host;
                SmtpPort = preset.Port;
                SmtpUseSsl = preset.UseSsl;
            }

            SmtpPresetHint = $"Configuration automatique prête : {preset.ProviderName} ({preset.Host}:{preset.Port} · TLS). Aucun réglage serveur requis.";
            _smtpProviderName = preset.ProviderName;
            _smtpRecommendedOAuthProvider = preset.RecommendedOAuthProvider;
            _smtpAppPasswordHelpUrl = preset.AppPasswordHelpUrl;
            SmtpAppPasswordInstructions = preset.AppPasswordInstructions;
            IsSmtpAdvancedExpanded = false;
        }
        else
        {
            SmtpPresetHint = null;
            _smtpProviderName = null;
            _smtpRecommendedOAuthProvider = null;
            _smtpAppPasswordHelpUrl = null;
            SmtpAppPasswordInstructions = null;
            // Ouvre automatiquement la section serveur uniquement lorsqu'un domaine inconnu / privé est saisi.
            if (!string.IsNullOrWhiteSpace(email) && email.Contains('@', StringComparison.Ordinal))
            {
                IsSmtpAdvancedExpanded = true;
            }
        }

        OnPropertyChanged(nameof(HasRecommendedOAuthSwitch));
        OnPropertyChanged(nameof(RecommendedOAuthSwitchLabel));
        OnPropertyChanged(nameof(HasAppPasswordHelpUrl));
        OnPropertyChanged(nameof(AppPasswordHelpButtonLabel));
    }

    private async Task ExecuteRefreshMailboxesAsync()
    {
        IsRefreshingMailboxes = true;
        try
        {
            await _coordinator.ScanMailboxesAsync();
        }
        finally
        {
            IsRefreshingMailboxes = false;
            Refresh();
        }
    }

    private SenderRelayConfig BuildSenderRelayDraft()
    {
        SenderRelayConfig current = _coordinator.Configuration.SenderRelay;
        return new SenderRelayConfig
        {
            Mode = _senderRelayMode,
            OutlookAccountEmail = _outlookSenderEmailInput.Trim(),
            OAuthProvider = _selectedOAuthProvider,
            OAuthClientId = _oauthClientIdInput.Trim(),
            OAuthClientSecretProtected = current.OAuthClientSecretProtected,
            OAuthTenantId = string.IsNullOrWhiteSpace(_oauthTenantIdInput) ? "common" : _oauthTenantIdInput.Trim(),
            OAuthConnectedEmail = current.OAuthConnectedEmail,
            OAuthConnectedName = current.OAuthConnectedName,
            OAuthAccessTokenProtected = current.OAuthAccessTokenProtected,
            OAuthRefreshTokenProtected = current.OAuthRefreshTokenProtected,
            OAuthTokenExpiresAt = current.OAuthTokenExpiresAt,
            SmtpFromEmail = _smtpFromEmail.Trim(),
            SmtpDisplayName = _smtpDisplayName.Trim(),
            SmtpHost = _smtpHost.Trim(),
            SmtpPort = _smtpPort,
            SmtpUseSsl = _smtpUseSsl,
            SmtpUsername = _smtpUsername.Trim(),
            SmtpPasswordProtected = current.SmtpPasswordProtected
        };
    }

    private async Task ExecuteSaveSenderRelayAsync()
    {
        SenderFeedback = null;
        SenderRelayConfig draft = BuildSenderRelayDraft();
        OperationResult res = await _coordinator.SaveSenderRelayConfigAsync(
            draft,
            string.IsNullOrEmpty(_smtpPasswordInput) ? null : _smtpPasswordInput);

        SenderFeedback = res.Message;
        if (res.Ok)
        {
            _isEditingSenderDraft = false;
        }
        Refresh();
    }

    private async Task ExecuteTestSmtpAsync()
    {
        IsTestingSmtp = true;
        SenderFeedback = null;
        try
        {
            SenderRelayConfig draft = BuildSenderRelayDraft();
            OperationResult res = await _coordinator.TestExternalSmtpAsync(
                draft,
                string.IsNullOrEmpty(_smtpPasswordInput) ? null : _smtpPasswordInput);
            SenderFeedback = res.Message;
        }
        finally
        {
            IsTestingSmtp = false;
        }
    }

    private async Task ExecuteConnectOAuthBrowserAsync()
    {
        SenderFeedback = null;

        // Si le Client ID est vide et aucun fichier oauth-defaults.json ne le fournit, déplie la section de réglage.
        string effectiveClientId = _oauthClientIdInput.Trim();
        if (string.IsNullOrWhiteSpace(effectiveClientId))
        {
            string bundled = _selectedOAuthProvider == OAuthMailProvider.Microsoft
                ? _oauthDefaults.MicrosoftClientId
                : _oauthDefaults.GoogleClientId;
            if (string.IsNullOrWhiteSpace(bundled))
            {
                IsOAuthAdvancedExpanded = true;
                SenderFeedback = _selectedOAuthProvider == OAuthMailProvider.Microsoft
                    ? "Renseignez votre Client ID Microsoft Entra ID ci-dessous (ou placez oauth-defaults.json à côté de l'application)."
                    : "Renseignez votre Client ID et Client Secret Google Cloud OAuth ci-dessous (ou placez oauth-defaults.json à côté de l'application).";
                return;
            }

            effectiveClientId = bundled;
        }

        _oauthConnectCts?.Cancel();
        _oauthConnectCts?.Dispose();
        _oauthConnectCts = new CancellationTokenSource();

        IsConnectingOAuth = true;
        SenderFeedback = "Navigateur ouvert : connectez-vous et validez la double authentification (2FA), puis revenez ici.";
        try
        {
            OAuthSignInResult result = await _coordinator.ConnectOAuthBrowserSenderAsync(
                _selectedOAuthProvider,
                effectiveClientId,
                string.IsNullOrWhiteSpace(_oauthClientSecretInput) ? null : _oauthClientSecretInput,
                _oauthTenantIdInput,
                string.IsNullOrWhiteSpace(_oauthLoginHintInput) ? null : _oauthLoginHintInput,
                _oauthConnectCts.Token);

            SenderFeedback = result.Message;
            if (result.Ok)
            {
                _isEditingSenderDraft = false;
                IsOAuthAdvancedExpanded = false;
            }
        }
        finally
        {
            IsConnectingOAuth = false;
            _oauthConnectCts?.Dispose();
            _oauthConnectCts = null;
            Refresh();
        }
    }

    private void ExecuteCancelOAuthConnect()
    {
        _oauthConnectCts?.Cancel();
    }

    private async Task ExecuteDisconnectOAuthAsync()
    {
        SenderFeedback = null;
        OperationResult res = await _coordinator.DisconnectOAuthSenderAsync();
        SenderFeedback = res.Message;
        _isEditingSenderDraft = false;
        Refresh();
    }

    private async Task ExecuteTestOAuthAsync()
    {
        IsTestingOAuth = true;
        SenderFeedback = null;
        try
        {
            OperationResult res = await _coordinator.TestOAuthSenderAsync();
            SenderFeedback = res.Message;
        }
        finally
        {
            IsTestingOAuth = false;
        }
    }

    private void ExecuteCopyOAuthRedirectUri()
    {
        try
        {
            System.Windows.Clipboard.SetText(OAuthRedirectUriDisplay);
            _raiseNotice($"URI de redirection copiée : {OAuthRedirectUriDisplay}");
        }
        catch (Exception ex)
        {
            _raiseNotice($"Impossible de copier dans le presse-papiers : {ex.Message}");
        }
    }

    private void ExecuteOpenOAuthPortal()
    {
        string url = IsOAuthMicrosoftProvider
            ? "https://portal.azure.com/#view/Microsoft_AAD_RegisteredApps/ApplicationsListBlade"
            : "https://console.cloud.google.com/apis/credentials";
        TryOpenExternalUrl(url);
    }

    private void ExecuteSwitchToRecommendedOAuth()
    {
        if (!_smtpRecommendedOAuthProvider.HasValue)
        {
            return;
        }

        OAuthMailProvider targetProvider = _smtpRecommendedOAuthProvider.Value;
        string emailHint = _smtpFromEmail.Trim();

        SenderRelayMode = SenderRelayMode.OAuthBrowserAccount;
        SelectedOAuthProvider = targetProvider;
        if (!string.IsNullOrWhiteSpace(emailHint))
        {
            OAuthLoginHintInput = emailHint;
        }

        SenderFeedback = "Mode navigateur (2FA) prêt : cliquez sur « Connecter le compte dans le navigateur ».";
    }

    private void ExecuteSwitchToOutlookAccountMode()
    {
        string emailHint = _smtpFromEmail.Trim();
        SenderRelayMode = SenderRelayMode.SpecificOutlookAccount;
        if (!string.IsNullOrWhiteSpace(emailHint))
        {
            OutlookAccount? matched = DetectedOutlookAccounts.FirstOrDefault(
                a => string.Equals(a.SmtpAddress, emailHint, StringComparison.OrdinalIgnoreCase));
            if (matched is not null)
            {
                SelectedDetectedOutlookAccount = matched;
            }
            else
            {
                OutlookSenderEmailInput = emailHint;
            }
        }

        SenderFeedback = "Si ce compte est déjà dans Outlook Classic, sélectionnez-le dans la liste ci-dessus (ou cliquez sur Actualiser après l'avoir ajouté dans Fichier → Ajouter un compte).";
    }

    private void ExecuteOpenAppPasswordHelp()
    {
        if (!string.IsNullOrWhiteSpace(_smtpAppPasswordHelpUrl))
        {
            TryOpenExternalUrl(_smtpAppPasswordHelpUrl);
        }
    }

    private void TryOpenExternalUrl(string url)
    {
        try
        {
            Process.Start(new ProcessStartInfo(url) { UseShellExecute = true });
        }
        catch (Exception ex)
        {
            _raiseNotice($"Impossible d'ouvrir le navigateur : {ex.Message}");
        }
    }

    private async Task ExecuteAddRecipientsAsync()
    {
        FormError = null;
        (EmailBatchValidationResult validation, IReadOnlyList<RecipientConfig> added) =
            await _coordinator.Recipients.AddRecipientsBatchAsync(_coordinator.Configuration, _emailInput, _labelInput);

        if (!validation.IsSuccess)
        {
            FormError = validation.ErrorMessage;
            return;
        }

        EmailInput = string.Empty;
        LabelInput = string.Empty;
        Refresh();
        _raiseNotice($"{added.Count} destinataire(s) ajouté(s).");
    }

    private async Task ExecuteAddExcludedDomainAsync()
    {
        OperationResult result = await _coordinator.Recipients
            .AddExcludedDomainAsync(_coordinator.Configuration, _domainInput);

        if (result.Ok)
        {
            DomainInput = string.Empty;
            Refresh();
        }

        _raiseNotice(result.Message);
    }
}
