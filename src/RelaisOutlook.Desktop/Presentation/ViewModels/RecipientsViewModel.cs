// Importation des collections observables WPF.
using System.Collections.ObjectModel;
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
/// ViewModel de la vue "Redirections & Règles" : ajout/suppression/activation des destinataires,
/// démarrage Windows 10/11 sans droits administrateur, règles MAPI et exclusions de domaines.
/// </summary>
public sealed class RecipientsViewModel : ObservableObject
{
    // Référence vers le coordinateur applicatif.
    private readonly RelaisOutlookCoordinator _coordinator;

    // Rappel permettant d'afficher un bandeau de notification global.
    private readonly Action<string> _raiseNotice;

    // Champs du formulaire d'ajout de destinataires.
    private string _emailInput = string.Empty;
    private string _labelInput = string.Empty;
    private string? _formError;

    // Champ du formulaire d'ajout de domaine exclu.
    private string _domainInput = string.Empty;

    // Indique qu'une modification du démarrage Windows est en cours.
    private bool _isUpdatingStartup;

    // Drapeau évitant les sauvegardes en boucle lors du rechargement depuis la configuration.
    private bool _isSyncingFromModel;

    // Copies locales liées aux cases à cocher et champs numériques de règles.
    private bool _launchAtStartup;
    private bool _startMinimizedToTray;
    private bool _autoStartListenerOnLaunch;
    private StartupRegistrationStrategy _startupStrategy;
    private bool _markAsRead;
    private bool _onlyStandardMailClass43;
    private bool _skipAlreadyForwarded;
    private bool _autoPromptArchivesOnScan;
    private int _pollingIntervalSec;

    // Collections observables liées aux listes XAML.
    public ObservableCollection<RecipientConfig> Recipients { get; } = new();
    public ObservableCollection<string> ExcludedDomains { get; } = new();

    // Options disponibles pour le démarrage utilisateur sans droits administrateur.
    public IReadOnlyList<StartupStrategyOption> StartupStrategyOptions { get; } = new[]
    {
        new StartupStrategyOption(StartupRegistrationStrategy.StartupFolderWithRegistryFallback, "Dossier Démarrage utilisateur + repli HKCU\\Run (Recommandé, 0 admin)"),
        new StartupStrategyOption(StartupRegistrationStrategy.UserStartupFolderOnly, "Dossier Démarrage utilisateur uniquement (si registre bloqué par GPO)"),
        new StartupStrategyOption(StartupRegistrationStrategy.CurrentUserRegistryRunOnly, "Clé registre utilisateur HKCU\\Run uniquement (0 admin)")
    };

    // Commandes exposées à la vue XAML.
    public AsyncRelayCommand AddRecipientsCommand { get; }
    public AsyncRelayCommand ToggleRecipientCommand { get; }
    public AsyncRelayCommand RemoveRecipientCommand { get; }
    public AsyncRelayCommand AddExcludedDomainCommand { get; }
    public AsyncRelayCommand RemoveExcludedDomainCommand { get; }

    /// <summary>
    /// Initialise le ViewModel de gestion des destinataires et des règles.
    /// </summary>
    public RecipientsViewModel(RelaisOutlookCoordinator coordinator, Action<string> raiseNotice)
    {
        // Enregistre les dépendances injectées.
        _coordinator = coordinator ?? throw new ArgumentNullException(nameof(coordinator));
        _raiseNotice = raiseNotice ?? throw new ArgumentNullException(nameof(raiseNotice));

        // Commande d'ajout groupé de destinataires.
        AddRecipientsCommand = new AsyncRelayCommand(ExecuteAddRecipientsAsync);

        // Commande d'activation / mise en pause d'un destinataire.
        ToggleRecipientCommand = new AsyncRelayCommand(async param =>
        {
            if (param is string id)
            {
                await _coordinator.Recipients.ToggleRecipientAsync(_coordinator.Configuration, id);
                Refresh();
            }
        });

        // Commande de suppression d'un destinataire.
        RemoveRecipientCommand = new AsyncRelayCommand(async param =>
        {
            if (param is string id)
            {
                await _coordinator.Recipients.RemoveRecipientAsync(_coordinator.Configuration, id);
                Refresh();
                _raiseNotice("Destinataire retiré.");
            }
        });

        // Commande d'ajout d'un domaine expéditeur exclu.
        AddExcludedDomainCommand = new AsyncRelayCommand(ExecuteAddExcludedDomainAsync);

        // Commande de suppression d'un domaine exclu.
        RemoveExcludedDomainCommand = new AsyncRelayCommand(async param =>
        {
            if (param is string domain)
            {
                await _coordinator.Recipients.RemoveExcludedDomainAsync(_coordinator.Configuration, domain);
                Refresh();
            }
        });
    }

    // Saisie d'une ou plusieurs adresses email.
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

    // Libellé facultatif du destinataire.
    public string LabelInput
    {
        get => _labelInput;
        set => SetProperty(ref _labelInput, value);
    }

    // Message d'erreur de validation affiché sous le formulaire.
    public string? FormError
    {
        get => _formError;
        set => SetProperty(ref _formError, value);
    }

    // Saisie d'un domaine expéditeur à exclure.
    public string DomainInput
    {
        get => _domainInput;
        set => SetProperty(ref _domainInput, value);
    }

    // Indique qu'une écriture système de démarrage Windows est en cours.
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

    // Option : lancer automatiquement Relais Outlook à l'ouverture de session Windows.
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

    // Option : démarrer discrètement dans le System Tray (--hidden).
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

    // Stratégie d'enregistrement sans admin (Dossier Startup ou HKCU\Run).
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

    // Option : démarrer automatiquement l'écoute NewMailEx au lancement.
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

    // Option MAPI : marquer le message d'origine comme lu.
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

    // Option MAPI : traiter uniquement les emails standard (Classe 43).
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

    // Option MAPI : ignorer les archives/.pst portant déjà la catégorie RelaisOutlookTransfere.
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

    // Option : proposer automatiquement la redirection après un scan d'archives ou montage .pst.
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

    // Intervalle de veille en secondes (5 à 600).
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

    // Compteur lisible de destinataires actifs.
    public string RecipientsSummary =>
        $"{Recipients.Count(static r => r.Enabled)} adresse(s) active(s) sur {Recipients.Count}";

    // Indique si la liste des destinataires est vide.
    public bool HasNoRecipients => Recipients.Count == 0;

    // Indique si aucun domaine exclu n'est configuré.
    public bool HasNoExcludedDomains => ExcludedDomains.Count == 0;

    // Libellé d'état du démarrage automatique Windows.
    public string StartupStatusBadge => IsUpdatingStartup
        ? "Application en cours..."
        : LaunchAtStartup
            ? "Activé au démarrage (0 admin)"
            : "Désactivé";

    /// <summary>
    /// Synchronise toutes les propriétés et listes depuis la configuration courante du coordinateur.
    /// </summary>
    public void Refresh()
    {
        // Active le garde anti-boucle pendant la lecture depuis le modèle.
        _isSyncingFromModel = true;
        try
        {
            // Recharge la liste observable des destinataires.
            Recipients.Clear();
            foreach (RecipientConfig recipient in _coordinator.Configuration.Recipients)
            {
                Recipients.Add(recipient);
            }

            // Recharge la liste observable des domaines exclus.
            ExcludedDomains.Clear();
            foreach (string domain in _coordinator.Configuration.Rules.ExcludedDomains)
            {
                ExcludedDomains.Add(domain);
            }

            // Synchronise les règles MAPI et Windows.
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

        // Met à jour les propriétés calculées.
        OnPropertyChanged(nameof(RecipientsSummary));
        OnPropertyChanged(nameof(HasNoRecipients));
        OnPropertyChanged(nameof(HasNoExcludedDomains));
        OnPropertyChanged(nameof(StartupStatusBadge));
    }

    /// <summary>
    /// Applique une modification du démarrage automatique Windows sans droits administrateur.
    /// </summary>
    public async Task ApplyWindowsStartupAsync(bool enabled, bool minimized, StartupRegistrationStrategy strategy)
    {
        IsUpdatingStartup = true;
        try
        {
            // Exécute la configuration sans admin via le service applicatif.
            OperationResult result = await _coordinator.Recipients
                .UpdateWindowsStartupAsync(_coordinator.Configuration, enabled, minimized, strategy);

            // Informe l'utilisateur du résultat exact.
            _raiseNotice(result.Message);
            Refresh();
        }
        finally
        {
            IsUpdatingStartup = false;
        }
    }

    /// <summary>
    /// Valide et ajoute la saisie d'adresses email du formulaire.
    /// </summary>
    private async Task ExecuteAddRecipientsAsync()
    {
        FormError = null;
        (EmailBatchValidationResult validation, IReadOnlyList<RecipientConfig> added) =
            await _coordinator.Recipients.AddRecipientsBatchAsync(_coordinator.Configuration, _emailInput, _labelInput);

        // Si invalide, affiche l'erreur précise sous le formulaire.
        if (!validation.IsSuccess)
        {
            FormError = validation.ErrorMessage;
            return;
        }

        // Réinitialise les champs de saisie et notifie l'ajout.
        EmailInput = string.Empty;
        LabelInput = string.Empty;
        Refresh();
        _raiseNotice($"{added.Count} destinataire(s) ajouté(s).");
    }

    /// <summary>
    /// Valide et ajoute un domaine expéditeur à exclure.
    /// </summary>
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
