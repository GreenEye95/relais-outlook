// Importation du répartiteur WPF (Dispatcher) et de DispatcherTimer pour les mises à jour UI sûres.
using System.Windows;
using System.Windows.Threading;
// Importation des interfaces, modèles et cas d'usage applicatifs.
using RelaisOutlook.Application.Interfaces;
using RelaisOutlook.Application.Models;
using RelaisOutlook.Application.UseCases;
// Importation des primitives MVVM.
using RelaisOutlook.Desktop.Presentation.Mvvm;
// Importation des constantes, entités et énumérations du domaine.
using RelaisOutlook.Domain.Constants;
using RelaisOutlook.Domain.Entities;
using RelaisOutlook.Domain.Enums;

// Déclaration de l'espace de noms dédié aux ViewModels WPF.
namespace RelaisOutlook.Desktop.Presentation.ViewModels;

/// <summary>
/// ViewModel racine de la fenêtre principale coordonnant la navigation entre les 5 vues,
/// la barre supérieure d'écoute NewMailEx, le thème Clair/Sombre, le bandeau de notification
/// et l'ouverture de la modale de redirection des archives.
/// </summary>
public sealed class MainViewModel : ObservableObject, IDisposable
{
    // Dépendances principales injectées par la racine de composition (App.xaml.cs).
    private readonly RelaisOutlookCoordinator _coordinator;
    private readonly Action<bool> _applyThemeAction;
    private readonly Action<bool> _updateTrayStatusAction;
    private readonly Action<string> _showTrayNotificationAction;

    // Minuterie WPF gérant l'effacement automatique du bandeau de notification.
    private readonly DispatcherTimer _noticeTimer;

    // Section actuellement affichée dans la zone principale.
    private NavigationSection _activeSection = NavigationSection.Transfers;

    // Message courant du bandeau de notification (null lorsqu'aucune notification n'est visible).
    private string? _noticeMessage;

    // Indique si l'instance a déjà été libérée.
    private bool _disposed;

    // Sous-ViewModels dédiés à chacune des 6 sections de l'application.
    public RecentTransfersViewModel RecentTransfers { get; }
    public RecipientsViewModel Recipients { get; }
    public MailboxesViewModel Mailboxes { get; }
    public ArchivesViewModel Archives { get; }
    public DesktopDeployViewModel DesktopDeploy { get; }
    public DocumentationViewModel Documentation { get; }

    // Commandes globales de la barre latérale et de la barre supérieure.
    public RelayCommand SelectSectionCommand { get; }
    public AsyncRelayCommand ToggleListenerCommand { get; }
    public AsyncRelayCommand ToggleDarkModeCommand { get; }
    public RelayCommand DismissNoticeCommand { get; }

    /// <summary>
    /// Événement émis lorsque la fenêtre principale doit ouvrir la boîte de dialogue modale de redirection d'archives.
    /// </summary>
    public event EventHandler<ArchiveRedirectDialogViewModel>? ArchiveRedirectDialogRequested;

    /// <summary>
    /// Initialise le ViewModel principal et tous ses sous-ViewModels.
    /// </summary>
    public MainViewModel(
        RelaisOutlookCoordinator coordinator,
        IScriptExportService exportService,
        Action<bool> applyThemeAction,
        Action<bool> updateTrayStatusAction,
        Action<string> showTrayNotificationAction)
    {
        _coordinator = coordinator ?? throw new ArgumentNullException(nameof(coordinator));
        _applyThemeAction = applyThemeAction ?? throw new ArgumentNullException(nameof(applyThemeAction));
        _updateTrayStatusAction = updateTrayStatusAction ?? throw new ArgumentNullException(nameof(updateTrayStatusAction));
        _showTrayNotificationAction = showTrayNotificationAction ?? throw new ArgumentNullException(nameof(showTrayNotificationAction));

        // Configure la minuterie d'auto-fermeture des notifications (4,5 secondes).
        _noticeTimer = new DispatcherTimer
        {
            Interval = TimeSpan.FromMilliseconds(OutlookConstants.NoticeDisplayDurationMs)
        };
        _noticeTimer.Tick += (_, _) =>
        {
            _noticeTimer.Stop();
            NoticeMessage = null;
        };

        // Instancie les 6 sous-ViewModels en respectant le principe de responsabilité unique (SRP).
        RecentTransfers = new RecentTransfersViewModel(_coordinator);
        Recipients = new RecipientsViewModel(_coordinator, ShowNotice);
        Mailboxes = new MailboxesViewModel(_coordinator);
        Archives = new ArchivesViewModel(_coordinator, OpenArchiveRedirectDialog);
        DesktopDeploy = new DesktopDeployViewModel(_coordinator, exportService, Recipients, ShowNotice);
        Documentation = new DocumentationViewModel(section => ActiveSection = section, ShowNotice);

        // Commande de navigation entre les 5 sections.
        SelectSectionCommand = new RelayCommand(param =>
        {
            if (param is NavigationSection section)
            {
                ActiveSection = section;
            }
            else if (param is string name && Enum.TryParse(name, ignoreCase: true, out NavigationSection parsed))
            {
                ActiveSection = parsed;
            }
        });

        // Commande principale Démarrer / Arrêter l'écoute NewMailEx.
        ToggleListenerCommand = new AsyncRelayCommand(ExecuteToggleListenerAsync, () => IsListening || CanStartListener);

        // Commande basculant le thème Clair / Sombre avec persistance.
        ToggleDarkModeCommand = new AsyncRelayCommand(ExecuteToggleDarkModeAsync);

        // Commande fermant manuellement le bandeau de notification.
        DismissNoticeCommand = new RelayCommand(() =>
        {
            _noticeTimer.Stop();
            NoticeMessage = null;
        });

        // S'abonne aux événements du coordinateur en garantissant le retour sur le thread UI WPF.
        _coordinator.StateChanged += (_, _) => RunOnUiThread(RefreshAllViews);
        _coordinator.NoticeRaised += (_, msg) => RunOnUiThread(() => ShowNotice(msg));
        _coordinator.BatchProgressChanged += (_, progress) => RunOnUiThread(() => Archives.UpdateBatchProgress(progress));
        _coordinator.ArchiveRedirectPromptRequested += (_, ids) => RunOnUiThread(() =>
        {
            ActiveSection = NavigationSection.Archives;
            OpenArchiveRedirectDialog(ids);
        });
    }

    // Section actuellement affichée.
    public NavigationSection ActiveSection
    {
        get => _activeSection;
        set
        {
            if (SetProperty(ref _activeSection, value))
            {
                OnPropertyChanged(nameof(ActiveSectionBreadcrumb));
            }
        }
    }

    // Libellé du fil d'Ariane dans la barre supérieure.
    public string ActiveSectionBreadcrumb => _activeSection switch
    {
        NavigationSection.Transfers => "Transferts récents",
        NavigationSection.Recipients => "Redirections et règles",
        NavigationSection.Mailboxes => "Boîtes Outlook locales",
        NavigationSection.Archives => "Archives et fichiers .pst",
        NavigationSection.Desktop => "Déploiement Windows 10 et 11",
        NavigationSection.Documentation => "Guide et documentation",
        _ => "Transferts récents"
    };

    // Message du bandeau d'information global.
    public string? NoticeMessage
    {
        get => _noticeMessage;
        private set => SetProperty(ref _noticeMessage, value);
    }

    // Indicateurs globaux liés à la barre latérale et à la barre supérieure.
    public bool IsListening => _coordinator.IsListening;
    public bool CanStartListener => _coordinator.GetActiveRecipientEmails().Count > 0;
    public string ListenerStatusText => IsListening ? "Active" : "En veille";
    public string ListenerToggleButtonLabel => IsListening ? "Arrêter l'écoute" : "Démarrer l'écoute";
    public string ListenerToggleTooltip => IsListening
        ? "Arrêter l'écoute temps réel NewMailEx"
        : CanStartListener
            ? "Démarrer l'écoute temps réel des nouveaux emails Outlook"
            : "Ajoutez et activez au moins une adresse dans Redirections & Règles pour démarrer l'écoute.";
    public bool DarkMode => _coordinator.Configuration.DarkMode;
    public string ThemeToggleButtonLabel => DarkMode ? "Passer en thème clair" : "Passer en thème sombre";
    public int TransferredCount => _coordinator.Emails.Count(static e => e.Status == EmailTransferStatus.Forwarded);
    public int ActiveRecipientsCount => _coordinator.GetActiveRecipientEmails().Count;
    public int PendingArchivesCount => _coordinator.Emails.Count(static e => e.IsArchive && e.Status == EmailTransferStatus.Pending);
    public bool HasPendingArchives => PendingArchivesCount > 0;

    public string ConnectionModeLabel => _coordinator.EnvironmentInfo.Mode switch
    {
        ConnectionMode.NativeWindowsCom => "Outlook COM natif",
        ConnectionMode.LocalAgentHttp => "Agent Windows connecté",
        _ => "Outlook non connecté"
    };

    /// <summary>
    /// Démarre l'initialisation asynchrone du coordinateur et applique le thème enregistré.
    /// </summary>
    public async Task InitializeAsync()
    {
        await _coordinator.InitializeAsync();
        _applyThemeAction(_coordinator.Configuration.DarkMode);
        RefreshAllViews();
    }

    /// <summary>
    /// Exécute le lot d'archives validé par l'utilisateur dans la boîte de dialogue modale.
    /// </summary>
    public async Task ConfirmArchiveRedirectAsync(BatchForwardOptions options)
    {
        await _coordinator.ExecuteArchiveBatchAsync(options);
    }

    /// <summary>
    /// Bascule l'état de l'écoute NewMailEx depuis la barre supérieure ou le menu System Tray.
    /// </summary>
    public async Task ExecuteToggleListenerAsync()
    {
        if (_coordinator.IsListening)
        {
            await _coordinator.StopListenerAsync();
            return;
        }

        if (_coordinator.GetActiveRecipientEmails().Count == 0)
        {
            ShowNotice("Ajoutez et activez au moins une adresse de redirection.");
            ActiveSection = NavigationSection.Recipients;
            return;
        }

        await _coordinator.StartListenerAsync();
    }

    /// <summary>
    /// Bascule le thème Clair / Sombre, l'applique immédiatement en WPF et le persiste sur disque.
    /// </summary>
    private async Task ExecuteToggleDarkModeAsync()
    {
        bool nextDarkMode = !_coordinator.Configuration.DarkMode;
        _applyThemeAction(nextDarkMode);
        await _coordinator.SetDarkModeAsync(nextDarkMode);
    }

    /// <summary>
    /// Prépare et demande l'ouverture de la modale de confirmation de redirection d'archives.
    /// </summary>
    private void OpenArchiveRedirectDialog(IReadOnlyList<string> entryIds)
    {
        HashSet<string> idSet = new(entryIds, StringComparer.Ordinal);
        List<OutlookEmail> candidates = _coordinator.Emails.Where(e => idSet.Contains(e.EntryId)).ToList();
        List<RecipientConfig> activeRecipients = _coordinator.Configuration.Recipients.Where(static r => r.Enabled).ToList();

        ArchiveRedirectDialogViewModel dialogVm = new(
            candidates,
            activeRecipients,
            _coordinator.Configuration.Rules.MarkAsRead,
            _coordinator.Configuration.Rules.SkipAlreadyForwarded);

        ArchiveRedirectDialogRequested?.Invoke(this, dialogVm);
    }

    /// <summary>
    /// Affiche une notification bandeau et relaie une bulle System Tray si la fenêtre principale est masquée.
    /// </summary>
    private void ShowNotice(string message)
    {
        NoticeMessage = message;
        _noticeTimer.Stop();
        _noticeTimer.Start();
        _showTrayNotificationAction(message);
    }

    /// <summary>
    /// Synchronise toutes les vues, compteurs de navigation et l'icône System Tray.
    /// </summary>
    private void RefreshAllViews()
    {
        RecentTransfers.Refresh();
        Recipients.Refresh();
        Mailboxes.Refresh();
        Archives.Refresh();
        DesktopDeploy.Refresh();

        OnPropertyChanged(nameof(IsListening));
        OnPropertyChanged(nameof(CanStartListener));
        OnPropertyChanged(nameof(ListenerStatusText));
        OnPropertyChanged(nameof(ListenerToggleButtonLabel));
        OnPropertyChanged(nameof(ListenerToggleTooltip));
        OnPropertyChanged(nameof(DarkMode));
        OnPropertyChanged(nameof(ThemeToggleButtonLabel));
        OnPropertyChanged(nameof(TransferredCount));
        OnPropertyChanged(nameof(ActiveRecipientsCount));
        OnPropertyChanged(nameof(PendingArchivesCount));
        OnPropertyChanged(nameof(HasPendingArchives));
        OnPropertyChanged(nameof(ConnectionModeLabel));

        ToggleListenerCommand.NotifyCanExecuteChanged();
        _updateTrayStatusAction(IsListening);
    }

    /// <summary>
    /// Garantit que toute mise à jour de propriété liée en XAML s'exécute sur le thread UI WPF.
    /// </summary>
    private static void RunOnUiThread(Action action)
    {
        Dispatcher? dispatcher = System.Windows.Application.Current?.Dispatcher;
        if (dispatcher is null || dispatcher.CheckAccess())
        {
            action();
        }
        else
        {
            dispatcher.Invoke(action);
        }
    }

    /// <summary>
    /// Arrête les minuteries WPF lors de la fermeture de l'application.
    /// </summary>
    public void Dispose()
    {
        if (_disposed)
        {
            return;
        }

        _noticeTimer.Stop();
        _disposed = true;
    }
}
