// Importation des collections observables et culture française.
using System.Collections.ObjectModel;
using System.Globalization;
// Importation du coordinateur applicatif.
using RelaisOutlook.Application.UseCases;
// Importation des primitives MVVM.
using RelaisOutlook.Desktop.Presentation.Mvvm;
// Importation des entités et énumérations du domaine.
using RelaisOutlook.Domain.Entities;
using RelaisOutlook.Domain.Enums;

// Déclaration de l'espace de noms dédié aux ViewModels WPF.
namespace RelaisOutlook.Desktop.Presentation.ViewModels;

/// <summary>
/// Représente un magasin Outlook regroupant ses dossiers enfants dans l'explorateur de gauche,
/// avec contrôle direct d'activation du transfert automatique pour les boîtes mail actives.
/// </summary>
public sealed class StoreTreeItemViewModel : ObservableObject
{
    private readonly Action<string, bool> _onMonitoringChanged;
    private bool _isMonitored;

    // Modèle métier du magasin.
    public OutlookStore Store { get; }

    // Dossiers enfants appartenant à ce magasin.
    public List<OutlookFolder> Folders { get; }

    // Seules les boîtes mail actives (hors archives et .pst) peuvent activer le transfert automatique temps réel.
    public bool CanToggleMonitoring => Store.StoreKind == StoreKind.Primary;

    // Indique si le transfert automatique temps réel est activé sur cette boîte mail.
    public bool IsMonitored
    {
        get => _isMonitored;
        set
        {
            if (SetProperty(ref _isMonitored, value))
            {
                _onMonitoringChanged(Store.Id, value);
            }
        }
    }

    // Libellé lisible du type de magasin.
    public string KindLabel => Store.StoreKind switch
    {
        StoreKind.Primary => Store.IsDefault ? "Boîte principale" : "Boîte secondaire / partagée",
        StoreKind.Pst => "Archive locale .pst",
        _ => "Archive en ligne"
    };

    // Résumé compact affiché sous le nom du magasin.
    public string MetaSummary => Store.SizeMB > 0
        ? $"{KindLabel}  ·  {Store.TotalItems} éléments  ·  {Store.SizeMB / 1024d:0.0} Go"
        : $"{KindLabel}  ·  {Store.TotalItems} éléments";

    /// <summary>
    /// Initialise le groupe magasin + dossiers.
    /// </summary>
    public StoreTreeItemViewModel(
        OutlookStore store,
        List<OutlookFolder> folders,
        bool isMonitored,
        Action<string, bool> onMonitoringChanged)
    {
        Store = store;
        Folders = folders;
        _isMonitored = isMonitored;
        _onMonitoringChanged = onMonitoringChanged ?? throw new ArgumentNullException(nameof(onMonitoringChanged));
    }
}

/// <summary>
/// ViewModel de la vue "Boîtes Outlook" : explorateur maître-détail des magasins/dossiers,
/// recherche, filtre Tous/Non lus/Transférés et transfert unitaire.
/// </summary>
public sealed class MailboxesViewModel : ObservableObject
{
    // Culture française pour le formatage du dernier scan.
    private static readonly CultureInfo FrenchCulture = CultureInfo.GetCultureInfo("fr-FR");

    // Référence au coordinateur applicatif.
    private readonly RelaisOutlookCoordinator _coordinator;

    // Identifiant du dossier sélectionné ("all" pour tout afficher).
    private string _selectedFolderId = "all";

    // Terme de recherche libre.
    private string _searchQuery = string.Empty;

    // Filtre de statut actif ("all", "unread", "forwarded").
    private string _statusFilter = "all";

    // Indique qu'un scan MAPI est actuellement en cours.
    private bool _isScanning;

    // Collections observables exposées à la vue.
    public ObservableCollection<StoreTreeItemViewModel> StoreGroups { get; } = new();
    public ObservableCollection<EmailRowViewModel> VisibleEmails { get; } = new();

    // Commandes exposées à la vue XAML.
    public AsyncRelayCommand ScanMailboxesCommand { get; }
    public RelayCommand SelectFolderCommand { get; }
    public RelayCommand SetStatusFilterCommand { get; }
    public AsyncRelayCommand ForwardSingleEmailCommand { get; }

    /// <summary>
    /// Initialise le ViewModel de l'explorateur de boîtes Outlook.
    /// </summary>
    public MailboxesViewModel(RelaisOutlookCoordinator coordinator)
    {
        // Stocke la dépendance coordinateur.
        _coordinator = coordinator ?? throw new ArgumentNullException(nameof(coordinator));

        // Commande de scan complet MAPI des boîtes locales.
        ScanMailboxesCommand = new AsyncRelayCommand(ExecuteScanMailboxesAsync);

        // Commande de sélection d'un dossier dans l'arborescence de gauche ("all" ou Folder.Id).
        SelectFolderCommand = new RelayCommand(param =>
        {
            if (param is string folderId)
            {
                SelectedFolderId = folderId;
            }
        });

        // Commande de sélection de l'onglet filtre ("all", "unread", "forwarded").
        SetStatusFilterCommand = new RelayCommand(param =>
        {
            if (param is string status)
            {
                StatusFilter = status;
            }
        });

        // Commande de transfert manuel d'un email unique.
        ForwardSingleEmailCommand = new AsyncRelayCommand(
            async param =>
            {
                if (param is string entryId && !string.IsNullOrWhiteSpace(entryId))
                {
                    await _coordinator.ForwardSingleEmailAsync(entryId);
                }
            },
            _ => _coordinator.GetActiveRecipientEmails().Count > 0);
    }

    // Dossier sélectionné dans le panneau gauche.
    public string SelectedFolderId
    {
        get => _selectedFolderId;
        set
        {
            if (SetProperty(ref _selectedFolderId, value))
            {
                RefreshVisibleEmails();
            }
        }
    }

    // Texte de recherche libre dans le panneau droit.
    public string SearchQuery
    {
        get => _searchQuery;
        set
        {
            if (SetProperty(ref _searchQuery, value))
            {
                RefreshVisibleEmails();
            }
        }
    }

    // Filtre d'onglet statut ("all", "unread", "forwarded").
    public string StatusFilter
    {
        get => _statusFilter;
        set
        {
            if (SetProperty(ref _statusFilter, value))
            {
                RefreshVisibleEmails();
            }
        }
    }

    // Indicateur visuel de scan en cours.
    public bool IsScanning
    {
        get => _isScanning;
        private set
        {
            if (SetProperty(ref _isScanning, value))
            {
                OnPropertyChanged(nameof(ScanButtonLabel));
            }
        }
    }

    // Libellé dynamique du bouton de scan.
    public string ScanButtonLabel => IsScanning ? "Scan MAPI en cours..." : "Scanner Outlook";

    // Indique si la liste filtrée ne contient aucun message.
    public bool IsEmpty => VisibleEmails.Count == 0;

    // Info-bulle explicative sur le bouton Transférer (notamment lorsqu'aucun destinataire actif n'est configuré).
    public string ForwardButtonTooltip => _coordinator.GetActiveRecipientEmails().Count > 0
        ? "Transférer cet email vers vos destinataires actifs"
        : "Ajoutez et activez au moins une adresse dans Redirections & Règles pour transférer.";

    // Ligne d'en-tête synthétisant le profil MAPI, le nombre de magasins et la date du dernier scan.
    public string HeaderSummary
    {
        get
        {
            string scanPart = _coordinator.LastMailboxScanAt.HasValue
                ? $"  ·  Dernier scan : {_coordinator.LastMailboxScanAt.Value.ToLocalTime().ToString("dd/MM/yyyy HH:mm", FrenchCulture)}"
                : string.Empty;
            return $"{_coordinator.EnvironmentInfo.MapiProfile}  ·  {_coordinator.Stores.Count} magasin(s) MAPI{scanPart}";
        }
    }

    /// <summary>
    /// Reconstruit l'arborescence des magasins/dossiers et la liste filtrée des messages.
    /// </summary>
    public void Refresh()
    {
        // Reconstruit la liste groupée des magasins et de leurs dossiers enfants.
        StoreGroups.Clear();
        foreach (OutlookStore store in _coordinator.Stores)
        {
            List<OutlookFolder> childFolders = _coordinator.Folders
                .Where(f => string.Equals(f.StoreId, store.Id, StringComparison.Ordinal))
                .ToList();
            bool isMonitored = store.StoreKind == StoreKind.Primary
                && _coordinator.Configuration.Rules.IsStoreMonitored(store.Id);
            StoreGroups.Add(new StoreTreeItemViewModel(
                store,
                childFolders,
                isMonitored,
                (storeId, enabled) => _ = _coordinator.SetSourceMailboxMonitoredAsync(storeId, enabled)));
        }

        // Met à jour la liste filtrée des emails.
        RefreshVisibleEmails();
        OnPropertyChanged(nameof(HeaderSummary));
        OnPropertyChanged(nameof(ForwardButtonTooltip));
        ForwardSingleEmailCommand.NotifyCanExecuteChanged();
    }

    /// <summary>
    /// Filtre les emails selon le dossier sélectionné, le statut et la recherche libre.
    /// </summary>
    private void RefreshVisibleEmails()
    {
        string query = _searchQuery.Trim().ToLowerInvariant();

        IEnumerable<OutlookEmail> filtered = _coordinator.Emails.Where(email =>
        {
            if (!string.Equals(_selectedFolderId, "all", StringComparison.Ordinal)
                && !string.Equals(email.FolderId, _selectedFolderId, StringComparison.Ordinal))
            {
                return false;
            }

            if (_statusFilter == "unread" && !email.Unread)
            {
                return false;
            }

            if (_statusFilter == "forwarded" && email.Status != EmailTransferStatus.Forwarded)
            {
                return false;
            }

            if (!string.IsNullOrEmpty(query))
            {
                string hay = $"{email.SenderName} {email.SenderEmail} {email.Subject} {email.FolderPath}".ToLowerInvariant();
                if (!hay.Contains(query, StringComparison.Ordinal))
                {
                    return false;
                }
            }

            return true;
        })
        .OrderByDescending(static e => e.ReceivedAt);

        // Recharge la collection observable.
        VisibleEmails.Clear();
        foreach (OutlookEmail email in filtered)
        {
            VisibleEmails.Add(new EmailRowViewModel(email));
        }

        OnPropertyChanged(nameof(IsEmpty));
    }

    /// <summary>
    /// Lance le scan MAPI complet via le coordinateur.
    /// </summary>
    private async Task ExecuteScanMailboxesAsync()
    {
        IsScanning = true;
        try
        {
            await _coordinator.ScanMailboxesAsync();
        }
        finally
        {
            IsScanning = false;
            Refresh();
        }
    }
}
