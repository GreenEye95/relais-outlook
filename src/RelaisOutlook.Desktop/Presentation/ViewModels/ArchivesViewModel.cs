// Importation des collections observables, des entrées/sorties disque et de la culture française.
using System.Collections.ObjectModel;
using System.Globalization;
using System.IO;
// Importation du sélecteur de fichiers natif Windows 10/11 (inclus dans WPF, zéro NuGet).
using Microsoft.Win32;
// Importation des modèles et cas d'usage applicatifs.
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
/// Représente une ligne de fichier .pst monté avec ses compteurs dynamiques d'emails scannés / à rediriger.
/// </summary>
public sealed class PstRowViewModel
{
    // Fiche métier persistée du fichier .pst.
    public PstArchiveFile Model { get; }

    // Nombre total d'emails scannés appartenant à ce .pst.
    public int ScannedCount { get; }

    // Identifiants des emails de ce .pst encore en attente de redirection.
    public IReadOnlyList<string> PendingEntryIds { get; }

    // Nombre d'emails en attente.
    public int PendingCount => PendingEntryIds.Count;

    // Résumé compact affiché sous le chemin du fichier .pst.
    public string MetaSummary =>
        $"{Model.SizeMB} Mo  ·  {ScannedCount} email(s) scannés  ·  {(PendingCount > 0 ? $"{PendingCount} à rediriger" : "Tout redirigé")}";

    // Libellé dynamique du bouton de redirection ciblée sur ce fichier .pst.
    public string RedirectButtonLabel => $"Rediriger ce .pst ({PendingCount})";

    // Indique si au moins un email reste à rediriger.
    public bool HasPending => PendingCount > 0;

    /// <summary>
    /// Initialise la ligne d'affichage d'un fichier .pst.
    /// </summary>
    public PstRowViewModel(PstArchiveFile model, int scannedCount, IReadOnlyList<string> pendingEntryIds)
    {
        Model = model;
        ScannedCount = scannedCount;
        PendingEntryIds = pendingEntryIds;
    }
}

/// <summary>
/// Représente une option dans la liste déroulante des dossiers d'archives.
/// </summary>
public sealed record ArchiveFolderFilterOption(string Id, string DisplayName);

/// <summary>
/// ViewModel de la vue "Archives & PST" : scan d'archives, montage/démontage de fichiers .pst avec Parcourir natif,
/// barre de progression en direct (Pause/Reprise/Annuler), filtres multi-critères et sélection multiple.
/// </summary>
public sealed class ArchivesViewModel : ObservableObject
{
    // Culture française pour le formatage de date.
    private static readonly CultureInfo FrenchCulture = CultureInfo.GetCultureInfo("fr-FR");

    // Référence vers le coordinateur applicatif.
    private readonly RelaisOutlookCoordinator _coordinator;

    // Rappel ouvrant la fenêtre modale de confirmation pour une liste d'EntryID.
    private readonly Action<IReadOnlyList<string>> _requestRedirectModal;

    // Ensemble persistant des EntryID cochés par l'utilisateur.
    private readonly HashSet<string> _selectedEntryIds = new(StringComparer.Ordinal);

    // Champs de saisie du gestionnaire .pst.
    private string _pstPathInput = string.Empty;
    private long _pickedFileSizeMB;
    private bool _unmountAfterForward;
    private string? _pstError;

    // Champs de filtrage de la table des archives.
    private string _searchQuery = string.Empty;
    private string _selectedFolderId = "all";
    private string _sourceFilter = "all";
    private string _statusFilter = "all";

    // États d'opération en cours.
    private bool _isScanning;
    private bool _isMountingPst;
    private ArchiveBatchProgress? _batchProgress;

    // Collections observables exposées à la vue XAML.
    public ObservableCollection<PstRowViewModel> PstRows { get; } = new();
    public ObservableCollection<ArchiveFolderFilterOption> FolderOptions { get; } = new();
    public ObservableCollection<EmailRowViewModel> FilteredArchiveEmails { get; } = new();

    // Commandes exposées aux boutons XAML.
    public AsyncRelayCommand ScanArchivesCommand { get; }
    public RelayCommand BrowsePstFileCommand { get; }
    public AsyncRelayCommand MountPstCommand { get; }
    public AsyncRelayCommand UnmountPstCommand { get; }
    public RelayCommand RedirectPstCommand { get; }
    public RelayCommand RedirectAllPendingCommand { get; }
    public RelayCommand RedirectSelectedCommand { get; }
    public RelayCommand ToggleSelectAllVisibleCommand { get; }
    public RelayCommand SetSourceFilterCommand { get; }
    public RelayCommand SetStatusFilterCommand { get; }
    public RelayCommand TogglePauseBatchCommand { get; }
    public RelayCommand CancelBatchCommand { get; }

    /// <summary>
    /// Initialise le ViewModel de la vue Archives & PST.
    /// </summary>
    public ArchivesViewModel(RelaisOutlookCoordinator coordinator, Action<IReadOnlyList<string>> requestRedirectModal)
    {
        // Enregistre les dépendances injectées.
        _coordinator = coordinator ?? throw new ArgumentNullException(nameof(coordinator));
        _requestRedirectModal = requestRedirectModal ?? throw new ArgumentNullException(nameof(requestRedirectModal));

        // Commande de scan des archives et fichiers .pst.
        ScanArchivesCommand = new AsyncRelayCommand(ExecuteScanArchivesAsync, () => !IsBatchActive);

        // Commande ouvrant le sélecteur de fichiers natif Windows filtré sur *.pst.
        BrowsePstFileCommand = new RelayCommand(ExecuteBrowsePstFile);

        // Commande de montage MAPI AddStore + scan d'un fichier .pst.
        MountPstCommand = new AsyncRelayCommand(ExecuteMountPstAsync);

        // Commande de démontage MAPI RemoveStore d'un fichier .pst.
        UnmountPstCommand = new AsyncRelayCommand(
            async param =>
            {
                if (param is string pstId && !string.IsNullOrWhiteSpace(pstId))
                {
                    await _coordinator.UnmountPstFileAsync(pstId);
                }
            },
            _ => !IsBatchActive);

        // Commande demandant la redirection des emails en attente d'un fichier .pst précis.
        RedirectPstCommand = new RelayCommand(
            param =>
            {
                if (param is PstRowViewModel row && row.PendingCount > 0)
                {
                    _requestRedirectModal(row.PendingEntryIds);
                }
            },
            param => param is PstRowViewModel row && row.PendingCount > 0 && HasActiveRecipients && !IsBatchActive);

        // Commande demandant la redirection de tous les emails d'archive/.pst encore en attente.
        RedirectAllPendingCommand = new RelayCommand(
            () =>
            {
                List<string> pendingIds = _coordinator.Emails
                    .Where(static e => e.IsArchive && e.Status == EmailTransferStatus.Pending)
                    .Select(static e => e.EntryId)
                    .ToList();
                if (pendingIds.Count > 0)
                {
                    _requestRedirectModal(pendingIds);
                }
            },
            () => PendingArchivesCount > 0 && HasActiveRecipients && !IsBatchActive);

        // Commande demandant la redirection uniquement des emails cochés dans le tableau.
        RedirectSelectedCommand = new RelayCommand(
            () =>
            {
                List<string> selected = GetValidSelectedIds();
                if (selected.Count > 0)
                {
                    _requestRedirectModal(selected);
                }
            },
            () => SelectedCount > 0 && HasActiveRecipients && !IsBatchActive);

        // Commande cochant ou décochant toutes les lignes actuellement visibles.
        ToggleSelectAllVisibleCommand = new RelayCommand(ExecuteToggleSelectAllVisible);

        // Commandes d'onglets filtres.
        SetSourceFilterCommand = new RelayCommand(p => { if (p is string s) SourceFilter = s; });
        SetStatusFilterCommand = new RelayCommand(p => { if (p is string s) StatusFilter = s; });

        // Commandes de contrôle du lot en cours.
        TogglePauseBatchCommand = new RelayCommand(() => _coordinator.TogglePauseArchiveBatch());
        CancelBatchCommand = new RelayCommand(() => _coordinator.CancelArchiveBatch());
    }

    // Chemin saisi ou parcouru vers un fichier .pst.
    public string PstPathInput
    {
        get => _pstPathInput;
        set
        {
            if (SetProperty(ref _pstPathInput, value) && !string.IsNullOrEmpty(_pstError))
            {
                PstError = null;
            }
        }
    }

    // Option : démonter le fichier .pst d'Outlook automatiquement après redirection réussie.
    public bool UnmountAfterForward
    {
        get => _unmountAfterForward;
        set => SetProperty(ref _unmountAfterForward, value);
    }

    // Message d'erreur de validation .pst.
    public string? PstError
    {
        get => _pstError;
        set => SetProperty(ref _pstError, value);
    }

    // Requête de recherche libre dans les archives.
    public string SearchQuery
    {
        get => _searchQuery;
        set
        {
            if (SetProperty(ref _searchQuery, value))
            {
                RefreshFilteredEmails();
            }
        }
    }

    // Identifiant du dossier sélectionné dans le filtre déroulant ("all" par défaut).
    public string SelectedFolderId
    {
        get => _selectedFolderId;
        set
        {
            if (SetProperty(ref _selectedFolderId, value))
            {
                RefreshFilteredEmails();
            }
        }
    }

    // Filtre de source ("all", "pst", "online").
    public string SourceFilter
    {
        get => _sourceFilter;
        set
        {
            if (SetProperty(ref _sourceFilter, value))
            {
                RefreshFilteredEmails();
            }
        }
    }

    // Filtre de statut ("all", "pending", "forwarded").
    public string StatusFilter
    {
        get => _statusFilter;
        set
        {
            if (SetProperty(ref _statusFilter, value))
            {
                RefreshFilteredEmails();
            }
        }
    }

    // Indicateur de scan en cours.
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

    // Indicateur de montage .pst en cours.
    public bool IsMountingPst
    {
        get => _isMountingPst;
        private set
        {
            if (SetProperty(ref _isMountingPst, value))
            {
                OnPropertyChanged(nameof(MountButtonLabel));
            }
        }
    }

    // Progression courante du lot d'archives (null lorsqu'inactif).
    public ArchiveBatchProgress? BatchProgress
    {
        get => _batchProgress;
        private set
        {
            _batchProgress = value;
            OnPropertyChanged(nameof(BatchProgress));
            OnPropertyChanged(nameof(IsBatchActive));
            OnPropertyChanged(nameof(ShowContextualBanner));
            OnPropertyChanged(nameof(BatchHeaderTitle));
            OnPropertyChanged(nameof(BatchPauseButtonLabel));
            OnPropertyChanged(nameof(BatchStatsLine));
            OnPropertyChanged(nameof(BatchProgressPercent));
            OnPropertyChanged(nameof(BatchCurrentSubject));
            NotifyAllCommands();
        }
    }

    // Propriétés calculées liées directement à la vue XAML.
    public bool IsBatchActive => _batchProgress is { Active: true };
    public bool HasActiveRecipients => _coordinator.GetActiveRecipientEmails().Count > 0;
    public int PendingArchivesCount => _coordinator.Emails.Count(static e => e.IsArchive && e.Status == EmailTransferStatus.Pending);
    public bool ShowContextualBanner => !IsBatchActive && PendingArchivesCount > 0;
    public bool HasPstFiles => PstRows.Count > 0;
    public bool IsEmpty => FilteredArchiveEmails.Count == 0;
    public int SelectedCount => GetValidSelectedIds().Count;
    public string ScanButtonLabel => IsScanning ? "Analyse des archives..." : "Scanner les archives";
    public string MountButtonLabel => IsMountingPst ? "Montage..." : "Monter et scanner le .pst";
    public string RedirectAllButtonLabel => $"Tout rediriger ({PendingArchivesCount})";
    public string RedirectSelectedButtonLabel => $"Rediriger la sélection ({SelectedCount})";
    public string ContextualBannerTitle => $"{PendingArchivesCount} email(s) d'archive / .pst non redirigé(s)";
    public string ContextualBannerSubtitle =>
        $"Souhaitez-vous rediriger tous ces messages vers vos {_coordinator.GetActiveRecipientEmails().Count} destinataire(s) actif(s), ou sélectionner certains dossiers ci-dessous ?";

    public string BatchHeaderTitle => _batchProgress?.Paused == true
        ? "Redirection des archives en pause"
        : "Redirection des archives et .pst en cours";

    public string BatchPauseButtonLabel => _batchProgress?.Paused == true ? "Reprendre" : "Pause";
    public int BatchProgressPercent => _batchProgress?.ProgressPercent ?? 0;
    public string BatchCurrentSubject => _batchProgress is not null ? $"Traitement : {_batchProgress.CurrentSubject}" : string.Empty;
    public string BatchStatsLine => _batchProgress is not null
        ? $"{_batchProgress.Processed} / {_batchProgress.Total} ({_batchProgress.ProgressPercent}%)  ·  Transférés : {_batchProgress.Succeeded}  ·  Ignorés : {_batchProgress.Skipped}  ·  Erreurs : {_batchProgress.Failed}"
        : string.Empty;

    public string HeaderSummary
    {
        get
        {
            int archiveStoresCount = _coordinator.Stores.Count(static s => s.StoreKind != StoreKind.Primary);
            string datePart = _coordinator.LastArchiveScanAt.HasValue
                ? $"  ·  Analysé le {_coordinator.LastArchiveScanAt.Value.ToLocalTime().ToString("dd/MM/yyyy", FrenchCulture)}"
                : string.Empty;
            return $"{archiveStoresCount} source(s) d'archives  ·  {_coordinator.Configuration.PstFiles.Count} fichier(s) .pst  ·  {PendingArchivesCount} à rediriger{datePart}";
        }
    }

    /// <summary>
    /// Met à jour le panneau de progression en direct lors d'un lot d'archives.
    /// </summary>
    public void UpdateBatchProgress(ArchiveBatchProgress? progress)
    {
        BatchProgress = progress;
    }

    /// <summary>
    /// Recharge la liste des fichiers .pst, les options de dossiers et les emails d'archive filtrés.
    /// </summary>
    public void Refresh()
    {
        // Reconstruit les lignes .pst avec leurs compteurs calculés en direct.
        PstRows.Clear();
        foreach (PstArchiveFile pst in _coordinator.Configuration.PstFiles)
        {
            List<OutlookEmail> pstEmails = _coordinator.Emails
                .Where(e => string.Equals(e.StoreId, pst.StoreId, StringComparison.Ordinal))
                .ToList();
            List<string> pendingIds = pstEmails
                .Where(static e => e.Status == EmailTransferStatus.Pending)
                .Select(static e => e.EntryId)
                .ToList();
            PstRows.Add(new PstRowViewModel(pst, pstEmails.Count, pendingIds));
        }

        // Reconstruit les options de la liste déroulante de dossiers d'archives.
        List<OutlookFolder> archiveFolders = _coordinator.Folders.Where(static f => f.IsArchive).ToList();
        FolderOptions.Clear();
        FolderOptions.Add(new ArchiveFolderFilterOption("all", $"Tous les dossiers ({archiveFolders.Count})"));
        foreach (OutlookFolder folder in archiveFolders)
        {
            FolderOptions.Add(new ArchiveFolderFilterOption(folder.Id, $"{folder.Name} ({folder.ItemCount})"));
        }

        // Réinitialise le filtre dossier si l'ancien dossier n'existe plus (ex. après démontage .pst).
        if (!FolderOptions.Any(opt => string.Equals(opt.Id, _selectedFolderId, StringComparison.Ordinal)))
        {
            _selectedFolderId = "all";
            OnPropertyChanged(nameof(SelectedFolderId));
        }

        // Rafraîchit la table des messages archivés.
        RefreshFilteredEmails();

        // Notifie les compteurs d'en-tête et commandes.
        OnPropertyChanged(nameof(HeaderSummary));
        OnPropertyChanged(nameof(HasPstFiles));
        OnPropertyChanged(nameof(PendingArchivesCount));
        OnPropertyChanged(nameof(ShowContextualBanner));
        OnPropertyChanged(nameof(ContextualBannerTitle));
        OnPropertyChanged(nameof(ContextualBannerSubtitle));
        OnPropertyChanged(nameof(RedirectAllButtonLabel));
        NotifyAllCommands();
    }

    /// <summary>
    /// Filtre et reconstruit la liste observable des emails d'archive/.pst en conservant les cases cochées.
    /// </summary>
    private void RefreshFilteredEmails()
    {
        string query = _searchQuery.Trim().ToLowerInvariant();

        IEnumerable<OutlookEmail> filtered = _coordinator.Emails
            .Where(static e => e.IsArchive)
            .Where(email =>
            {
                if (!string.Equals(_selectedFolderId, "all", StringComparison.Ordinal)
                    && !string.Equals(email.FolderId, _selectedFolderId, StringComparison.Ordinal))
                {
                    return false;
                }
                if (_sourceFilter == "pst" && !email.IsPst)
                {
                    return false;
                }
                if (_sourceFilter == "online" && email.IsPst)
                {
                    return false;
                }
                if (_statusFilter == "pending" && email.Status != EmailTransferStatus.Pending)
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
            });

        // Recharge la liste en reliant l'événement PropertyChanged de chaque case à cocher.
        FilteredArchiveEmails.Clear();
        foreach (OutlookEmail email in filtered)
        {
            EmailRowViewModel row = new(email, isSelected: _selectedEntryIds.Contains(email.EntryId));
            row.PropertyChanged += (_, args) =>
            {
                if (args.PropertyName == nameof(EmailRowViewModel.IsSelected))
                {
                    if (row.IsSelected)
                    {
                        _selectedEntryIds.Add(row.EntryId);
                    }
                    else
                    {
                        _selectedEntryIds.Remove(row.EntryId);
                    }
                    OnPropertyChanged(nameof(SelectedCount));
                    OnPropertyChanged(nameof(RedirectSelectedButtonLabel));
                    RedirectSelectedCommand.NotifyCanExecuteChanged();
                }
            };
            FilteredArchiveEmails.Add(row);
        }

        OnPropertyChanged(nameof(IsEmpty));
        OnPropertyChanged(nameof(SelectedCount));
        OnPropertyChanged(nameof(RedirectSelectedButtonLabel));
        RedirectSelectedCommand.NotifyCanExecuteChanged();
    }

    /// <summary>
    /// Ouvre la boîte de dialogue native Windows 10/11 permettant de choisir un fichier .pst sur le disque.
    /// </summary>
    private void ExecuteBrowsePstFile()
    {
        OpenFileDialog dialog = new()
        {
            Title = "Sélectionner un fichier d'archive Outlook (.pst)",
            Filter = "Archives Outlook (*.pst)|*.pst|Tous les fichiers (*.*)|*.*",
            CheckFileExists = true,
            Multiselect = false
        };

        // Si l'utilisateur sélectionne un fichier, renseigne son chemin complet et sa taille réelle en Mo.
        if (dialog.ShowDialog() == true)
        {
            PstPathInput = dialog.FileName;
            FileInfo info = new(dialog.FileName);
            _pickedFileSizeMB = info.Exists ? Math.Max(1, (long)Math.Round(info.Length / (1024d * 1024d))) : 0;
        }
    }

    /// <summary>
    /// Valide le chemin .pst saisi et déclenche le montage MAPI AddStore + scan.
    /// </summary>
    private async Task ExecuteMountPstAsync()
    {
        PstError = null;
        string rawPath = _pstPathInput.Trim().Trim('"');

        if (string.IsNullOrWhiteSpace(rawPath))
        {
            PstError = "Indiquez le chemin d'un fichier .pst ou sélectionnez-en un avec Parcourir.";
            return;
        }

        if (!rawPath.EndsWith(OutlookConstants.PstFileExtension, StringComparison.OrdinalIgnoreCase))
        {
            PstError = "Le fichier doit porter l'extension .pst (ex. Archives_2022.pst).";
            return;
        }

        string fileName = Path.GetFileName(rawPath);
        if (string.IsNullOrWhiteSpace(fileName))
        {
            fileName = "Archive.pst";
        }

        FileInfo pstFileInfo = new(rawPath);
        long resolvedSizeMB = pstFileInfo.Exists
            ? Math.Max(1, (long)Math.Round(pstFileInfo.Length / (1024d * 1024d)))
            : _pickedFileSizeMB;

        IsMountingPst = true;
        try
        {
            MountPstResult result = await _coordinator.MountPstFileAsync(new MountPstRequest
            {
                FileName = fileName,
                FilePath = rawPath,
                SizeMB = resolvedSizeMB,
                UnmountAfterForward = _unmountAfterForward
            });

            if (result.Ok)
            {
                PstPathInput = string.Empty;
            }
            else
            {
                PstError = result.Error;
            }
        }
        finally
        {
            IsMountingPst = false;
            Refresh();
        }
    }

    /// <summary>
    /// Lance le scan des archives et fichiers .pst.
    /// </summary>
    private async Task ExecuteScanArchivesAsync()
    {
        IsScanning = true;
        try
        {
            await _coordinator.ScanArchivesAsync();
        }
        finally
        {
            IsScanning = false;
            Refresh();
        }
    }

    /// <summary>
    /// Coche ou décoche toutes les lignes actuellement visibles dans le tableau des archives.
    /// </summary>
    private void ExecuteToggleSelectAllVisible()
    {
        bool allCurrentlySelected = FilteredArchiveEmails.Count > 0 && FilteredArchiveEmails.All(static r => r.IsSelected);
        bool targetState = !allCurrentlySelected;

        foreach (EmailRowViewModel row in FilteredArchiveEmails)
        {
            row.IsSelected = targetState;
        }
    }

    /// <summary>
    /// Retourne uniquement les EntryID sélectionnés qui existent toujours parmi les emails d'archives.
    /// </summary>
    private List<string> GetValidSelectedIds()
    {
        HashSet<string> existingArchiveIds = _coordinator.Emails
            .Where(static e => e.IsArchive)
            .Select(static e => e.EntryId)
            .ToHashSet(StringComparer.Ordinal);

        return _selectedEntryIds.Where(existingArchiveIds.Contains).ToList();
    }

    /// <summary>
    /// Force la réévaluation de tous les boutons dépendants de l'état de lot ou des destinataires.
    /// </summary>
    private void NotifyAllCommands()
    {
        ScanArchivesCommand.NotifyCanExecuteChanged();
        UnmountPstCommand.NotifyCanExecuteChanged();
        RedirectPstCommand.NotifyCanExecuteChanged();
        RedirectAllPendingCommand.NotifyCanExecuteChanged();
        RedirectSelectedCommand.NotifyCanExecuteChanged();
    }
}
