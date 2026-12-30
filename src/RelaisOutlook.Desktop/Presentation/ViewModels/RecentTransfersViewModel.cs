// Importation des collections observables WPF.
using System.Collections.ObjectModel;
// Importation des cas d'usage de la couche Application.
using RelaisOutlook.Application.UseCases;
// Importation des primitives MVVM.
using RelaisOutlook.Desktop.Presentation.Mvvm;
// Importation des entités et énumérations du domaine.
using RelaisOutlook.Domain.Entities;
using RelaisOutlook.Domain.Enums;

// Déclaration de l'espace de noms dédié aux ViewModels WPF.
namespace RelaisOutlook.Desktop.Presentation.ViewModels;

/// <summary>
/// ViewModel de la vue "Transferts récents" : recherche, filtres par origine, détails dépliables et renvoi manuel.
/// </summary>
public sealed class RecentTransfersViewModel : ObservableObject
{
    // Référence vers le coordinateur applicatif.
    private readonly RelaisOutlookCoordinator _coordinator;

    // Requête de recherche libre saisie par l'utilisateur.
    private string _searchQuery = string.Empty;

    // Filtre actif d'origine ("all", "new_mail", "archive", "pst").
    private string _originFilter = "all";

    // Identifiant du message actuellement déplié.
    private string? _expandedEntryId;

    // Collection observable des emails transférés filtrés affichés dans le tableau.
    public ObservableCollection<EmailRowViewModel> FilteredTransfers { get; } = new();

    // Commandes exposées aux boutons de la vue XAML.
    public RelayCommand SetOriginFilterCommand { get; }
    public RelayCommand ToggleExpandCommand { get; }
    public AsyncRelayCommand ReforwardEmailCommand { get; }

    /// <summary>
    /// Initialise le ViewModel des transferts récents.
    /// </summary>
    public RecentTransfersViewModel(RelaisOutlookCoordinator coordinator)
    {
        // Stocke la dépendance injectée.
        _coordinator = coordinator ?? throw new ArgumentNullException(nameof(coordinator));

        // Commande de changement d'onglet filtre ("all", "new_mail", "archive", "pst").
        SetOriginFilterCommand = new RelayCommand(param =>
        {
            if (param is string filter)
            {
                OriginFilter = filter;
            }
        });

        // Commande dépliant ou repliant les détails d'une ligne d'email.
        ToggleExpandCommand = new RelayCommand(param =>
        {
            if (param is EmailRowViewModel row)
            {
                bool nextState = !row.IsExpanded;
                _expandedEntryId = nextState ? row.EntryId : null;
                foreach (EmailRowViewModel item in FilteredTransfers)
                {
                    item.IsExpanded = nextState && item.EntryId == row.EntryId;
                }
            }
        });

        // Commande de renvoi manuel d'un email transféré.
        ReforwardEmailCommand = new AsyncRelayCommand(
            async param =>
            {
                if (param is string entryId && !string.IsNullOrWhiteSpace(entryId))
                {
                    await _coordinator.ForwardSingleEmailAsync(entryId);
                }
            },
            _ => _coordinator.GetActiveRecipientEmails().Count > 0);
    }

    // Requête de recherche liée au champ texte.
    public string SearchQuery
    {
        get => _searchQuery;
        set
        {
            if (SetProperty(ref _searchQuery, value))
            {
                Refresh();
            }
        }
    }

    // Filtre actif d'origine lié aux onglets.
    public string OriginFilter
    {
        get => _originFilter;
        set
        {
            if (SetProperty(ref _originFilter, value))
            {
                Refresh();
            }
        }
    }

    // Indique si l'écoute temps réel est active.
    public bool IsListening => _coordinator.IsListening;

    // Indique si la liste filtrée est vide afin d'afficher l'état vide explicatif.
    public bool IsEmpty => FilteredTransfers.Count == 0;

    // Résumé dynamique affiché sous le titre principal.
    public string HeaderSummary
    {
        get
        {
            int forwardedCount = _coordinator.Emails.Count(static e => e.Status == EmailTransferStatus.Forwarded);
            int errorCount = _coordinator.Emails.Count(static e => e.Status == EmailTransferStatus.Error);
            string plural = forwardedCount > 1 ? "s" : string.Empty;
            string errorPart = errorCount > 0 ? $"  ·  {errorCount} en erreur (survolez pour voir la cause)" : string.Empty;
            string listenText = _coordinator.IsListening ? "Écoute NewMailEx active" : "Écoute en veille";
            string startupText = _coordinator.Configuration.Rules.LaunchAtStartup ? "Activé" : "Désactivé";
            return $"{forwardedCount} message{plural} transféré{plural}{errorPart}  ·  {listenText}  ·  Démarrage Windows : {startupText}";
        }
    }

    /// <summary>
    /// Recalcule la liste filtrée et triée des transferts récents (succès et erreurs) depuis l'état du coordinateur.
    /// </summary>
    public void Refresh()
    {
        // Normalise le terme de recherche.
        string query = _searchQuery.Trim().ToLowerInvariant();

        // Inclut les emails transférés ainsi que les tentatives en erreur afin d'exposer leur diagnostic au survol.
        List<OutlookEmail> matching = _coordinator.Emails
            .Where(static e => e.Status is EmailTransferStatus.Forwarded or EmailTransferStatus.Error)
            .Where(email => MatchesOriginFilter(email, _originFilter))
            .Where(email => MatchesSearch(email, query))
            .OrderByDescending(static e => e.ForwardedAt ?? e.ReceivedAt)
            .ToList();

        // Reconstruit la collection observable en préservant la ligne éventuellement dépliée.
        FilteredTransfers.Clear();
        foreach (OutlookEmail email in matching)
        {
            bool expanded = string.Equals(email.EntryId, _expandedEntryId, StringComparison.Ordinal);
            FilteredTransfers.Add(new EmailRowViewModel(email, isExpanded: expanded));
        }

        // Notifie les propriétés dérivées et rafraîchit CanExecute sur le bouton Renvoyer.
        OnPropertyChanged(nameof(IsListening));
        OnPropertyChanged(nameof(IsEmpty));
        OnPropertyChanged(nameof(HeaderSummary));
        ReforwardEmailCommand.NotifyCanExecuteChanged();
    }

    /// <summary>
    /// Vérifie si un email correspond à l'onglet d'origine sélectionné.
    /// </summary>
    private static bool MatchesOriginFilter(OutlookEmail email, string filter)
    {
        return filter switch
        {
            "error" => email.Status == EmailTransferStatus.Error,
            "new_mail" => email.TransferOrigin == EmailTransferOrigin.NewMail || (email.TransferOrigin is null && !email.IsArchive),
            "archive" => email.TransferOrigin == EmailTransferOrigin.Archive || (email.IsArchive && !email.IsPst),
            "pst" => email.TransferOrigin == EmailTransferOrigin.Pst || email.IsPst,
            _ => true
        };
    }

    /// <summary>
    /// Vérifie si un email correspond au texte de recherche saisi (inclut la cause d'erreur).
    /// </summary>
    private static bool MatchesSearch(OutlookEmail email, string lowerQuery)
    {
        if (string.IsNullOrEmpty(lowerQuery))
        {
            return true;
        }

        // Concatène les champs consultables (y compris le message d'erreur éventuel) et teste la présence de la requête.
        string haystack = $"{email.SenderName} {email.SenderEmail} {email.Subject} {email.FolderPath} {email.ErrorMessage} {string.Join(' ', email.ForwardedTo)}".ToLowerInvariant();
        return haystack.Contains(lowerQuery, StringComparison.Ordinal);
    }
}
