// Importation des modèles et entités nécessaires à la fenêtre de confirmation.
using RelaisOutlook.Application.Models;
using RelaisOutlook.Desktop.Presentation.Mvvm;
using RelaisOutlook.Domain.Entities;
using RelaisOutlook.Domain.Enums;

// Déclaration de l'espace de noms dédié aux ViewModels WPF.
namespace RelaisOutlook.Desktop.Presentation.ViewModels;

/// <summary>
/// ViewModel de la boîte de dialogue de confirmation avant la redirection d'un lot d'emails d'archives ou .pst.
/// </summary>
public sealed class ArchiveRedirectDialogViewModel : ObservableObject
{
    // Liste brute des emails candidats transmis à la fenêtre modale.
    private readonly IReadOnlyList<OutlookEmail> _candidateEmails;

    // Liste des destinataires actuellement activés.
    private readonly IReadOnlyList<RecipientConfig> _activeRecipients;

    // Option : marquer les originaux comme lus après transfert.
    private bool _markAsRead;

    // Option : ignorer les messages déjà transférés précédemment.
    private bool _skipAlreadyForwarded;

    /// <summary>
    /// Initialise le ViewModel de la modale de confirmation.
    /// </summary>
    public ArchiveRedirectDialogViewModel(
        IReadOnlyList<OutlookEmail> candidateEmails,
        IReadOnlyList<RecipientConfig> activeRecipients,
        bool defaultMarkAsRead,
        bool defaultSkipAlreadyForwarded)
    {
        _candidateEmails = candidateEmails ?? throw new ArgumentNullException(nameof(candidateEmails));
        _activeRecipients = activeRecipients ?? throw new ArgumentNullException(nameof(activeRecipients));
        _markAsRead = defaultMarkAsRead;
        _skipAlreadyForwarded = defaultSkipAlreadyForwarded;
    }

    // Case à cocher : marquer comme lu.
    public bool MarkAsRead
    {
        get => _markAsRead;
        set => SetProperty(ref _markAsRead, value);
    }

    // Case à cocher : ignorer les messages déjà transférés.
    public bool SkipAlreadyForwarded
    {
        get => _skipAlreadyForwarded;
        set
        {
            if (SetProperty(ref _skipAlreadyForwarded, value))
            {
                OnPropertyChanged(nameof(EligibleCount));
                OnPropertyChanged(nameof(PromptHeadline));
                OnPropertyChanged(nameof(DistinctFolders));
                OnPropertyChanged(nameof(FoldersHeader));
                OnPropertyChanged(nameof(ConfirmButtonLabel));
                OnPropertyChanged(nameof(CanConfirm));
            }
        }
    }

    // Retourne la sous-liste des emails réellement retenus selon la case SkipAlreadyForwarded.
    public IReadOnlyList<OutlookEmail> EligibleEmails => _skipAlreadyForwarded
        ? _candidateEmails.Where(static e => e.Status != EmailTransferStatus.Forwarded).ToList()
        : _candidateEmails;

    // Nombre d'emails éligibles au transfert.
    public int EligibleCount => EligibleEmails.Count;

    // Indique si la confirmation peut être déclenchée.
    public bool CanConfirm => _activeRecipients.Count > 0 && EligibleCount > 0;

    // Indique si aucun destinataire actif n'est configuré (pour afficher l'avertissement rouge).
    public bool HasNoActiveRecipients => _activeRecipients.Count == 0;

    // Phrase principale affichée dans la modale.
    public string PromptHeadline =>
        $"Souhaitez-vous rediriger {EligibleCount} email(s) d'archive / .pst vers vos adresses de redirection configurées ?";

    // En-tête de la section destinataires.
    public string RecipientsHeader => $"Destinataires actifs ({_activeRecipients.Count})";

    // Liste formatée des adresses email destinataires.
    public string RecipientsListText => string.Join(", ", _activeRecipients.Select(static r => r.Email));

    // Liste des chemins de dossiers d'archives distincts concernés.
    public IReadOnlyList<string> DistinctFolders => EligibleEmails
        .Select(static e => e.FolderPath)
        .Distinct(StringComparer.OrdinalIgnoreCase)
        .ToList();

    // En-tête de la section dossiers.
    public string FoldersHeader => $"Dossiers d'archives concernés ({DistinctFolders.Count})";

    // Libellé dynamique du bouton principal de confirmation.
    public string ConfirmButtonLabel => $"Rediriger ({EligibleCount})";

    /// <summary>
    /// Construit l'objet <see cref="BatchForwardOptions"/> prêt à être envoyé au coordinateur.
    /// </summary>
    public BatchForwardOptions BuildOptions()
    {
        return new BatchForwardOptions
        {
            EntryIds = EligibleEmails.Select(static e => e.EntryId).ToList(),
            MarkAsRead = _markAsRead,
            SkipAlreadyForwarded = _skipAlreadyForwarded
        };
    }
}
