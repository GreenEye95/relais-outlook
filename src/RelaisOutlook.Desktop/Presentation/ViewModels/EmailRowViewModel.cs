// Importation de la culture française pour formater les dates de façon cohérente.
using System.Globalization;
// Importation de la classe de base MVVM.
using RelaisOutlook.Desktop.Presentation.Mvvm;
// Importation des entités et énumérations du domaine.
using RelaisOutlook.Domain.Entities;
using RelaisOutlook.Domain.Enums;

// Déclaration de l'espace de noms dédié aux ViewModels WPF.
namespace RelaisOutlook.Desktop.Presentation.ViewModels;

/// <summary>
/// Représente une ligne d'email affichable dans les tableaux WPF (sélection, détail dépliable et textes formatés).
/// </summary>
public sealed class EmailRowViewModel : ObservableObject
{
    // Culture française utilisée pour tous les affichages de date/heure.
    private static readonly CultureInfo FrenchCulture = CultureInfo.GetCultureInfo("fr-FR");

    // Indique si la ligne est cochée dans la vue Archives & PST.
    private bool _isSelected;

    // Indique si le panneau de détail de la ligne est déplié dans Transferts récents.
    private bool _isExpanded;

    // Modèle métier source encapsulé.
    public OutlookEmail Model { get; }

    // Raccourcis en lecture seule vers les propriétés métier les plus liées en XAML.
    public string EntryId => Model.EntryId;
    public string StoreId => Model.StoreId;
    public string FolderId => Model.FolderId;
    public string FolderPath => Model.FolderPath;
    public string SenderName => string.IsNullOrWhiteSpace(Model.SenderName) ? "Expéditeur inconnu" : Model.SenderName;
    public string SenderEmail => Model.SenderEmail;
    public string Subject => string.IsNullOrWhiteSpace(Model.Subject) ? "(Sans objet)" : Model.Subject;
    public string Preview => Model.Preview;

    // Ligne synthétique expéditeur (nom · email SMTP) sans séparateurs vides.
    public string SenderDisplayLine =>
        !string.IsNullOrWhiteSpace(Model.SenderEmail) && !string.Equals(Model.SenderEmail, Model.SenderName, StringComparison.OrdinalIgnoreCase)
            ? $"{SenderName}  ·  {Model.SenderEmail}"
            : SenderName;

    // Ligne complète avec source (Boîte active / Archive / .pst) pour Boîtes Outlook et Archives.
    public string SenderWithSourceLine => $"{SenderDisplayLine}  ·  {SourceKindDisplay}";
    public bool Unread => Model.Unread;
    public bool HasAttachments => Model.HasAttachments;
    public long SizeKB => Model.SizeKB;
    public bool IsArchive => Model.IsArchive;
    public bool IsPst => Model.IsPst;
    public EmailTransferStatus Status => Model.Status;
    public bool IsError => Model.Status == EmailTransferStatus.Error;
    public bool IsForwarded => Model.Status == EmailTransferStatus.Forwarded;

    // Message d'erreur détaillé en cas d'échec de transfert.
    public string ErrorMessage => string.IsNullOrWhiteSpace(Model.ErrorMessage)
        ? "Erreur inconnue lors du transfert de cet email."
        : Model.ErrorMessage;

    // Info-bulle affichée au survol de la souris uniquement lorsque le message est en erreur.
    public string? ErrorHoverTooltip => IsError
        ? $"Échec du transfert — Cause :\n{ErrorMessage}"
        : null;

    // Libellé compact du statut affiché dans la vue Transferts récents.
    public string TransferStatusDisplay => IsError ? "⚠ Erreur" : "✓ Transféré";

    // Libellé du bouton d'action dans Transferts récents ("Réessayer" en cas d'erreur, "Renvoyer" sinon).
    public string ReforwardActionLabel => IsError ? "↻ Réessayer" : "↻ Renvoyer";

    // Calcule l'origine effective de transfert pour l'affichage en colonne.
    public EmailTransferOrigin EffectiveOrigin =>
        Model.TransferOrigin ?? (Model.IsPst ? EmailTransferOrigin.Pst : Model.IsArchive ? EmailTransferOrigin.Archive : EmailTransferOrigin.NewMail);

    // Formate la date de transfert (ou réception à défaut) au format court français.
    public string ForwardedAtDisplay => (Model.ForwardedAt ?? Model.ReceivedAt).ToLocalTime().ToString("dd/MM HH:mm:ss", FrenchCulture);

    // Formate la date complète de réception.
    public string ReceivedAtFullDisplay => Model.ReceivedAt.ToLocalTime().ToString("dd/MM/yyyy HH:mm", FrenchCulture);

    // Formate la date courte pour la colonne Archives.
    public string ReceivedDateShortDisplay => Model.ReceivedAt.ToLocalTime().ToString("dd/MM/yyyy", FrenchCulture);

    // Formate la liste des destinataires en chaîne lisible.
    public string RecipientsDisplay => Model.ForwardedTo.Count > 0 ? string.Join(", ", Model.ForwardedTo) : "—";

    // Libellé lisible de la source (Archive .pst, Archive en ligne ou Boîte active).
    public string SourceKindDisplay => Model.IsPst ? "Fichier .pst" : Model.IsArchive ? "Archive en ligne" : "Boîte active";

    // Indique en français si le message d'origine est marqué comme lu.
    public string MarkedReadDisplay => !Model.Unread ? "Oui" : "Non";

    // Libellé français du statut pour la vue Boîtes Outlook.
    public string MailboxStatusDisplay => Model.Status switch
    {
        EmailTransferStatus.Forwarded => "Transféré",
        EmailTransferStatus.Error => "Erreur",
        _ => Model.Unread ? "Non lu" : "En attente"
    };

    // Libellé français du statut pour la vue Archives & PST.
    public string ArchiveStatusDisplay => Model.Status switch
    {
        EmailTransferStatus.Forwarded => "Redirigé",
        EmailTransferStatus.Error => "Erreur",
        _ => "À rediriger"
    };

    // Propriété liée à la case à cocher de sélection multiple.
    public bool IsSelected
    {
        get => _isSelected;
        set => SetProperty(ref _isSelected, value);
    }

    // Propriété liée au chevron d'expansion des détails dans Transferts récents.
    public bool IsExpanded
    {
        get => _isExpanded;
        set => SetProperty(ref _isExpanded, value);
    }

    /// <summary>
    /// Initialise le ViewModel de ligne à partir de l'entité domaine.
    /// </summary>
    public EmailRowViewModel(OutlookEmail model, bool isSelected = false, bool isExpanded = false)
    {
        // Vérifie la validité de l'entité source.
        Model = model ?? throw new ArgumentNullException(nameof(model));
        _isSelected = isSelected;
        _isExpanded = isExpanded;
    }
}
