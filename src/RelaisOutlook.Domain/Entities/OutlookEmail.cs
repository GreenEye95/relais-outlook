// Importation des constantes métier pour la valeur par défaut de classe de message.
using RelaisOutlook.Domain.Constants;
// Importation des énumérations d'état et d'origine de transfert.
using RelaisOutlook.Domain.Enums;

// Déclaration de l'espace de noms dédié aux entités du domaine.
namespace RelaisOutlook.Domain.Entities;

/// <summary>
/// Représente un email Outlook découvert par scan ou réception temps réel ainsi que son état de transfert.
/// </summary>
public sealed class OutlookEmail
{
    // Identifiant unique MAPI du message (EntryID).
    public string EntryId { get; set; } = string.Empty;

    // Identifiant du magasin MAPI parent (StoreID).
    public string StoreId { get; set; } = string.Empty;

    // Identifiant du dossier MAPI parent (EntryID du dossier).
    public string FolderId { get; set; } = string.Empty;

    // Chemin complet du dossier contenant le message.
    public string FolderPath { get; set; } = string.Empty;

    // Nom lisible de l'expéditeur du message.
    public string SenderName { get; set; } = string.Empty;

    // Adresse email de l'expéditeur du message.
    public string SenderEmail { get; set; } = string.Empty;

    // Objet du message email.
    public string Subject { get; set; } = string.Empty;

    // Extrait court du début du corps de texte du message.
    public string Preview { get; set; } = string.Empty;

    // Date et heure de réception du message dans Outlook.
    public DateTimeOffset ReceivedAt { get; set; } = DateTimeOffset.UtcNow;

    // Indique si le message est actuellement marqué comme non lu dans Outlook.
    public bool Unread { get; set; }

    // Indique si le message contient au moins une pièce jointe.
    public bool HasAttachments { get; set; }

    // Taille approximative du message exprimée en kilooctets (Ko).
    public long SizeKB { get; set; }

    // Classe numérique Outlook MAPI (43 correspond à olMail / IPM.Note).
    public int MessageClass { get; set; } = OutlookConstants.StandardMailMessageClass;

    // Indique si le message provient d'un dossier d'archive ou d'un fichier .pst.
    public bool IsArchive { get; set; }

    // Indique spécifiquement si le message provient d'un fichier d'archive local .pst.
    public bool IsPst { get; set; }

    // État courant du transfert (En attente, Transféré, Ignoré ou Erreur).
    public EmailTransferStatus Status { get; set; } = EmailTransferStatus.Pending;

    // Liste des adresses destinataires vers lesquelles ce message a été transféré.
    public List<string> ForwardedTo { get; set; } = new();

    // Date et heure effectives du dernier transfert réussi (null si jamais transféré).
    public DateTimeOffset? ForwardedAt { get; set; }

    // Origine du transfert (réception auto, manuel, archive en ligne ou fichier .pst).
    public EmailTransferOrigin? TransferOrigin { get; set; }

    // Message d'erreur éventuel enregistré si le dernier transfert a échoué.
    public string? ErrorMessage { get; set; }

    /// <summary>
    /// Crée une copie indépendante de l'email pour garantir des mises à jour d'état prévisibles.
    /// </summary>
    /// <returns>Une nouvelle instance <see cref="OutlookEmail"/> avec les mêmes données.</returns>
    public OutlookEmail Clone()
    {
        // Instancie et retourne un clone complet de l'email.
        return new OutlookEmail
        {
            // Copie l'identifiant MAPI du message.
            EntryId = EntryId,
            // Copie l'identifiant du magasin parent.
            StoreId = StoreId,
            // Copie l'identifiant du dossier parent.
            FolderId = FolderId,
            // Copie le chemin du dossier.
            FolderPath = FolderPath,
            // Copie le nom de l'expéditeur.
            SenderName = SenderName,
            // Copie l'adresse email de l'expéditeur.
            SenderEmail = SenderEmail,
            // Copie l'objet du message.
            Subject = Subject,
            // Copie l'aperçu du corps.
            Preview = Preview,
            // Copie la date de réception.
            ReceivedAt = ReceivedAt,
            // Copie l'état non lu.
            Unread = Unread,
            // Copie l'indicateur de pièces jointes.
            HasAttachments = HasAttachments,
            // Copie la taille en kilooctets.
            SizeKB = SizeKB,
            // Copie la classe MAPI du message.
            MessageClass = MessageClass,
            // Copie le marqueur d'archive.
            IsArchive = IsArchive,
            // Copie le marqueur de fichier .pst.
            IsPst = IsPst,
            // Copie le statut de transfert.
            Status = Status,
            // Copie la liste des destinataires dans une nouvelle collection.
            ForwardedTo = new List<string>(ForwardedTo),
            // Copie l'horodatage de transfert.
            ForwardedAt = ForwardedAt,
            // Copie l'origine du transfert.
            TransferOrigin = TransferOrigin,
            // Copie le message d'erreur éventuel.
            ErrorMessage = ErrorMessage
        };
    }
}
