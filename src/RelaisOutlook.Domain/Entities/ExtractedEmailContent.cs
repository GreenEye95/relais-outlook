// Déclaration de l'espace de noms dédié aux entités du domaine.
namespace RelaisOutlook.Domain.Entities;

/// <summary>
/// Représente une pièce jointe (fichier standard ou image intégrée HTML via CID) extraite d'un email Outlook.
/// </summary>
public sealed class ExtractedAttachment
{
    // Nom du fichier d'origine (ex. "Facture_2026.pdf" ou "logo.png").
    public string FileName { get; set; } = string.Empty;

    // Contenu binaire complet extrait en mémoire (vide si la pièce jointe dépassait déjà la limite dès l'extraction).
    public byte[] ContentBytes { get; set; } = Array.Empty<byte>();

    // Taille réelle en octets (renseignée depuis MAPI même lorsque le fichier est trop volumineux pour être chargé en RAM).
    public long SizeBytes { get; set; }

    // Indique si la pièce jointe a été volontairement ignorée dès l'extraction MAPI car sa taille dépassait déjà la limite d'envoi.
    public bool SkippedDuringExtractionForSize { get; set; }

    // Identifiant MIME Content-ID pour les images intégrées dans le corps HTML (cid:...).
    public string? ContentId { get; set; }

    // Indique si la pièce jointe est une image/ressource intégrée au corps HTML.
    public bool IsInline { get; set; }

    // Type MIME estimé d'après l'extension (ex. "image/png", "application/pdf").
    public string ContentType { get; set; } = "application/octet-stream";

    // Taille effective fiable en octets (préfère SizeBytes si renseigné, sinon ContentBytes.Length).
    public long EffectiveSizeBytes => SizeBytes > 0 ? SizeBytes : ContentBytes.Length;
}

/// <summary>
/// Contient l'intégralité des données extraites d'un email Outlook (métadonnées, corps HTML/texte et pièces jointes)
/// afin de le reconstruire fidèlement et de le réexpédier via n'importe quel compte Outlook, OAuth ou SMTP externe.
/// </summary>
public sealed class ExtractedEmailContent
{
    // Identifiant MAPI du message source dans Outlook.
    public string EntryId { get; set; } = string.Empty;

    // Identifiant MAPI du magasin source dans Outlook.
    public string StoreId { get; set; } = string.Empty;

    // Chemin du dossier d'origine dans Outlook.
    public string FolderPath { get; set; } = string.Empty;

    // Objet original de l'email.
    public string Subject { get; set; } = string.Empty;

    // Nom d'affichage de l'expéditeur original.
    public string SenderName { get; set; } = string.Empty;

    // Adresse SMTP résolue de l'expéditeur original.
    public string SenderEmail { get; set; } = string.Empty;

    // Liste formatée des destinataires principaux ("À") d'origine.
    public string OriginalTo { get; set; } = string.Empty;

    // Liste formatée des destinataires en copie ("Cc") d'origine.
    public string OriginalCc { get; set; } = string.Empty;

    // Horodatage de réception d'origine.
    public DateTimeOffset ReceivedAt { get; set; }

    // Corps en texte brut de l'email d'origine.
    public string TextBody { get; set; } = string.Empty;

    // Corps HTML complet de l'email d'origine (si disponible).
    public string HtmlBody { get; set; } = string.Empty;

    // Indique si le corps principal est au format HTML.
    public bool IsHtml { get; set; }

    // Liste complète des pièces jointes et images intégrées extraites.
    public List<ExtractedAttachment> Attachments { get; set; } = new();

    /// <summary>
    /// Crée une copie légère partageant les métadonnées et le corps, avec une liste personnalisée de pièces jointes.
    /// </summary>
    public ExtractedEmailContent CloneWithAttachments(IEnumerable<ExtractedAttachment> attachments)
    {
        return new ExtractedEmailContent
        {
            EntryId = EntryId,
            StoreId = StoreId,
            FolderPath = FolderPath,
            Subject = Subject,
            SenderName = SenderName,
            SenderEmail = SenderEmail,
            OriginalTo = OriginalTo,
            OriginalCc = OriginalCc,
            ReceivedAt = ReceivedAt,
            TextBody = TextBody,
            HtmlBody = HtmlBody,
            IsHtml = IsHtml,
            Attachments = attachments.ToList()
        };
    }
}
