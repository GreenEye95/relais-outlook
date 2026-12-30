// Déclaration de l'espace de noms dédié aux entités du domaine.
namespace RelaisOutlook.Domain.Entities;

/// <summary>
/// Représente un compte d'envoi configuré dans Microsoft Outlook sur la machine (Session.Accounts).
/// </summary>
public sealed class OutlookAccount
{
    // Nom d'affichage du compte dans Outlook.
    public string DisplayName { get; set; } = string.Empty;

    // Adresse email SMTP du compte (ex. "prenom.nom@entreprise.fr").
    public string SmtpAddress { get; set; } = string.Empty;

    // Type technique du compte détecté dans Outlook (Exchange, IMAP, POP3, Autre).
    public string AccountType { get; set; } = string.Empty;

    // StoreID MAPI du magasin de livraison associé à ce compte, lorsqu'il est disponible.
    public string DeliveryStoreId { get; set; } = string.Empty;

    // Libellé synthétique pour les listes déroulantes de l'interface.
    public string Label => string.IsNullOrWhiteSpace(DisplayName) || string.Equals(DisplayName, SmtpAddress, StringComparison.OrdinalIgnoreCase)
        ? $"{SmtpAddress} ({AccountType})"
        : $"{DisplayName} — {SmtpAddress} ({AccountType})";
}

