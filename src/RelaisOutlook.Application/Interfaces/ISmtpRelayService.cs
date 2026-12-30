// Importation des modèles de résultats et entités du domaine.
using RelaisOutlook.Application.Models;
using RelaisOutlook.Domain.Entities;

// Déclaration de l'espace de noms dédié aux contrats d'abstraction de la couche Application.
namespace RelaisOutlook.Application.Interfaces;

/// <summary>
/// Envoie un email préalablement extrait d'Outlook via un compte email externe configuré en SMTP sécurisé TLS.
/// </summary>
public interface ISmtpRelayService
{
    /// <summary>
    /// Reconstruit l'email extrait (HTML/texte, images intégrées et pièces jointes) et l'envoie via le serveur SMTP configuré.
    /// </summary>
    Task<OperationResult> SendExtractedEmailAsync(
        ExtractedEmailContent email,
        SenderRelayConfig senderConfig,
        IReadOnlyList<string> recipients,
        bool includeAttachments = true,
        CancellationToken cancellationToken = default);

    /// <summary>
    /// Envoie un message de diagnostic pour valider immédiatement la connexion et l'authentification SMTP.
    /// </summary>
    Task<OperationResult> TestConnectionAsync(
        SenderRelayConfig senderConfig,
        string testRecipientEmail,
        CancellationToken cancellationToken = default);
}

