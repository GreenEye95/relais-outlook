// Importation des modèles applicatifs et des entités du domaine.
using RelaisOutlook.Application.Models;
using RelaisOutlook.Domain.Entities;
using RelaisOutlook.Domain.Enums;

// Déclaration de l'espace de noms dédié aux contrats d'abstraction de la couche Application.
namespace RelaisOutlook.Application.Interfaces;

/// <summary>
/// Gère l'authentification OAuth 2.0 PKCE dans le navigateur système (compatible 2FA/MFA, Authenticator, SMS, Passkeys)
/// ainsi que l'envoi direct des emails extraits via Microsoft Graph API ou Gmail REST API.
/// </summary>
public interface IOAuthBrowserRelayService
{
    /// <summary>
    /// Déclenché lorsqu'un jeton d'accès OAuth a été renouvelé silencieusement afin de persister les nouveaux jetons chiffrés.
    /// </summary>
    event EventHandler<SenderRelayConfig>? TokensRefreshed;

    /// <summary>
    /// Charge les identifiants OAuth facultatifs pré-déployés dans <c>oauth-defaults.json</c> s'il existe.
    /// </summary>
    OAuthDefaultClientConfig LoadBundledDefaults();

    /// <summary>
    /// Ouvre le navigateur par défaut sur la page officielle Microsoft ou Google, attend le retour loopback sécurisé
    /// et chiffre les jetons obtenus via Windows DPAPI.
    /// </summary>
    Task<OAuthSignInResult> SignInInBrowserAsync(
        OAuthMailProvider provider,
        string clientId,
        string? clientSecret,
        string? tenantId,
        string? loginHintEmail = null,
        CancellationToken cancellationToken = default);

    /// <summary>
    /// Envoie un email extrait d'Outlook via l'API officielle Microsoft Graph ou Gmail avec le compte OAuth connecté.
    /// </summary>
    Task<OperationResult> SendExtractedEmailAsync(
        ExtractedEmailContent email,
        SenderRelayConfig senderConfig,
        IReadOnlyList<string> recipients,
        bool includeAttachments = true,
        CancellationToken cancellationToken = default);

    /// <summary>
    /// Envoie un message de diagnostic pour valider immédiatement la session OAuth connectée.
    /// </summary>
    Task<OperationResult> TestConnectionAsync(
        SenderRelayConfig senderConfig,
        string testRecipientEmail,
        CancellationToken cancellationToken = default);
}

