// Importation de l'énumération des fournisseurs OAuth du domaine.
using RelaisOutlook.Domain.Enums;

// Déclaration de l'espace de noms dédié aux modèles de la couche Application.
namespace RelaisOutlook.Application.Models;

/// <summary>
/// Résultat complet d'une authentification OAuth 2.0 PKCE effectuée dans le navigateur système (compatible 2FA/MFA).
/// </summary>
public sealed class OAuthSignInResult
{
    public bool Ok { get; init; }
    public string Message { get; init; } = string.Empty;
    public OAuthMailProvider Provider { get; init; }
    public string ConnectedEmail { get; init; } = string.Empty;
    public string ConnectedName { get; init; } = string.Empty;
    public string AccessTokenProtected { get; init; } = string.Empty;
    public string RefreshTokenProtected { get; init; } = string.Empty;
    public DateTimeOffset? ExpiresAt { get; init; }
    public string ClientId { get; init; } = string.Empty;
    public string ClientSecretProtected { get; init; } = string.Empty;
    public string TenantId { get; init; } = "common";

    public static OAuthSignInResult Failure(OAuthMailProvider provider, string message) => new()
    {
        Ok = false,
        Provider = provider,
        Message = message
    };
}

/// <summary>
/// Identifiants d'application OAuth facultatifs pré-déployés via un fichier <c>oauth-defaults.json</c>
/// (permet à un administrateur ou éditeur de fournir une expérience 1-clic sans aucune saisie de Client ID).
/// </summary>
public sealed class OAuthDefaultClientConfig
{
    public string MicrosoftClientId { get; set; } = string.Empty;
    public string MicrosoftTenantId { get; set; } = "common";
    public string GoogleClientId { get; set; } = string.Empty;
    public string GoogleClientSecret { get; set; } = string.Empty;

    public bool HasMicrosoftDefaults => !string.IsNullOrWhiteSpace(MicrosoftClientId);
    public bool HasGoogleDefaults => !string.IsNullOrWhiteSpace(GoogleClientId);
}

