// Déclaration de l'espace de noms dédié aux énumérations du domaine.
namespace RelaisOutlook.Domain.Enums;

/// <summary>
/// Identifie le fournisseur OAuth 2.0 utilisé pour connecter un compte expéditeur via le navigateur (compatible 2FA/MFA).
/// </summary>
public enum OAuthMailProvider
{
    // Microsoft : Outlook.com, Hotmail, Live et Microsoft 365 / Exchange Online (envoi via Microsoft Graph API).
    Microsoft = 0,

    // Google : Gmail et Google Workspace (envoi via Gmail REST API).
    Google = 1
}

