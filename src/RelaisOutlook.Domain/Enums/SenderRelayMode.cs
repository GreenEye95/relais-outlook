// Déclaration de l'espace de noms dédié aux énumérations du domaine.
namespace RelaisOutlook.Domain.Enums;

/// <summary>
/// Définit quel compte email est responsable de l'envoi des messages transférés.
/// </summary>
public enum SenderRelayMode
{
    // Utilise automatiquement la boîte Outlook qui a reçu l'email (transfert natif Outlook).
    AutoOriginAccount = 0,

    // Extrait l'email complet puis le renvoie via un compte Outlook spécifique présent sur la machine
    // (ou une adresse Exchange « Envoyer de la part de » saisie manuellement).
    SpecificOutlookAccount = 1,

    // Extrait l'email complet puis l'envoie via un compte connecté dans le navigateur (OAuth 2.0 PKCE + 2FA) :
    // Microsoft Graph (Outlook.com, Hotmail, Microsoft 365) ou Gmail API (Gmail, Google Workspace).
    OAuthBrowserAccount = 2,

    // Extrait l'email complet (en-têtes, HTML/texte, images intégrées et pièces jointes) puis
    // l'envoie via un compte email externe configuré automatiquement ou manuellement en SMTP sécurisé TLS.
    ExternalSmtpAccount = 3
}
