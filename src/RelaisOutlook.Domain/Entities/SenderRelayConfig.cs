// Importation des énumérations et du validateur email du domaine.
using RelaisOutlook.Domain.Enums;
using RelaisOutlook.Domain.Services;

// Déclaration de l'espace de noms dédié aux entités du domaine.
namespace RelaisOutlook.Domain.Entities;

/// <summary>
/// Paramètres présélectionnés d'un fournisseur email connu (SMTP auto-configuré, aide 2FA permanente et OAuth éventuel).
/// </summary>
public sealed record SmtpProviderPreset(
    string ProviderName,
    string Host,
    int Port,
    bool UseSsl,
    OAuthMailProvider? RecommendedOAuthProvider = null,
    string? AppPasswordHelpUrl = null,
    string? AppPasswordInstructions = null);

/// <summary>
/// Persiste le choix du compte email responsable de l'envoi des messages transférés
/// (automatique, compte Outlook, connexion navigateur OAuth 2.0 avec 2FA, ou compte SMTP auto-configuré).
/// </summary>
public sealed class SenderRelayConfig
{
    // Mode d'envoi choisi par l'utilisateur.
    public SenderRelayMode Mode { get; set; } = SenderRelayMode.AutoOriginAccount;

    // === Mode 2 : Compte Outlook présent sur la machine ===
    public string OutlookAccountEmail { get; set; } = string.Empty;

    // === Mode 3 : Connexion navigateur OAuth 2.0 PKCE (2FA/MFA natif) ===
    public OAuthMailProvider OAuthProvider { get; set; } = OAuthMailProvider.Microsoft;
    public string OAuthClientId { get; set; } = string.Empty;
    public string OAuthClientSecretProtected { get; set; } = string.Empty;
    public string OAuthTenantId { get; set; } = "common";
    public string OAuthConnectedEmail { get; set; } = string.Empty;
    public string OAuthConnectedName { get; set; } = string.Empty;
    public string OAuthAccessTokenProtected { get; set; } = string.Empty;
    public string OAuthRefreshTokenProtected { get; set; } = string.Empty;
    public DateTimeOffset? OAuthTokenExpiresAt { get; set; }

    // === Mode 4 : Compte SMTP externe (auto-configuré ou personnalisé) ===
    public string SmtpFromEmail { get; set; } = string.Empty;
    public string SmtpDisplayName { get; set; } = string.Empty;
    public string SmtpHost { get; set; } = string.Empty;
    public int SmtpPort { get; set; } = 587;
    public bool SmtpUseSsl { get; set; } = true;
    public string SmtpUsername { get; set; } = string.Empty;
    public string SmtpPasswordProtected { get; set; } = string.Empty;

    /// <summary>
    /// Indique si une session OAuth navigateur est actuellement connectée avec un jeton valide ou renouvelable.
    /// </summary>
    public bool IsOAuthConnected =>
        !string.IsNullOrWhiteSpace(OAuthConnectedEmail)
        && (!string.IsNullOrWhiteSpace(OAuthRefreshTokenProtected) || !string.IsNullOrWhiteSpace(OAuthAccessTokenProtected));

    /// <summary>
    /// Crée une copie indépendante de cette configuration d'envoi.
    /// </summary>
    public SenderRelayConfig Clone()
    {
        return new SenderRelayConfig
        {
            Mode = Mode,
            OutlookAccountEmail = OutlookAccountEmail,
            OAuthProvider = OAuthProvider,
            OAuthClientId = OAuthClientId,
            OAuthClientSecretProtected = OAuthClientSecretProtected,
            OAuthTenantId = OAuthTenantId,
            OAuthConnectedEmail = OAuthConnectedEmail,
            OAuthConnectedName = OAuthConnectedName,
            OAuthAccessTokenProtected = OAuthAccessTokenProtected,
            OAuthRefreshTokenProtected = OAuthRefreshTokenProtected,
            OAuthTokenExpiresAt = OAuthTokenExpiresAt,
            SmtpFromEmail = SmtpFromEmail,
            SmtpDisplayName = SmtpDisplayName,
            SmtpHost = SmtpHost,
            SmtpPort = SmtpPort,
            SmtpUseSsl = SmtpUseSsl,
            SmtpUsername = SmtpUsername,
            SmtpPasswordProtected = SmtpPasswordProtected
        };
    }

    /// <summary>
    /// Vérifie si la configuration d'expéditeur choisie est complète et prête pour envoyer un email.
    /// </summary>
    public bool IsValidForSending(out string? errorMessage)
    {
        if (Mode == SenderRelayMode.AutoOriginAccount)
        {
            errorMessage = null;
            return true;
        }

        if (Mode == SenderRelayMode.SpecificOutlookAccount)
        {
            if (string.IsNullOrWhiteSpace(OutlookAccountEmail) || !EmailAddressValidator.IsValidEmail(OutlookAccountEmail))
            {
                errorMessage = "Sélectionnez ou saisissez une adresse email Outlook valide comme compte expéditeur.";
                return false;
            }

            errorMessage = null;
            return true;
        }

        if (Mode == SenderRelayMode.OAuthBrowserAccount)
        {
            if (!IsOAuthConnected)
            {
                errorMessage = "Connectez votre compte Microsoft ou Google dans le navigateur avant d'activer l'envoi.";
                return false;
            }

            if (string.IsNullOrWhiteSpace(OAuthClientId))
            {
                errorMessage = "Client ID OAuth manquant pour renouveler la session. Reconnectez le compte dans Redirections & Règles.";
                return false;
            }

            errorMessage = null;
            return true;
        }

        // Validation du mode SMTP externe.
        if (string.IsNullOrWhiteSpace(SmtpFromEmail) || !EmailAddressValidator.IsValidEmail(SmtpFromEmail))
        {
            errorMessage = "Saisissez une adresse email d'envoi valide (ex. mon.compte@yahoo.fr).";
            return false;
        }

        if (string.IsNullOrWhiteSpace(SmtpHost))
        {
            errorMessage = "Saisissez l'adresse du serveur SMTP (ou utilisez une adresse connue comme Yahoo, iCloud, OVH, Orange, Free).";
            return false;
        }

        if (SmtpPort is < 1 or > 65535)
        {
            errorMessage = "Le port SMTP doit être compris entre 1 et 65535 (587 recommandé).";
            return false;
        }

        errorMessage = null;
        return true;
    }

    /// <summary>
    /// Propose automatiquement les paramètres SMTP et le fournisseur OAuth recommandé d'après le domaine d'une adresse email.
    /// </summary>
    public static SmtpProviderPreset? TrySuggestSmtpPreset(string? email)
    {
        if (string.IsNullOrWhiteSpace(email))
        {
            return null;
        }

        int atIndex = email.LastIndexOf('@');
        if (atIndex < 0 || atIndex >= email.Length - 1)
        {
            return null;
        }

        string domain = email[(atIndex + 1)..].Trim().ToLowerInvariant();
        return domain switch
        {
            "gmail.com" or "googlemail.com" => new SmtpProviderPreset(
                "Google Gmail", "smtp.gmail.com", 587, true,
                RecommendedOAuthProvider: null,
                AppPasswordHelpUrl: "https://myaccount.google.com/apppasswords",
                AppPasswordInstructions: "1. Cliquez sur le bouton ci-dessous pour ouvrir vos mots de passe d'application Google → 2. Tapez « Relais Outlook » puis cliquez sur Créer → 3. Copiez-collez le code de 16 lettres dans le champ Mot de passe (permanent, ne se déconnecte jamais, zéro Google Cloud)."),

            "outlook.com" or "outlook.fr" or "hotmail.com" or "hotmail.fr" or "live.com" or "live.fr" or "msn.com" => new SmtpProviderPreset(
                "Microsoft Outlook / Hotmail", "smtp-mail.outlook.com", 587, true,
                RecommendedOAuthProvider: OAuthMailProvider.Microsoft,
                AppPasswordHelpUrl: "https://account.live.com/proofs/manage/additional",
                AppPasswordInstructions: "Conseil le plus simple : ajoutez ce compte dans Outlook Classic (Fichier → Ajouter un compte) puis choisissez « Compte connecté dans Outlook » (2FA native, permanent). Sinon, utilisez un mot de passe d'application Microsoft."),

            _ when domain.EndsWith(".onmicrosoft.com", StringComparison.Ordinal) => new SmtpProviderPreset(
                "Microsoft 365", "smtp.office365.com", 587, true,
                RecommendedOAuthProvider: OAuthMailProvider.Microsoft,
                AppPasswordHelpUrl: "https://mysignins.microsoft.com/security-info",
                AppPasswordInstructions: "Conseil le plus simple : utilisez le mode « Compte connecté dans Outlook » si ce compte Microsoft 365 est déjà dans Outlook Classic (2FA native, permanent, sans SMTP AUTH)."),

            "yahoo.com" or "yahoo.fr" or "ymail.com" => new SmtpProviderPreset(
                "Yahoo Mail", "smtp.mail.yahoo.com", 587, true,
                RecommendedOAuthProvider: null,
                AppPasswordHelpUrl: "https://login.yahoo.com/myaccount/security/app-password",
                AppPasswordInstructions: "1. Cliquez sur le bouton ci-dessous pour ouvrir la page Sécurité Yahoo → 2. Générez un mot de passe d'application pour « Relais Outlook » → 3. Collez-le dans le champ Mot de passe (permanent, fonctionne avec 2FA)."),

            "icloud.com" or "me.com" or "mac.com" => new SmtpProviderPreset(
                "Apple iCloud Mail", "smtp.mail.me.com", 587, true,
                RecommendedOAuthProvider: null,
                AppPasswordHelpUrl: "https://account.apple.com/account/manage",
                AppPasswordInstructions: "1. Cliquez sur le bouton ci-dessous → Connexion et sécurité → Mots de passe pour application → 2. Cliquez sur « + » pour « Relais Outlook » → 3. Collez le code généré dans le champ Mot de passe (permanent)."),

            "orange.fr" or "wanadoo.fr" => new SmtpProviderPreset("Orange", "smtp.orange.fr", 587, true),
            "free.fr" => new SmtpProviderPreset("Free", "smtp.free.fr", 587, true),
            "sfr.fr" or "neuf.fr" => new SmtpProviderPreset("SFR", "smtp.sfr.fr", 587, true),
            "laposte.net" => new SmtpProviderPreset("La Poste", "smtp.laposte.net", 587, true),
            "ovh.net" or "ovh.fr" => new SmtpProviderPreset("OVHcloud", "ssl0.ovh.net", 587, true),
            "gmx.fr" or "gmx.com" => new SmtpProviderPreset("GMX", "mail.gmx.com", 587, true),
            "zoho.com" or "zoho.eu" => new SmtpProviderPreset("Zoho Mail", "smtp.zoho.eu", 587, true),
            "fastmail.com" or "fastmail.fm" => new SmtpProviderPreset("Fastmail", "smtp.fastmail.com", 587, true),
            _ => null
        };
    }
}
