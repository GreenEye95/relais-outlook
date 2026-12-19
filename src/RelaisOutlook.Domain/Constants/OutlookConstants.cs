// Déclaration de l'espace de noms dédié aux constantes métier du domaine Relais Outlook.
namespace RelaisOutlook.Domain.Constants;

/// <summary>
/// Centralise toutes les constantes métier et techniques afin d'éliminer les valeurs magiques (règle Clean Code).
/// </summary>
public static class OutlookConstants
{
    // Code numérique Outlook MAPI identifiant un email standard (olMail / IPM.Note).
    public const int StandardMailMessageClass = 43;

    // Nom de la catégorie Outlook posée sur un email déjà transféré pour éviter les doublons.
    public const string ForwardedCategoryTag = "RelaisOutlookTransfere";

    // Port TCP local par défaut utilisé pour le pont HTTP facultatif sur l'interface de bouclage 127.0.0.1.
    public const int DefaultLocalAgentPort = 47891;

    // Adresse URL complète par défaut du pont HTTP local sans droits administrateur.
    public const string DefaultLocalAgentUrl = "http://127.0.0.1:47891";

    // Intervalle de veille par défaut en secondes pour la surveillance / boucle de sécurité.
    public const int DefaultPollingIntervalSeconds = 60;

    // Borne minimale autorisée en secondes pour l'intervalle de veille.
    public const int MinimumPollingIntervalSeconds = 5;

    // Borne maximale autorisée en secondes pour l'intervalle de veille.
    public const int MaximumPollingIntervalSeconds = 600;

    // Nombre maximal d'emails analysés par dossier lors d'un scan MAPI pour garantir la réactivité.
    public const int MaxEmailsScannedPerFolder = 80;

    // Longueur maximale en caractères de l'aperçu textuel extrait du corps d'un email.
    public const int EmailPreviewMaxLength = 140;

    // Nom de l'application utilisé pour le dossier de données local et les entrées de démarrage Windows.
    public const string ApplicationName = "RelaisOutlook";

    // Libellé affiché à l'utilisateur dans les titres de fenêtres et notifications.
    public const string ApplicationDisplayName = "Relais Outlook";

    // Argument en ligne de commande permettant un lancement discret dans la zone de notification.
    public const string HiddenLaunchArgument = "--hidden";

    // Extension attendue pour les fichiers d'archives Outlook locales.
    public const string PstFileExtension = ".pst";

    // Nom de l'entrée de démarrage dans le registre utilisateur HKCU\...\Run et le dossier Startup.
    public const string StartupEntryName = "RelaisOutlook";

    // Nom du fichier JSON stockant la configuration utilisateur dans LocalApplicationData.
    public const string ConfigFileName = "config.json";

    // Délai d'affichage en millisecondes d'une notification bandeau dans l'interface.
    public const int NoticeDisplayDurationMs = 4500;
}
