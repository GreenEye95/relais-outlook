// Importation des constantes pour l'URL locale par défaut.
using RelaisOutlook.Domain.Constants;
// Importation de l'énumération des modes de connexion.
using RelaisOutlook.Domain.Enums;

// Déclaration de l'espace de noms dédié aux entités du domaine.
namespace RelaisOutlook.Domain.Entities;

/// <summary>
/// Décrit les informations techniques de l'environnement détecté (OS, Outlook, profil MAPI, runtime .NET).
/// </summary>
public sealed class SystemEnvironmentInfo
{
    // Libellé du système d'exploitation (ex. "Microsoft Windows 11 Professionnel").
    public string PlatformLabel { get; set; } = string.Empty;

    // Version d'Outlook Desktop détectée ou message de diagnostic.
    public string OutlookVersion { get; set; } = string.Empty;

    // Nom du profil MAPI actif dans Microsoft Outlook.
    public string MapiProfile { get; set; } = string.Empty;

    // Version du runtime .NET exécutant l'application.
    public string RuntimeVersion { get; set; } = string.Empty;

    // Indique si l'accès COM natif vers Outlook Desktop est disponible et fonctionnel.
    public bool ComAvailable { get; set; }

    // Mode de connexion actif (COM natif Windows, agent HTTP local ou déconnecté).
    public ConnectionMode Mode { get; set; } = ConnectionMode.Disconnected;

    // URL du pont HTTP local associé (ex. "http://127.0.0.1:47891").
    public string AgentUrl { get; set; } = OutlookConstants.DefaultLocalAgentUrl;
}
