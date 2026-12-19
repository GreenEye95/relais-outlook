// Déclaration de l'espace de noms dédié aux énumérations du domaine.
namespace RelaisOutlook.Domain.Enums;

/// <summary>
/// Détermine la méthode utilisée pour enregistrer le démarrage automatique de session Windows sans droits administrateur.
/// </summary>
public enum StartupRegistrationStrategy
{
    // Utilise le dossier Démarrage utilisateur (%APPDATA%\...\Startup) avec repli automatique sur HKCU\Run si besoin.
    StartupFolderWithRegistryFallback = 0,

    // Utilise exclusivement le dossier Démarrage utilisateur (recommandé si le registre est verrouillé par GPO).
    UserStartupFolderOnly = 1,

    // Utilise exclusivement la clé de registre utilisateur HKCU\Software\Microsoft\Windows\CurrentVersion\Run.
    CurrentUserRegistryRunOnly = 2
}
