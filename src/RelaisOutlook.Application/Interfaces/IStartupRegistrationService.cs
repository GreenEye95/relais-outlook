// Importation du résultat standardisé d'opération.
using RelaisOutlook.Application.Models;
// Importation de la stratégie de démarrage sans droits administrateur.
using RelaisOutlook.Domain.Enums;

// Déclaration de l'espace de noms dédié aux interfaces de la couche Application.
namespace RelaisOutlook.Application.Interfaces;

/// <summary>
/// Gère l'inscription et la suppression du démarrage automatique de session Windows sans droits administrateur.
/// </summary>
public interface IStartupRegistrationService
{
    /// <summary>
    /// Active ou désactive le lancement automatique de Relais Outlook à l'ouverture de session utilisateur.
    /// </summary>
    /// <param name="enabled">True pour activer le démarrage automatique, false pour le retirer.</param>
    /// <param name="startMinimized">True pour lancer l'application discrètement dans la zone de notification (--hidden).</param>
    /// <param name="strategy">Méthode sans droits admin à privilégier (dossier Startup utilisateur et/ou HKCU\Run).</param>
    /// <param name="cancellationToken">Jeton d'annulation asynchrone.</param>
    /// <returns>Un résultat indiquant la méthode appliquée ou la cause d'un éventuel refus système.</returns>
    Task<OperationResult> ConfigureStartupAsync(
        bool enabled,
        bool startMinimized,
        StartupRegistrationStrategy strategy,
        CancellationToken cancellationToken = default);

    /// <summary>
    /// Vérifie si une inscription de démarrage automatique utilisateur est actuellement présente sur la machine.
    /// </summary>
    /// <returns>True si au moins une entrée utilisateur (dossier Startup ou HKCU\Run) est active.</returns>
    bool IsStartupEnabled();
}
