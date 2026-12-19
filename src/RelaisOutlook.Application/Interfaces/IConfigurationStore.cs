// Importation de l'agrégat de configuration persistée.
using RelaisOutlook.Domain.Entities;

// Déclaration de l'espace de noms dédié aux interfaces de la couche Application.
namespace RelaisOutlook.Application.Interfaces;

/// <summary>
/// Contrat de persistance locale de la configuration utilisateur (fichier JSON dans le profil utilisateur sans droits admin).
/// </summary>
public interface IConfigurationStore
{
    /// <summary>
    /// Retourne le chemin absolu du fichier de configuration utilisé sur le disque.
    /// </summary>
    string ConfigurationFilePath { get; }

    /// <summary>
    /// Charge la configuration enregistrée, ou crée une configuration par défaut si le fichier est absent ou illisible.
    /// </summary>
    /// <param name="cancellationToken">Jeton d'annulation asynchrone.</param>
    /// <returns>L'objet <see cref="AppConfiguration"/> prêt à l'emploi.</returns>
    Task<AppConfiguration> LoadAsync(CancellationToken cancellationToken = default);

    /// <summary>
    /// Enregistre de façon atomique la configuration utilisateur complète sur disque.
    /// </summary>
    /// <param name="configuration">Configuration à sauvegarder.</param>
    /// <param name="cancellationToken">Jeton d'annulation asynchrone.</param>
    Task SaveAsync(AppConfiguration configuration, CancellationToken cancellationToken = default);
}
