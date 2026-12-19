// Déclaration de l'espace de noms dédié aux interfaces de la couche Application.
namespace RelaisOutlook.Application.Interfaces;

/// <summary>
/// Contrat optionnel permettant d'exposer le pont HTTP local sur 127.0.0.1 sans droits administrateur.
/// </summary>
public interface ILocalHttpAgentService : IDisposable
{
    /// <summary>
    /// Indique si le serveur HTTP local écoute actuellement sur le port configuré.
    /// </summary>
    bool IsRunning { get; }

    /// <summary>
    /// URL d'écoute active (ex. "http://127.0.0.1:47891").
    /// </summary>
    string ListeningUrl { get; }

    /// <summary>
    /// Démarre l'écoute HTTP locale sur l'interface de bouclage 127.0.0.1 uniquement.
    /// </summary>
    /// <param name="port">Port TCP local à ouvrir.</param>
    /// <param name="cancellationToken">Jeton d'annulation asynchrone.</param>
    Task StartAsync(int port, CancellationToken cancellationToken = default);

    /// <summary>
    /// Arrête proprement le serveur HTTP local.
    /// </summary>
    Task StopAsync();
}
