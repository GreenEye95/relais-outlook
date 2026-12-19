// Déclaration de l'espace de noms dédié aux modèles de la couche Application.
namespace RelaisOutlook.Application.Models;

/// <summary>
/// Résultat générique standardisé d'une commande applicative (succès/échec + message utilisateur).
/// </summary>
public sealed class OperationResult
{
    // Indique si l'opération s'est achevée avec succès.
    public bool Ok { get; init; }

    // Message descriptif en français destiné à l'interface utilisateur ou aux journaux.
    public string Message { get; init; } = string.Empty;

    /// <summary>
    /// Crée un résultat positif accompagné d'un message de confirmation.
    /// </summary>
    /// <param name="message">Texte de confirmation à afficher.</param>
    /// <returns>Une instance <see cref="OperationResult"/> avec Ok = true.</returns>
    public static OperationResult Success(string message) => new() { Ok = true, Message = message };

    /// <summary>
    /// Crée un résultat d'échec accompagné d'un message explicatif.
    /// </summary>
    /// <param name="message">Texte d'erreur expliquant la cause de l'échec.</param>
    /// <returns>Une instance <see cref="OperationResult"/> avec Ok = false.</returns>
    public static OperationResult Failure(string message) => new() { Ok = false, Message = message };
}
