// Déclaration de l'espace de noms dédié aux modèles de la couche Application.
namespace RelaisOutlook.Application.Models;

/// <summary>
/// Décrit le résultat unitaire du transfert d'un email identifié par son EntryID MAPI.
/// </summary>
public sealed class ForwardEmailItemResult
{
    // Identifiant MAPI unique du message traité.
    public string EntryId { get; init; } = string.Empty;

    // Indique si le transfert via Outlook (Forward + Send) a réussi.
    public bool Ok { get; init; }

    // Message d'erreur détaillé en cas d'échec pour ce message précis.
    public string? Error { get; init; }
}
