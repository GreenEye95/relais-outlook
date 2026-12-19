// Déclaration de l'espace de noms dédié aux objets valeur du domaine.
namespace RelaisOutlook.Domain.ValueObjects;

/// <summary>
/// Encapsule le résultat de l'analyse et de la validation d'une saisie groupée d'adresses email.
/// </summary>
public sealed class EmailBatchValidationResult
{
    // Liste des adresses email valides, normalisées et prêtes à être ajoutées.
    public IReadOnlyList<string> ValidEmails { get; init; } = Array.Empty<string>();

    // Liste des jetons rejetés car leur syntaxe email est invalide.
    public IReadOnlyList<string> InvalidTokens { get; init; } = Array.Empty<string>();

    // Liste des adresses déjà présentes dans la configuration ou dupliquées dans la saisie.
    public IReadOnlyList<string> DuplicateTokens { get; init; } = Array.Empty<string>();

    // Indique si la validation globale est exploitable (au moins une adresse valide et zéro erreur bloquante).
    public bool IsSuccess => InvalidTokens.Count == 0 && ValidEmails.Count > 0;

    // Message d'erreur lisible en français décrivant la raison d'un éventuel refus.
    public string? ErrorMessage { get; init; }
}
