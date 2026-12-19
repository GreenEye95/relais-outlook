// Déclaration de l'espace de noms dédié aux entités du domaine.
namespace RelaisOutlook.Domain.Entities;

/// <summary>
/// Représente une entrée de journal émise par l'écoute temps réel ou les opérations système.
/// </summary>
public sealed class ListenerEventLog
{
    // Identifiant unique de l'événement journalisé.
    public string Id { get; set; } = Guid.NewGuid().ToString("N");

    // Horodatage UTC exact de création de l'événement.
    public DateTimeOffset Timestamp { get; set; } = DateTimeOffset.UtcNow;

    // Catégorie textuelle de l'événement ("new_mail", "forwarded", "archive_batch", "scan", "system", "error").
    public string EventType { get; set; } = "system";

    // Titre court décrivant l'événement.
    public string Title { get; set; } = string.Empty;

    // Détail lisible (ex. expéditeur et objet du message traité).
    public string Detail { get; set; } = string.Empty;

    // Identifiant MAPI facultatif du message concerné.
    public string? EntryId { get; set; }

    // Liste facultative des adresses destinataires concernées.
    public List<string> Recipients { get; set; } = new();
}
