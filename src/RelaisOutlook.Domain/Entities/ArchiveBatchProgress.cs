// Déclaration de l'espace de noms dédié aux entités du domaine.
namespace RelaisOutlook.Domain.Entities;

/// <summary>
/// Suit en temps réel l'avancement d'un lot de redirection d'emails d'archives ou de fichiers .pst.
/// </summary>
public sealed class ArchiveBatchProgress
{
    // Indique si un traitement par lot est actuellement en cours d'exécution.
    public bool Active { get; set; }

    // Indique si le traitement par lot a été mis en pause par l'utilisateur.
    public bool Paused { get; set; }

    // Nombre total de messages planifiés dans le lot.
    public int Total { get; set; }

    // Nombre de messages déjà traités (réussis + ignorés + en erreur).
    public int Processed { get; set; }

    // Nombre de messages transférés avec succès.
    public int Succeeded { get; set; }

    // Nombre de messages ignorés (déjà transférés ou exclus par règle).
    public int Skipped { get; set; }

    // Nombre de messages ayant provoqué une erreur lors du transfert.
    public int Failed { get; set; }

    // Objet du message actuellement en cours de traitement.
    public string CurrentSubject { get; set; } = string.Empty;

    // Horodatage UTC de démarrage du lot.
    public DateTimeOffset StartedAt { get; set; } = DateTimeOffset.UtcNow;

    // Calcule le pourcentage entier d'avancement compris entre 0 et 100.
    public int ProgressPercent => Total > 0 ? (int)Math.Round((double)Processed / Total * 100d) : 0;
}
