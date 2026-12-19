// Déclaration de l'espace de noms dédié aux entités du domaine.
namespace RelaisOutlook.Domain.Entities;

/// <summary>
/// Représente un fichier d'archive Outlook local (.pst) suivi et éventuellement monté dans MAPI.
/// </summary>
public sealed class PstArchiveFile
{
    // Identifiant interne unique du fichier .pst dans la configuration locale.
    public string Id { get; set; } = string.Empty;

    // Nom court du fichier avec son extension (ex. "Archives_Comptabilite_2025.pst").
    public string FileName { get; set; } = string.Empty;

    // Chemin absolu Windows vers le fichier .pst sur le disque local ou réseau.
    public string FilePath { get; set; } = string.Empty;

    // Taille approximative du fichier .pst exprimée en mégaoctets (Mo).
    public long SizeMB { get; set; }

    // Indique si le fichier .pst est actuellement monté dans la session Outlook MAPI.
    public bool Mounted { get; set; }

    // Identifiant du magasin MAPI (StoreID) associé une fois le fichier monté.
    public string? StoreId { get; set; }

    // Nombre total d'éléments recensés dans le fichier .pst lors du dernier scan.
    public int ItemCount { get; set; }

    // Nombre d'emails encore en attente de redirection dans ce fichier .pst.
    public int PendingCount { get; set; }

    // Date et heure UTC d'ajout du fichier .pst dans la liste suivie.
    public DateTimeOffset AddedAt { get; set; } = DateTimeOffset.UtcNow;

    // Indique si le fichier .pst doit être automatiquement démonté (RemoveStore) après redirection complète.
    public bool UnmountAfterForward { get; set; }

    /// <summary>
    /// Crée une copie indépendante de la fiche fichier .pst.
    /// </summary>
    /// <returns>Une nouvelle instance <see cref="PstArchiveFile"/> clonée.</returns>
    public PstArchiveFile Clone()
    {
        // Instancie et retourne un clone exact de chaque propriété.
        return new PstArchiveFile
        {
            // Copie l'identifiant interne.
            Id = Id,
            // Copie le nom de fichier.
            FileName = FileName,
            // Copie le chemin complet.
            FilePath = FilePath,
            // Copie la taille en mégaoctets.
            SizeMB = SizeMB,
            // Copie l'état de montage.
            Mounted = Mounted,
            // Copie l'identifiant du magasin MAPI lié.
            StoreId = StoreId,
            // Copie le nombre total d'éléments.
            ItemCount = ItemCount,
            // Copie le nombre d'éléments en attente.
            PendingCount = PendingCount,
            // Copie la date d'ajout.
            AddedAt = AddedAt,
            // Copie l'option de démontage automatique.
            UnmountAfterForward = UnmountAfterForward
        };
    }
}
