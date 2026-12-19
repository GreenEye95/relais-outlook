// Déclaration de l'espace de noms dédié aux modèles de la couche Application.
namespace RelaisOutlook.Application.Models;

/// <summary>
/// Regroupe les paramètres validés dans la fenêtre modale de redirection par lot d'archives / .pst.
/// </summary>
public sealed class BatchForwardOptions
{
    // Liste ordonnée des identifiants MAPI des emails à rediriger dans ce lot.
    public IReadOnlyList<string> EntryIds { get; init; } = Array.Empty<string>();

    // Indique s'il faut marquer chaque message d'origine comme lu après son transfert.
    public bool MarkAsRead { get; init; } = true;

    // Indique s'il faut ignorer les emails déjà transférés précédemment.
    public bool SkipAlreadyForwarded { get; init; } = true;
}

/// <summary>
/// Représente un fichier texte destiné à être empaqueté dans une archive .zip exportée.
/// </summary>
public sealed class ExportBundleEntry
{
    // Chemin relatif du fichier à l'intérieur de l'archive .zip (ex. "LISEZMOI.txt").
    public string RelativePath { get; init; } = string.Empty;

    // Contenu texte UTF-8 complet du fichier.
    public string Content { get; init; } = string.Empty;
}

/// <summary>
/// Représente les paramètres nécessaires pour monter un fichier .pst local.
/// </summary>
public sealed class MountPstRequest
{
    // Nom court du fichier .pst (ex. "Archives_2022.pst").
    public string FileName { get; init; } = string.Empty;

    // Chemin absolu vers le fichier .pst sur la machine Windows.
    public string FilePath { get; init; } = string.Empty;

    // Taille du fichier .pst sur disque en mégaoctets (0 si inconnue avant lecture MAPI).
    public long SizeMB { get; init; }

    // Indique si le fichier .pst doit être démonté automatiquement après redirection complète.
    public bool UnmountAfterForward { get; init; }
}
