// Déclaration de l'espace de noms dédié aux entités du domaine.
namespace RelaisOutlook.Domain.Entities;

/// <summary>
/// Représente un dossier ou sous-dossier MAPI appartenant à un magasin Outlook.
/// </summary>
public sealed class OutlookFolder
{
    // Identifiant unique MAPI du dossier (EntryID).
    public string Id { get; set; } = string.Empty;

    // Identifiant du magasin parent (StoreID) auquel appartient ce dossier.
    public string StoreId { get; set; } = string.Empty;

    // Nom court du dossier (ex. "Boîte de réception").
    public string Name { get; set; } = string.Empty;

    // Chemin hiérarchique complet dans Outlook (ex. "\\direction@atelier-nord.fr\Boîte de réception").
    public string FullPath { get; set; } = string.Empty;

    // Nombre total d'éléments stockés dans ce dossier.
    public int ItemCount { get; set; }

    // Nombre d'éléments non lus présents dans ce dossier.
    public int UnreadCount { get; set; }

    // Indique si le dossier appartient à une archive en ligne, un .pst ou porte un nom d'archive.
    public bool IsArchive { get; set; }

    // Étiquette d'année facultative extraite ou associée à un dossier d'archive (ex. "2025").
    public string? YearTag { get; set; }
}
