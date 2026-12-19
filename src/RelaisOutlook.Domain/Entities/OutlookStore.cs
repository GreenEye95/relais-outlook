// Importation des énumérations du domaine pour qualifier le type de magasin.
using RelaisOutlook.Domain.Enums;

// Déclaration de l'espace de noms dédié aux entités du domaine.
namespace RelaisOutlook.Domain.Entities;

/// <summary>
/// Représente un magasin MAPI Outlook (boîte principale, archive en ligne ou fichier .pst local).
/// </summary>
public sealed class OutlookStore
{
    // Identifiant unique MAPI du magasin (StoreID).
    public string Id { get; set; } = string.Empty;

    // Nom d'affichage du magasin dans Outlook.
    public string DisplayName { get; set; } = string.Empty;

    // Adresse email principale ou libellé d'archive locale associé au magasin.
    public string EmailAddress { get; set; } = string.Empty;

    // Chemin du fichier local (.ost / .pst) ou description du magasin distant.
    public string FilePath { get; set; } = string.Empty;

    // Catégorie fonctionnelle du magasin (Principal, Archive en ligne ou PST).
    public StoreKind StoreKind { get; set; } = StoreKind.Primary;

    // Indique s'il s'agit du magasin par défaut du profil MAPI courant.
    public bool IsDefault { get; set; }

    // Taille du fichier magasin sur disque exprimée en mégaoctets.
    public long SizeMB { get; set; }

    // Nombre total de dossiers détectés dans ce magasin.
    public int FolderCount { get; set; }

    // Nombre total d'éléments contenus dans les dossiers scannés du magasin.
    public int TotalItems { get; set; }

    // Nombre total d'éléments non lus dans les dossiers scannés du magasin.
    public int UnreadCount { get; set; }
}
