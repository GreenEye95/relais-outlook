// Importation des expressions régulières compilées.
using System.Text.RegularExpressions;
// Importation des constantes métier du domaine.
using RelaisOutlook.Domain.Constants;
// Importation des énumérations du domaine.
using RelaisOutlook.Domain.Enums;

// Déclaration de l'espace de noms dédié aux services purs du domaine.
namespace RelaisOutlook.Domain.Services;

/// <summary>
/// Classe de règles pures permettant d'identifier les magasins et dossiers d'archives ou fichiers .pst.
/// </summary>
public static partial class ArchiveFolderClassifier
{
    // Expression régulière détectant les noms de magasins d'archives (insensible à la casse).
    [GeneratedRegex(@"archive", RegexOptions.IgnoreCase | RegexOptions.Compiled | RegexOptions.CultureInvariant)]
    private static partial Regex ArchiveStoreNameRegex();

    // Expression régulière détectant les noms de dossiers d'archives (archive, ancien, historique).
    [GeneratedRegex(@"archive|ancien|historique", RegexOptions.IgnoreCase | RegexOptions.Compiled | RegexOptions.CultureInvariant)]
    private static partial Regex ArchiveFolderNameRegex();

    // Expression régulière extrayant une année sur 4 chiffres (2000-2099) depuis un nom de dossier.
    [GeneratedRegex(@"\b(20\d{2})\b", RegexOptions.Compiled | RegexOptions.CultureInvariant)]
    private static partial Regex YearTagRegex();

    /// <summary>
    /// Détermine si un chemin de magasin correspond à un fichier local Outlook .pst.
    /// </summary>
    /// <param name="filePath">Chemin du fichier magasin retourné par MAPI.</param>
    /// <returns>True si le chemin se termine par .pst, sinon false.</returns>
    public static bool IsPstFilePath(string? filePath)
    {
        // Vérifie la présence d'un chemin non vide se terminant par ".pst" (insensible à la casse).
        return !string.IsNullOrWhiteSpace(filePath)
            && filePath.Trim().EndsWith(OutlookConstants.PstFileExtension, StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>
    /// Détermine la catégorie (<see cref="StoreKind"/>) d'un magasin Outlook à partir de son nom et de son chemin.
    /// </summary>
    /// <param name="displayName">Nom affiché du magasin dans Outlook.</param>
    /// <param name="filePath">Chemin fichier du magasin MAPI.</param>
    /// <returns>Le type de magasin correspondant (Pst, Archive ou Primary).</returns>
    public static StoreKind ClassifyStore(string? displayName, string? filePath)
    {
        // Priorité 1 : tout fichier .pst local est classé en StoreKind.Pst.
        if (IsPstFilePath(filePath))
        {
            // Retourne le type fichier .pst.
            return StoreKind.Pst;
        }

        // Priorité 2 : un magasin contenant "archive" dans son nom est classé en archive en ligne.
        if (!string.IsNullOrWhiteSpace(displayName) && ArchiveStoreNameRegex().IsMatch(displayName))
        {
            // Retourne le type archive en ligne.
            return StoreKind.Archive;
        }

        // Par défaut, il s'agit d'une boîte aux lettres principale.
        return StoreKind.Primary;
    }

    /// <summary>
    /// Indique si un dossier doit être considéré comme un dossier d'archive.
    /// </summary>
    /// <param name="storeKind">Type du magasin parent.</param>
    /// <param name="folderName">Nom court du dossier Outlook.</param>
    /// <returns>True si le dossier appartient à une archive ou porte un nom d'archive.</returns>
    public static bool IsArchiveFolder(StoreKind storeKind, string? folderName)
    {
        // Tous les dossiers d'un magasin Archive ou PST sont automatiquement considérés comme archives.
        if (storeKind is StoreKind.Archive or StoreKind.Pst)
        {
            // Retourne vrai pour les magasins dédiés à l'archivage.
            return true;
        }

        // Dans un magasin principal, vérifie si le nom du dossier évoque une archive.
        return !string.IsNullOrWhiteSpace(folderName) && ArchiveFolderNameRegex().IsMatch(folderName);
    }

    /// <summary>
    /// Tente d'extraire une étiquette d'année (ex. "2025") depuis le nom d'un dossier d'archive.
    /// </summary>
    /// <param name="folderName">Nom du dossier à inspecter.</param>
    /// <returns>L'année détectée ou null si aucune année n'apparaît.</returns>
    public static string? ExtractYearTag(string? folderName)
    {
        // Si le nom est vide, aucune année ne peut être extraite.
        if (string.IsNullOrWhiteSpace(folderName))
        {
            // Retourne null proprement.
            return null;
        }

        // Exécute la recherche d'une année sur 4 chiffres.
        Match match = YearTagRegex().Match(folderName);

        // Retourne la valeur capturée en cas de succès, sinon null.
        return match.Success ? match.Groups[1].Value : null;
    }

    /// <summary>
    /// Vérifie si une chaîne de catégories Outlook contient déjà le marqueur de transfert Relais Outlook.
    /// </summary>
    /// <param name="categories">Chaîne de catégories retournée par la propriété MAPI Categories.</param>
    /// <returns>True si le message a déjà été étiqueté comme transféré, sinon false.</returns>
    public static bool HasForwardedCategory(string? categories)
    {
        // Vérifie la présence du marqueur de catégorie de manière insensible à la casse.
        return !string.IsNullOrWhiteSpace(categories)
            && categories.Contains(OutlookConstants.ForwardedCategoryTag, StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>
    /// Ajoute la catégorie de suivi Relais Outlook à une chaîne de catégories existante sans créer de doublon.
    /// </summary>
    /// <param name="existingCategories">Chaîne de catégories actuelle sur le message.</param>
    /// <returns>La chaîne de catégories mise à jour prête à être enregistrée dans Outlook.</returns>
    public static string AppendForwardedCategory(string? existingCategories)
    {
        // Si aucune catégorie n'est encore posée, retourne simplement notre marqueur.
        if (string.IsNullOrWhiteSpace(existingCategories))
        {
            // Retourne la catégorie unique RelaisOutlookTransfere.
            return OutlookConstants.ForwardedCategoryTag;
        }

        // Si le marqueur est déjà présent, retourne la chaîne existante sans duplication.
        if (HasForwardedCategory(existingCategories))
        {
            // Retourne la chaîne nettoyée telle quelle.
            return existingCategories.Trim();
        }

        // Ajoute la catégorie en respectant le séparateur virgule utilisé par Outlook.
        return $"{existingCategories.Trim()}, {OutlookConstants.ForwardedCategoryTag}";
    }
}
