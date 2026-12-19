// Déclaration de l'espace de noms dédié aux énumérations du domaine.
namespace RelaisOutlook.Domain.Enums;

/// <summary>
/// Catégorise la nature d'un magasin MAPI Outlook détecté sur le poste Windows.
/// </summary>
public enum StoreKind
{
    // Boîte aux lettres principale de l'utilisateur (.ost / Exchange / IMAP).
    Primary = 0,

    // Magasin d'archives en ligne (Exchange In-Place Archive ou dossier archive dédié).
    Archive = 1,

    // Fichier d'archive local Outlook monté depuis le disque (.pst).
    Pst = 2
}
