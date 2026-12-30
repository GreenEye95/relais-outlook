// Importation des entités du domaine constituant le résultat d'un scan Outlook.
using RelaisOutlook.Domain.Entities;

// Déclaration de l'espace de noms dédié aux modèles d'échange de la couche Application.
namespace RelaisOutlook.Application.Models;

/// <summary>
/// Contient l'ensemble des magasins, dossiers et emails découverts lors d'un scan MAPI Outlook.
/// </summary>
public sealed class ScanResult
{
    // Liste des magasins MAPI analysés (boîte principale, archives en ligne, fichiers .pst).
    public List<OutlookStore> Stores { get; init; } = new();

    // Liste des dossiers et sous-dossiers découverts récursivement.
    public List<OutlookFolder> Folders { get; init; } = new();

    // Liste des emails extraits (jusqu'à la limite configurée par dossier).
    public List<OutlookEmail> Emails { get; init; } = new();

    // Liste des comptes d'envoi configurés dans le profil Outlook courant (Session.Accounts).
    public List<OutlookAccount> Accounts { get; init; } = new();
}
