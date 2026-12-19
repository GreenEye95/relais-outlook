// Importation des entités du domaine retournées après le montage d'un fichier .pst.
using RelaisOutlook.Domain.Entities;

// Déclaration de l'espace de noms dédié aux modèles de la couche Application.
namespace RelaisOutlook.Application.Models;

/// <summary>
/// Représente le résultat du montage et du scan initial d'un fichier d'archive Outlook (.pst).
/// </summary>
public sealed class MountPstResult
{
    // Indique si l'opération de montage AddStore et d'analyse a réussi.
    public bool Ok { get; init; }

    // Magasin MAPI correspondant au fichier .pst fraîchement monté (si Ok vaut true).
    public OutlookStore? Store { get; init; }

    // Dossiers découverts à l'intérieur du fichier .pst monté.
    public List<OutlookFolder> Folders { get; init; } = new();

    // Emails découverts à l'intérieur du fichier .pst monté.
    public List<OutlookEmail> Emails { get; init; } = new();

    // Message d'erreur lisible en cas d'échec du montage.
    public string? Error { get; init; }
}
