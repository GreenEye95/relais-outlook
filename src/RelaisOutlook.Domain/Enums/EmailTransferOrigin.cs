// Déclaration de l'espace de noms dédié aux énumérations du domaine.
namespace RelaisOutlook.Domain.Enums;

/// <summary>
/// Identifie l'origine fonctionnelle d'un transfert d'email enregistré dans l'historique.
/// </summary>
public enum EmailTransferOrigin
{
    // Transfert déclenché automatiquement à la réception par l'écoute temps réel NewMailEx.
    NewMail = 0,

    // Transfert déclenché manuellement depuis la vue des boîtes ou un renvoi ponctuel.
    Manual = 1,

    // Transfert provenant d'un dossier d'archive en ligne (Exchange Online / archive principale).
    Archive = 2,

    // Transfert provenant d'un fichier d'archive local Outlook (.pst).
    Pst = 3
}
