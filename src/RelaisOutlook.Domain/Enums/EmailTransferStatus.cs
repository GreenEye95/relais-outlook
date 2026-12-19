// Déclaration de l'espace de noms dédié aux énumérations du domaine.
namespace RelaisOutlook.Domain.Enums;

/// <summary>
/// Représente l'état courant du cycle de transfert d'un email Outlook.
/// </summary>
public enum EmailTransferStatus
{
    // L'email n'a pas encore été transféré et reste éligible.
    Pending = 0,

    // L'email a été transféré avec succès vers les destinataires actifs.
    Forwarded = 1,

    // L'email a été ignoré volontairement selon les règles (domaine exclu, classe non-43, etc.).
    Skipped = 2,

    // Une erreur technique est survenue lors de la tentative de transfert.
    Error = 3
}
