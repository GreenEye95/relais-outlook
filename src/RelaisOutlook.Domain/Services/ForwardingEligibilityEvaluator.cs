// Importation des constantes métier (classe 43).
using RelaisOutlook.Domain.Constants;
// Importation des entités du domaine (email et règles).
using RelaisOutlook.Domain.Entities;
// Importation des énumérations d'état de transfert.
using RelaisOutlook.Domain.Enums;

// Déclaration de l'espace de noms dédié aux services purs du domaine.
namespace RelaisOutlook.Domain.Services;

/// <summary>
/// Résultat structuré de l'évaluation d'éligibilité d'un email au transfert automatique ou par lot.
/// </summary>
public readonly record struct ForwardingEligibilityDecision(bool ShouldForward, string? SkipReason);

/// <summary>
/// Centralise la décision métier déterminant si un email Outlook doit être transféré ou ignoré.
/// Garantit une cohérence parfaite entre l'écoute NewMailEx, le transfert manuel et les lots d'archives/.pst.
/// </summary>
public static class ForwardingEligibilityEvaluator
{
    /// <summary>
    /// Évalue si un email respecte toutes les règles configurées pour être transféré.
    /// </summary>
    /// <param name="email">L'email Outlook à analyser.</param>
    /// <param name="rules">Les règles actives de filtrage et d'exécution.</param>
    /// <param name="activeRecipientCount">Le nombre de destinataires actuellement activés.</param>
    /// <param name="enforceSkipAlreadyForwarded">Indique s'il faut appliquer le filtre anti-doublon sur ce traitement.</param>
    /// <returns>Une décision indiquant s'il faut transférer l'email et la raison éventuelle d'ignorance.</returns>
    public static ForwardingEligibilityDecision Evaluate(
        OutlookEmail email,
        ForwardingRules rules,
        int activeRecipientCount,
        bool enforceSkipAlreadyForwarded)
    {
        // Clause de garde : vérifie que l'objet email n'est pas nul.
        ArgumentNullException.ThrowIfNull(email);

        // Clause de garde : vérifie que l'objet règles n'est pas nul.
        ArgumentNullException.ThrowIfNull(rules);

        // Refuse le transfert s'il n'existe aucun destinataire actif.
        if (activeRecipientCount <= 0)
        {
            // Retourne un refus explicite pour absence de destinataire.
            return new ForwardingEligibilityDecision(false, "Aucun destinataire actif configuré.");
        }

        // Vérifie la contrainte de classe Outlook 43 (email standard IPM.Note uniquement).
        if (rules.OnlyStandardMailClass43 && email.MessageClass != OutlookConstants.StandardMailMessageClass)
        {
            // Ignore les éléments non-email (invitations calendrier, tâches, accusés).
            return new ForwardingEligibilityDecision(false, $"Classe MAPI non-email ({email.MessageClass}).");
        }

        // Vérifie si le domaine de l'expéditeur figure dans la liste des domaines exclus.
        if (EmailAddressValidator.IsSenderDomainExcluded(email.SenderEmail, rules.ExcludedDomains))
        {
            // Ignore les messages issus d'un domaine expéditeur exclu.
            return new ForwardingEligibilityDecision(false, "Domaine expéditeur exclu par les règles.");
        }

        // Vérifie la protection anti-doublon lorsque demandée (archives, .pst ou règle globale).
        if (enforceSkipAlreadyForwarded && email.Status == EmailTransferStatus.Forwarded)
        {
            // Ignore un email déjà marqué comme transféré précédemment.
            return new ForwardingEligibilityDecision(false, "Email déjà transféré précédemment.");
        }

        // Toutes les vérifications sont validées : l'email est éligible au transfert.
        return new ForwardingEligibilityDecision(true, null);
    }
}
