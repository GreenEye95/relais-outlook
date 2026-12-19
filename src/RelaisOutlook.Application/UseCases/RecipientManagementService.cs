// Importation des interfaces de persistance et de démarrage utilisateur.
using RelaisOutlook.Application.Interfaces;
// Importation du modèle de résultat standardisé.
using RelaisOutlook.Application.Models;
// Importation des entités du domaine.
using RelaisOutlook.Domain.Entities;
// Importation de l'énumération de stratégie de démarrage.
using RelaisOutlook.Domain.Enums;
// Importation du validateur pur d'adresses email et domaines.
using RelaisOutlook.Domain.Services;
// Importation du résultat de validation groupée.
using RelaisOutlook.Domain.ValueObjects;

// Déclaration de l'espace de noms dédié aux cas d'usage applicatifs.
namespace RelaisOutlook.Application.UseCases;

/// <summary>
/// Orchestre la gestion des adresses de redirection, des domaines exclus, des règles MAPI et du démarrage Windows.
/// </summary>
public sealed class RecipientManagementService
{
    // Dépendance injectée vers le service de persistance JSON locale.
    private readonly IConfigurationStore _configurationStore;

    // Dépendance injectée vers le service de démarrage utilisateur sans droits administrateur.
    private readonly IStartupRegistrationService _startupService;

    /// <summary>
    /// Initialise le service de gestion des destinataires et des règles.
    /// </summary>
    /// <param name="configurationStore">Magasin de configuration local.</param>
    /// <param name="startupService">Service de gestion du démarrage de session Windows sans admin.</param>
    public RecipientManagementService(
        IConfigurationStore configurationStore,
        IStartupRegistrationService startupService)
    {
        // Vérifie que la dépendance de persistance n'est pas nulle.
        _configurationStore = configurationStore ?? throw new ArgumentNullException(nameof(configurationStore));
        // Vérifie que la dépendance de démarrage n'est pas nulle.
        _startupService = startupService ?? throw new ArgumentNullException(nameof(startupService));
    }

    /// <summary>
    /// Valide et ajoute une ou plusieurs adresses email à la configuration puis sauvegarde sur disque.
    /// </summary>
    /// <param name="configuration">Configuration courante de l'application.</param>
    /// <param name="rawEmailsInput">Saisie brute pouvant contenir plusieurs adresses séparées.</param>
    /// <param name="optionalLabel">Libellé facultatif appliqué aux adresses ajoutées.</param>
    /// <param name="cancellationToken">Jeton d'annulation asynchrone.</param>
    /// <returns>Le résultat détaillé de validation et la liste des destinataires ajoutés.</returns>
    public async Task<(EmailBatchValidationResult Validation, IReadOnlyList<RecipientConfig> AddedRecipients)> AddRecipientsBatchAsync(
        AppConfiguration configuration,
        string rawEmailsInput,
        string? optionalLabel,
        CancellationToken cancellationToken = default)
    {
        // Vérifie la validité de l'objet configuration.
        ArgumentNullException.ThrowIfNull(configuration);

        // Extrait les adresses existantes pour empêcher tout doublon insensible à la casse.
        IEnumerable<string> existingEmails = configuration.Recipients.Select(static recipient => recipient.Email);

        // Exécute la validation pure du domaine sur la saisie utilisateur.
        EmailBatchValidationResult validation = EmailAddressValidator.ParseAndValidateBatch(rawEmailsInput, existingEmails);

        // Si la validation échoue (syntaxe invalide ou uniquement des doublons), n'enregistre rien.
        if (!validation.IsSuccess)
        {
            // Retourne le détail d'erreur et une liste vide d'ajouts.
            return (validation, Array.Empty<RecipientConfig>());
        }

        // Détermine le libellé final en appliquant une valeur par défaut propre si vide.
        string effectiveLabel = string.IsNullOrWhiteSpace(optionalLabel)
            ? "Compte de redirection"
            : optionalLabel.Trim();

        // Prépare la liste des nouveaux objets destinataires créés.
        List<RecipientConfig> newlyAdded = new();

        // Instancie un destinataire actif pour chaque adresse valide extraite.
        foreach (string validEmail in validation.ValidEmails)
        {
            // Crée l'entité destinataire avec un identifiant unique lisible.
            RecipientConfig recipient = new()
            {
                // Génère un identifiant unique basé sur un GUID court.
                Id = $"rec-{Guid.NewGuid():N}",
                // Stocke l'adresse normalisée en minuscules.
                Email = validEmail,
                // Associe le libellé choisi.
                Label = effectiveLabel,
                // Active immédiatement le destinataire pour les prochains transferts.
                Enabled = true,
                // Enregistre la date UTC d'ajout.
                AddedAt = DateTimeOffset.UtcNow,
                // Démarre le compteur de transferts à zéro.
                ForwardedCount = 0
            };

            // Ajoute le destinataire à la configuration courante.
            configuration.Recipients.Add(recipient);
            // Mémorise le destinataire créé pour le retourner à l'appelant.
            newlyAdded.Add(recipient);
        }

        // Sauvegarde immédiatement la configuration mise à jour sur le disque utilisateur.
        await _configurationStore.SaveAsync(configuration, cancellationToken).ConfigureAwait(false);

        // Retourne la validation positive et les entités ajoutées.
        return (validation, newlyAdded);
    }

    /// <summary>
    /// Inverse l'état actif/pause d'un destinataire identifié par son ID puis persiste le changement.
    /// </summary>
    public async Task<bool> ToggleRecipientAsync(
        AppConfiguration configuration,
        string recipientId,
        CancellationToken cancellationToken = default)
    {
        // Vérifie les arguments obligatoires.
        ArgumentNullException.ThrowIfNull(configuration);

        // Recherche le destinataire correspondant dans la liste configurée.
        RecipientConfig? target = configuration.Recipients.FirstOrDefault(r => string.Equals(r.Id, recipientId, StringComparison.Ordinal));

        // Retourne faux si l'identifiant n'existe plus.
        if (target is null)
        {
            // Aucune modification effectuée.
            return false;
        }

        // Bascule l'état d'activation du destinataire.
        target.Enabled = !target.Enabled;

        // Sauvegarde immédiatement la configuration mise à jour.
        await _configurationStore.SaveAsync(configuration, cancellationToken).ConfigureAwait(false);

        // Indique que le basculement a bien été enregistré.
        return true;
    }

    /// <summary>
    /// Supprime définitivement un destinataire de la configuration puis sauvegarde.
    /// </summary>
    public async Task<bool> RemoveRecipientAsync(
        AppConfiguration configuration,
        string recipientId,
        CancellationToken cancellationToken = default)
    {
        // Vérifie la validité de la configuration.
        ArgumentNullException.ThrowIfNull(configuration);

        // Supprime tous les éléments correspondant à cet identifiant unique.
        int removedCount = configuration.Recipients.RemoveAll(r => string.Equals(r.Id, recipientId, StringComparison.Ordinal));

        // Si aucun élément n'a été supprimé, évite une écriture disque inutile.
        if (removedCount == 0)
        {
            // Retourne faux pour indiquer qu'aucune suppression n'a eu lieu.
            return false;
        }

        // Persiste la liste réduite sur le disque.
        await _configurationStore.SaveAsync(configuration, cancellationToken).ConfigureAwait(false);

        // Confirme la suppression réussie.
        return true;
    }

    /// <summary>
    /// Ajoute un domaine expéditeur à la liste d'exclusion après normalisation.
    /// </summary>
    public async Task<OperationResult> AddExcludedDomainAsync(
        AppConfiguration configuration,
        string rawDomain,
        CancellationToken cancellationToken = default)
    {
        // Vérifie la validité de la configuration.
        ArgumentNullException.ThrowIfNull(configuration);

        // Normalise et vérifie le format du domaine saisi.
        string? normalized = EmailAddressValidator.NormalizeDomain(rawDomain);

        // Refuse tout domaine syntaxiquement invalide.
        if (normalized is null)
        {
            // Retourne une erreur explicite à afficher à l'utilisateur.
            return OperationResult.Failure("Veuillez saisir un nom de domaine valide (ex. newsletter-spam.com).");
        }

        // Vérifie si le domaine figure déjà dans la liste des exclusions.
        bool alreadyExists = configuration.Rules.ExcludedDomains.Any(
            existing => string.Equals(existing, normalized, StringComparison.OrdinalIgnoreCase));

        // Si le domaine existe déjà, évite un doublon silencieux.
        if (alreadyExists)
        {
            // Retourne un message informatif sans modifier la liste.
            return OperationResult.Failure($"Le domaine @{normalized} est déjà exclu.");
        }

        // Ajoute le domaine normalisé à la liste d'exclusion.
        configuration.Rules.ExcludedDomains.Add(normalized);

        // Sauvegarde la configuration modifiée.
        await _configurationStore.SaveAsync(configuration, cancellationToken).ConfigureAwait(false);

        // Retourne une confirmation positive.
        return OperationResult.Success($"Domaine @{normalized} ajouté aux exclusions.");
    }

    /// <summary>
    /// Retire un domaine de la liste des exclusions puis sauvegarde.
    /// </summary>
    public async Task<bool> RemoveExcludedDomainAsync(
        AppConfiguration configuration,
        string domain,
        CancellationToken cancellationToken = default)
    {
        // Vérifie la validité de la configuration.
        ArgumentNullException.ThrowIfNull(configuration);

        // Supprime le domaine de manière insensible à la casse.
        int removed = configuration.Rules.ExcludedDomains.RemoveAll(
            existing => string.Equals(existing, domain, StringComparison.OrdinalIgnoreCase));

        // Si rien n'a été retiré, évite une sauvegarde inutile.
        if (removed == 0)
        {
            // Retourne faux.
            return false;
        }

        // Sauvegarde la configuration mise à jour.
        await _configurationStore.SaveAsync(configuration, cancellationToken).ConfigureAwait(false);

        // Retourne vrai pour confirmer le retrait.
        return true;
    }

    /// <summary>
    /// Applique et enregistre les réglages de démarrage automatique avec Windows sans droits administrateur.
    /// </summary>
    public async Task<OperationResult> UpdateWindowsStartupAsync(
        AppConfiguration configuration,
        bool enabled,
        bool startMinimized,
        StartupRegistrationStrategy strategy,
        CancellationToken cancellationToken = default)
    {
        // Vérifie la validité de la configuration.
        ArgumentNullException.ThrowIfNull(configuration);

        // Applique la configuration réelle sur le système utilisateur (Startup folder / HKCU Run).
        OperationResult result = await _startupService
            .ConfigureStartupAsync(enabled, startMinimized, strategy, cancellationToken)
            .ConfigureAwait(false);

        // Met à jour l'état persisté uniquement si l'opération système a réussi.
        if (result.Ok)
        {
            // Enregistre l'état d'activation du démarrage.
            configuration.Rules.LaunchAtStartup = enabled;
            // Enregistre la préférence de démarrage discret dans le System Tray.
            configuration.Rules.StartMinimizedToTray = startMinimized;
            // Enregistre la stratégie sans droits admin sélectionnée.
            configuration.Rules.StartupStrategy = strategy;
            // Persiste la configuration complète sur disque.
            await _configurationStore.SaveAsync(configuration, cancellationToken).ConfigureAwait(false);
        }

        // Retourne le résultat système détaillé à l'interface utilisateur.
        return result;
    }

    /// <summary>
    /// Sauvegarde la configuration complète après une modification directe des règles MAPI.
    /// </summary>
    public async Task SaveRulesAsync(AppConfiguration configuration, CancellationToken cancellationToken = default)
    {
        // Vérifie la validité de la configuration.
        ArgumentNullException.ThrowIfNull(configuration);

        // Garantit que l'intervalle de veille reste dans les bornes légales du domaine.
        configuration.Rules.PollingIntervalSec = ForwardingRules.ClampPollingInterval(configuration.Rules.PollingIntervalSec);

        // Enregistre la configuration sur disque.
        await _configurationStore.SaveAsync(configuration, cancellationToken).ConfigureAwait(false);
    }
}
