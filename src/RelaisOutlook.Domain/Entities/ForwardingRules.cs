// Importation des constantes métier du domaine pour initialiser les valeurs par défaut.
using RelaisOutlook.Domain.Constants;
// Importation des énumérations du domaine pour la stratégie de démarrage Windows.
using RelaisOutlook.Domain.Enums;

// Déclaration de l'espace de noms dédié aux entités du domaine.
namespace RelaisOutlook.Domain.Entities;

/// <summary>
/// Regroupe l'ensemble des règles de transfert MAPI, de filtrage et de démarrage Windows sans droits administrateur.
/// </summary>
public sealed class ForwardingRules
{
    // Indique s'il faut marquer l'email original comme lu (UnRead = false) après un transfert réussi.
    public bool MarkAsRead { get; set; } = true;

    // Indique s'il faut traiter exclusivement les emails standard Outlook (Classe 43 / IPM.Note).
    public bool OnlyStandardMailClass43 { get; set; } = true;

    // Intervalle en secondes de la boucle de veille et de vérification de sécurité (entre 5 et 600).
    public int PollingIntervalSec { get; set; } = OutlookConstants.DefaultPollingIntervalSeconds;

    // Indique s'il faut ignorer les emails d'archives/.pst portant déjà la catégorie RelaisOutlookTransfere.
    public bool SkipAlreadyForwarded { get; set; } = true;

    // Indique si les pièces jointes sont conservées lors du transfert natif Outlook.
    public bool IncludeAttachments { get; set; } = true;

    // Liste des domaines expéditeurs exclus en minuscules (sans le symbole '@').
    public List<string> ExcludedDomains { get; set; } = new();

    // Indique s'il faut proposer automatiquement la modale de redirection après un scan d'archives ou un montage .pst.
    public bool AutoPromptArchivesOnScan { get; set; } = true;

    // Indique si Relais Outlook doit se lancer automatiquement à l'ouverture de session Windows (sans droits admin).
    public bool LaunchAtStartup { get; set; } = false;

    // Indique si le lancement au démarrage Windows doit rester masqué dans la zone de notification (System Tray).
    public bool StartMinimizedToTray { get; set; } = true;

    // Indique si l'écoute temps réel NewMailEx doit démarrer automatiquement à l'ouverture de l'application.
    public bool AutoStartListenerOnLaunch { get; set; } = true;

    // Stratégie d'enregistrement du démarrage Windows sans droits administrateur (Dossier Startup ou HKCU\Run).
    public StartupRegistrationStrategy StartupStrategy { get; set; } = StartupRegistrationStrategy.StartupFolderWithRegistryFallback;

    // Active la sélection fine des boîtes mail sources à surveiller (false = toutes les boîtes actives détectées).
    public bool FilterSourceMailboxes { get; set; } = false;

    // Identifiants MAPI (StoreID) des boîtes mail sources sur lesquelles le transfert automatique est activé.
    public List<string> SelectedSourceStoreIds { get; set; } = new();

    /// <summary>
    /// Indique si le transfert automatique est autorisé pour un magasin MAPI donné selon la sélection utilisateur.
    /// </summary>
    public bool IsStoreMonitored(string? storeId)
    {
        if (!FilterSourceMailboxes)
        {
            return true;
        }

        if (string.IsNullOrWhiteSpace(storeId))
        {
            return false;
        }

        return SelectedSourceStoreIds.Any(id => string.Equals(id, storeId, StringComparison.Ordinal));
    }

    /// <summary>
    /// Borne l'intervalle de veille dans l'intervalle légal défini par les constantes du domaine.
    /// </summary>
    /// <param name="candidateSeconds">Valeur candidate saisie par l'utilisateur.</param>
    /// <returns>Une valeur garantie comprise entre le minimum et le maximum autorisés.</returns>
    public static int ClampPollingInterval(int candidateSeconds)
    {
        // Si la valeur est inférieure au minimum autorisé, on la ramène au minimum.
        if (candidateSeconds < OutlookConstants.MinimumPollingIntervalSeconds)
        {
            // Retourne la borne minimale sécurisée.
            return OutlookConstants.MinimumPollingIntervalSeconds;
        }

        // Si la valeur dépasse le maximum autorisé, on la ramène au maximum.
        if (candidateSeconds > OutlookConstants.MaximumPollingIntervalSeconds)
        {
            // Retourne la borne maximale sécurisée.
            return OutlookConstants.MaximumPollingIntervalSeconds;
        }

        // Retourne la valeur valide inchangée.
        return candidateSeconds;
    }

    /// <summary>
    /// Crée une copie profonde de l'objet règles afin de préserver l'encapsulation.
    /// </summary>
    /// <returns>Une nouvelle instance <see cref="ForwardingRules"/> indépendante.</returns>
    public ForwardingRules Clone()
    {
        // Retourne une instance clonée incluant une nouvelle liste de domaines exclus.
        return new ForwardingRules
        {
            // Copie l'option de marquage comme lu.
            MarkAsRead = MarkAsRead,
            // Copie le filtre de classe 43.
            OnlyStandardMailClass43 = OnlyStandardMailClass43,
            // Copie et normalise l'intervalle de veille.
            PollingIntervalSec = ClampPollingInterval(PollingIntervalSec),
            // Copie l'option anti-doublon d'archives.
            SkipAlreadyForwarded = SkipAlreadyForwarded,
            // Copie l'option de conservation des pièces jointes.
            IncludeAttachments = IncludeAttachments,
            // Copie la liste des domaines exclus dans une nouvelle collection.
            ExcludedDomains = new List<string>(ExcludedDomains),
            // Copie l'option de proposition automatique après scan.
            AutoPromptArchivesOnScan = AutoPromptArchivesOnScan,
            // Copie l'option de lancement au démarrage Windows.
            LaunchAtStartup = LaunchAtStartup,
            // Copie l'option de démarrage discret dans le System Tray.
            StartMinimizedToTray = StartMinimizedToTray,
            // Copie l'option de démarrage automatique de l'écoute.
            AutoStartListenerOnLaunch = AutoStartListenerOnLaunch,
            // Copie la stratégie d'enregistrement sans admin.
            StartupStrategy = StartupStrategy,
            // Copie le filtre de sélection des boîtes sources.
            FilterSourceMailboxes = FilterSourceMailboxes,
            // Copie la liste des StoreID surveillés dans une nouvelle collection.
            SelectedSourceStoreIds = new List<string>(SelectedSourceStoreIds)
        };
    }
}
