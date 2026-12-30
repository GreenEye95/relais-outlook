// Déclaration de l'espace de noms dédié aux entités du domaine.
namespace RelaisOutlook.Domain.Entities;

/// <summary>
/// Agrégat racine persistant toute la configuration utilisateur de Relais Outlook dans un fichier JSON local.
/// </summary>
public sealed class AppConfiguration
{
    // Liste des adresses de redirection configurées par l'utilisateur.
    public List<RecipientConfig> Recipients { get; set; } = new();

    // Règles MAPI, filtrage des domaines et préférences de démarrage Windows sans admin.
    public ForwardingRules Rules { get; set; } = new();

    // Compte expéditeur responsable de l'envoi des transferts (auto, compte Outlook choisi ou SMTP externe).
    public SenderRelayConfig SenderRelay { get; set; } = new();

    // Liste des fichiers d'archives locaux .pst suivis par l'utilisateur.
    public List<PstArchiveFile> PstFiles { get; set; } = new();

    // Préférence de thème visuel (true pour thème sombre, false pour thème clair).
    public bool DarkMode { get; set; }

    // Historique persistant des emails transférés récemment afin de les retrouver au redémarrage.
    public List<OutlookEmail> TransferHistory { get; set; } = new();

    /// <summary>
    /// Construit une configuration initiale vierge prête pour la mise en production lors du premier lancement.
    /// </summary>
    /// <returns>Une instance <see cref="AppConfiguration"/> contenant les réglages par défaut.</returns>
    public static AppConfiguration CreateDefault()
    {
        // Retourne une nouvelle configuration vierge sans aucun destinataire ni historique fictif.
        return new AppConfiguration
        {
            // Initialise une liste vide de destinataires à configurer par l'utilisateur.
            Recipients = new List<RecipientConfig>(),
            // Initialise les règles MAPI et Windows avec les valeurs recommandées.
            Rules = new ForwardingRules(),
            // Initialise le mode d'envoi automatique par défaut (compte d'origine).
            SenderRelay = new SenderRelayConfig(),
            // Initialise une liste vide de fichiers .pst.
            PstFiles = new List<PstArchiveFile>(),
            // Utilise le thème clair par défaut.
            DarkMode = false,
            // Initialise un historique vide qui sera alimenté au fil des transferts réels.
            TransferHistory = new List<OutlookEmail>()
        };
    }
}
