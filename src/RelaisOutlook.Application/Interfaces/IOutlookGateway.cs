// Importation des modèles de résultats de la couche Application.
using RelaisOutlook.Application.Models;
// Importation des entités du domaine Outlook.
using RelaisOutlook.Domain.Entities;

// Déclaration de l'espace de noms dédié aux contrats d'abstraction de la couche Application.
namespace RelaisOutlook.Application.Interfaces;

/// <summary>
/// Définit le contrat d'accès à Microsoft Outlook (COM natif Windows ou agent HTTP local).
/// Respecte le principe d'inversion de dépendance (DIP) pour isoler le métier de l'infrastructure COM.
/// </summary>
public interface IOutlookGateway : IDisposable
{
    /// <summary>
    /// Événement déclenché dès qu'un nouvel email est reçu et détecté par l'écoute temps réel.
    /// </summary>
    event EventHandler<OutlookEmail>? IncomingMailDetected;

    /// <summary>
    /// Événement déclenché lorsqu'une entrée de journal système ou d'erreur est produite par la passerelle.
    /// </summary>
    event EventHandler<ListenerEventLog>? LogRecorded;

    /// <summary>
    /// Détecte l'environnement Outlook courant (COM natif Windows ou agent HTTP local).
    /// </summary>
    /// <param name="agentUrl">URL optionnelle d'un pont HTTP local à tester (ex. http://127.0.0.1:47891).</param>
    /// <param name="cancellationToken">Jeton d'annulation asynchrone.</param>
    /// <returns>Les informations d'environnement détectées.</returns>
    Task<SystemEnvironmentInfo> DetectEnvironmentAsync(string? agentUrl = null, CancellationToken cancellationToken = default);

    /// <summary>
    /// Liste l'ensemble des comptes d'envoi configurés dans le profil Outlook local (Session.Accounts).
    /// </summary>
    Task<IReadOnlyList<OutlookAccount>> GetAccountsAsync(CancellationToken cancellationToken = default);

    /// <summary>
    /// Scanne l'ensemble des magasins, dossiers et emails disponibles dans le profil MAPI actif.
    /// </summary>
    /// <param name="cancellationToken">Jeton d'annulation asynchrone.</param>
    /// <returns>Le résultat complet du scan (magasins, dossiers et messages).</returns>
    Task<ScanResult> ScanMailboxesAsync(CancellationToken cancellationToken = default);

    /// <summary>
    /// Scanne spécifiquement les magasins et dossiers identifiés comme archives en ligne ou fichiers .pst.
    /// </summary>
    /// <param name="cancellationToken">Jeton d'annulation asynchrone.</param>
    /// <returns>Le résultat filtré sur les archives et fichiers .pst.</returns>
    Task<ScanResult> ScanArchivesAsync(CancellationToken cancellationToken = default);

    /// <summary>
    /// Monte un fichier .pst dans Outlook via MAPI (AddStore) et scanne immédiatement son contenu.
    /// </summary>
    /// <param name="request">Paramètres du fichier .pst à monter.</param>
    /// <param name="cancellationToken">Jeton d'annulation asynchrone.</param>
    /// <returns>Le résultat du montage incluant le magasin, les dossiers et les emails découverts.</returns>
    Task<MountPstResult> MountPstFileAsync(MountPstRequest request, CancellationToken cancellationToken = default);

    /// <summary>
    /// Démonte proprement un fichier .pst d'Outlook via MAPI (RemoveStore).
    /// </summary>
    /// <param name="storeId">Identifiant MAPI (StoreID) du magasin .pst à démonter.</param>
    /// <param name="cancellationToken">Jeton d'annulation asynchrone.</param>
    /// <returns>Un résultat indiquant le succès ou l'échec du démontage.</returns>
    Task<OperationResult> UnmountPstFileAsync(string storeId, CancellationToken cancellationToken = default);

    /// <summary>
    /// Active l'écoute temps réel des réceptions d'emails (événement NewMailEx + veille de sécurité).
    /// </summary>
    /// <param name="recipients">Liste des adresses destinataires actives.</param>
    /// <param name="rules">Règles de filtrage et d'exécution applicables.</param>
    /// <param name="cancellationToken">Jeton d'annulation asynchrone.</param>
    /// <returns>Un résultat confirmant le démarrage de l'écoute.</returns>
    Task<OperationResult> StartListenerAsync(
        IReadOnlyList<string> recipients,
        ForwardingRules rules,
        SenderRelayConfig? senderRelay = null,
        CancellationToken cancellationToken = default);

    /// <summary>
    /// Arrête proprement l'écoute temps réel et libère les abonnements COM associés.
    /// </summary>
    /// <param name="cancellationToken">Jeton d'annulation asynchrone.</param>
    /// <returns>Un résultat confirmant l'arrêt de l'écoute.</returns>
    Task<OperationResult> StopListenerAsync(CancellationToken cancellationToken = default);

    /// <summary>
    /// Transfère un ou plusieurs emails identifiés par leur EntryID vers la liste des destinataires fournis.
    /// </summary>
    /// <param name="entryIds">Identifiants MAPI des messages à transférer.</param>
    /// <param name="recipients">Adresses email cibles de redirection.</param>
    /// <param name="markAsRead">Indique s'il faut marquer l'original comme lu après envoi.</param>
    /// <param name="tagForwardedCategory">Indique s'il faut apposer la catégorie RelaisOutlookTransfere.</param>
    /// <param name="cancellationToken">Jeton d'annulation asynchrone.</param>
    /// <returns>La liste des résultats unitaires pour chaque EntryID traité.</returns>
    Task<IReadOnlyList<ForwardEmailItemResult>> ForwardEmailsAsync(
        IReadOnlyList<string> entryIds,
        IReadOnlyList<string> recipients,
        bool markAsRead,
        bool tagForwardedCategory = true,
        SenderRelayConfig? senderRelay = null,
        CancellationToken cancellationToken = default);
}
