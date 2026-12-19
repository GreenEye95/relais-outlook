// Importation des modèles de bundle d'export.
using RelaisOutlook.Application.Models;
// Importation des entités de configuration utilisées pour pré-remplir les scripts exportés.
using RelaisOutlook.Domain.Entities;

// Déclaration de l'espace de noms dédié aux interfaces de la couche Application.
namespace RelaisOutlook.Application.Interfaces;

/// <summary>
/// Génère les scripts Windows 10/11 (PowerShell, Batch d'installation sans admin) et les archives .zip portables.
/// </summary>
public interface IScriptExportService
{
    /// <summary>
    /// Génère le script PowerShell autonome pré-rempli avec les destinataires, règles et fichiers .pst configurés.
    /// </summary>
    string GenerateStandalonePowerShellScript(
        IReadOnlyList<RecipientConfig> recipients,
        ForwardingRules rules,
        IReadOnlyList<PstArchiveFile> pstFiles);

    /// <summary>
    /// Génère le script PowerShell du pont HTTP local compatible Windows 10 / Windows 11.
    /// </summary>
    string GenerateLocalAgentPowerShellScript(int port);

    /// <summary>
    /// Génère le fichier batch (.bat) de lancement manuel de l'agent local.
    /// </summary>
    string GenerateWindowsBatchLauncher(int port);

    /// <summary>
    /// Génère le script batch (.bat) activant le démarrage utilisateur sans droits administrateur.
    /// </summary>
    string GenerateNonAdminStartupInstallBat(bool minimized, string executableRelativePath);

    /// <summary>
    /// Génère le script batch (.bat) supprimant le démarrage utilisateur sans droits administrateur.
    /// </summary>
    string GenerateNonAdminStartupUninstallBat();

    /// <summary>
    /// Construit la liste des fichiers du pack Agent Windows 10/11 prêt à compresser en .zip.
    /// </summary>
    IReadOnlyList<ExportBundleEntry> BuildWindowsAgentBundle(
        IReadOnlyList<RecipientConfig> recipients,
        ForwardingRules rules,
        IReadOnlyList<PstArchiveFile> pstFiles,
        int port);

    /// <summary>
    /// Construit la liste des fichiers du pack de déploiement portable .NET sans droits administrateur.
    /// </summary>
    IReadOnlyList<ExportBundleEntry> BuildPortableDeploymentBundle(
        IReadOnlyList<RecipientConfig> recipients,
        ForwardingRules rules,
        IReadOnlyList<PstArchiveFile> pstFiles);

    /// <summary>
    /// Génère une archive .zip standard en mémoire en utilisant uniquement System.IO.Compression (.NET natif).
    /// </summary>
    /// <param name="entries">Liste des fichiers texte à inclure dans l'archive.</param>
    /// <returns>Le contenu binaire complet du fichier .zip.</returns>
    byte[] CreateZipArchiveBytes(IReadOnlyList<ExportBundleEntry> entries);
}
