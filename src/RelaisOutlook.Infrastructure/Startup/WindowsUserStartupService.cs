// Importation du contrat de démarrage utilisateur de la couche Application.
using RelaisOutlook.Application.Interfaces;
// Importation du modèle de résultat d'opération.
using RelaisOutlook.Application.Models;
// Importation des constantes métier.
using RelaisOutlook.Domain.Constants;
// Importation de l'énumération des stratégies de démarrage sans droits admin.
using RelaisOutlook.Domain.Enums;

// Déclaration de l'espace de noms dédié au démarrage Windows sans droits administrateur.
namespace RelaisOutlook.Infrastructure.Startup;

/// <summary>
/// Implémente le démarrage automatique à l'ouverture de session Windows 10 et Windows 11 SANS AUCUN DROIT ADMINISTRATEUR.
/// Supporte le dossier Démarrage utilisateur (%APPDATA%\Microsoft\Windows\Start Menu\Programs\Startup)
/// ainsi que la clé de registre utilisateur HKCU\Software\Microsoft\Windows\CurrentVersion\Run.
/// </summary>
public sealed class WindowsUserStartupService : IStartupRegistrationService
{
    // Nom du fichier lanceur discret créé dans le dossier Démarrage utilisateur (aucune fenêtre console).
    private const string StartupLauncherFileName = "RelaisOutlook-Startup.cmd";

    // Chemin explicite de l'exécutable à lancer (permet l'injection en tests unitaires).
    private readonly string _executablePath;

    // Chemin du dossier Démarrage utilisateur (permet l'injection en tests unitaires).
    private readonly string _startupFolderPath;

    /// <summary>
    /// Initialise le service de démarrage sans droits administrateur.
    /// </summary>
    /// <param name="executablePath">Chemin optionnel vers RelaisOutlook.exe (détecté automatiquement sinon).</param>
    /// <param name="startupFolderPath">Chemin optionnel du dossier Startup utilisateur (détecté automatiquement sinon).</param>
    public WindowsUserStartupService(string? executablePath = null, string? startupFolderPath = null)
    {
        // Détermine le chemin exact du processus exécutable courant.
        _executablePath = !string.IsNullOrWhiteSpace(executablePath)
            ? executablePath
            : Environment.ProcessPath ?? Path.Combine(AppContext.BaseDirectory, $"{OutlookConstants.ApplicationName}.exe");

        // Détermine le dossier Démarrage de l'utilisateur courant (accessible sans droits administrateur).
        _startupFolderPath = !string.IsNullOrWhiteSpace(startupFolderPath)
            ? startupFolderPath
            : Environment.GetFolderPath(Environment.SpecialFolder.Startup);
    }

    /// <summary>
    /// Retourne le chemin complet du fichier lanceur dans le dossier Startup utilisateur.
    /// </summary>
    public string StartupLauncherPath => Path.Combine(_startupFolderPath, StartupLauncherFileName);

    /// <summary>
    /// Configure (active ou désactive) le démarrage automatique sans droits administrateur selon la stratégie choisie.
    /// </summary>
    public Task<OperationResult> ConfigureStartupAsync(
        bool enabled,
        bool startMinimized,
        StartupRegistrationStrategy strategy,
        CancellationToken cancellationToken = default)
    {
        // Hors Windows, enregistre simplement l'option sans tenter d'appel système Windows.
        if (!OperatingSystem.IsWindows())
        {
            // Retourne un résultat informatif propre sur Linux / macOS.
            OperationResult nonWindowsResult = OperationResult.Success(
                enabled
                    ? "Option enregistrée (le démarrage automatique Windows s'appliquera sur Windows 10/11)."
                    : "Démarrage automatique désactivé.");
            return Task.FromResult(nonWindowsResult);
        }

        // Si l'utilisateur désactive le démarrage, nettoie systématiquement les DEUX emplacements (dossier Startup + HKCU\Run).
        if (!enabled)
        {
            // Supprime le lanceur du dossier Démarrage utilisateur s'il existe.
            RemoveStartupFolderLauncher();
            // Supprime l'entrée éventuelle dans HKCU\...\Run (ignore silencieusement si bloquée par GPO).
            Win32RegistryHelper.TryDeleteCurrentUserRunValue(OutlookConstants.StartupEntryName, out _);
            // Retourne la confirmation de désactivation complète.
            return Task.FromResult(OperationResult.Success("Démarrage automatique avec Windows désactivé."));
        }

        // Construit la ligne de commande complète avec l'argument --hidden si le démarrage discret est demandé.
        string launchArguments = startMinimized ? $" {OutlookConstants.HiddenLaunchArgument}" : string.Empty;
        string fullCommand = $"\"{_executablePath}\"{launchArguments}";

        // Applique la stratégie sélectionnée par l'utilisateur sans jamais demander d'élévation UAC.
        OperationResult result = strategy switch
        {
            // Stratégie 1 : Dossier Démarrage utilisateur uniquement (recommandé si registre verrouillé par GPO).
            StartupRegistrationStrategy.UserStartupFolderOnly => EnableViaStartupFolderOnly(launchArguments),

            // Stratégie 2 : Clé registre HKCU\...\Run uniquement.
            StartupRegistrationStrategy.CurrentUserRegistryRunOnly => EnableViaRegistryRunOnly(fullCommand),

            // Stratégie par défaut : Dossier Démarrage utilisateur d'abord, avec repli automatique vers HKCU\...\Run.
            _ => EnableViaStartupFolderWithFallback(launchArguments, fullCommand)
        };

        // Retourne le résultat immédiatement sous forme de tâche complétée.
        return Task.FromResult(result);
    }

    /// <summary>
    /// Indique si le démarrage utilisateur sans droits administrateur est actuellement actif.
    /// </summary>
    public bool IsStartupEnabled()
    {
        // Vérifie la présence du fichier lanceur dans le dossier Startup utilisateur.
        if (File.Exists(StartupLauncherPath))
        {
            // Le démarrage par dossier Startup est actif.
            return true;
        }

        // Sur Windows, vérifie également la présence de la valeur dans HKCU\...\Run.
        if (OperatingSystem.IsWindows())
        {
            // Retourne vrai si la valeur utilisateur existe dans le registre.
            return Win32RegistryHelper.HasCurrentUserRunValue(OutlookConstants.StartupEntryName);
        }

        // Aucune inscription détectée.
        return false;
    }

    /// <summary>
    /// Active le démarrage via le dossier Startup utilisateur et nettoie HKCU\Run pour éviter un double lancement.
    /// </summary>
    private OperationResult EnableViaStartupFolderOnly(string launchArguments)
    {
        // Tente d'écrire le fichier lanceur dans le dossier Démarrage de l'utilisateur.
        if (TryWriteStartupFolderLauncher(launchArguments, out string? folderError))
        {
            // Nettoie une éventuelle ancienne entrée HKCU\Run pour éviter deux lancements simultanés.
            if (OperatingSystem.IsWindows())
            {
                // Supprime l'entrée registre redondante.
                Win32RegistryHelper.TryDeleteCurrentUserRunValue(OutlookConstants.StartupEntryName, out _);
            }

            // Confirme l'activation par dossier Démarrage utilisateur sans droits admin.
            return OperationResult.Success(
                "Démarrage automatique activé via le dossier Démarrage utilisateur (sans droits administrateur).");
        }

        // Retourne la raison détaillée de l'échec d'écriture.
        return OperationResult.Failure(folderError ?? "Impossible d'écrire dans le dossier Démarrage utilisateur.");
    }

    /// <summary>
    /// Active le démarrage via HKCU\...\Run uniquement et retire le lanceur du dossier Startup.
    /// </summary>
    private OperationResult EnableViaRegistryRunOnly(string fullCommand)
    {
        // Vérifie l'environnement Windows avant l'appel P/Invoke.
        if (!OperatingSystem.IsWindows())
        {
            // Retourne un échec propre hors Windows.
            return OperationResult.Failure("La clé registre HKCU\\Run n'est disponible que sur Windows.");
        }

        // Inscrit la commande dans HKCU\Software\Microsoft\Windows\CurrentVersion\Run.
        if (Win32RegistryHelper.TrySetCurrentUserRunValue(OutlookConstants.StartupEntryName, fullCommand, out string? regError))
        {
            // Supprime un éventuel lanceur Startup pour éviter un double lancement.
            RemoveStartupFolderLauncher();
            // Confirme l'activation via le registre utilisateur.
            return OperationResult.Success(
                "Démarrage automatique activé via le registre utilisateur HKCU\\Run (sans droits administrateur).");
        }

        // Retourne l'erreur retournée par Windows (ex. GPO).
        return OperationResult.Failure(regError ?? "Impossible d'inscrire le démarrage dans HKCU\\Run.");
    }

    /// <summary>
    /// Tente d'abord le dossier Startup utilisateur (le plus résilient aux GPO) puis bascule sur HKCU\Run en cas d'échec.
    /// </summary>
    private OperationResult EnableViaStartupFolderWithFallback(string launchArguments, string fullCommand)
    {
        // Essaie en priorité le dossier Démarrage utilisateur.
        if (TryWriteStartupFolderLauncher(launchArguments, out string? folderError))
        {
            // Supprime une éventuelle entrée HKCU\Run redondante.
            if (OperatingSystem.IsWindows())
            {
                // Évite un lancement en double.
                Win32RegistryHelper.TryDeleteCurrentUserRunValue(OutlookConstants.StartupEntryName, out _);
            }

            // Confirme l'activation sans droits admin.
            return OperationResult.Success(
                "Démarrage automatique activé via le dossier Démarrage utilisateur (sans droits administrateur).");
        }

        // En cas de blocage du dossier Startup, tente le repli sur HKCU\...\Run.
        if (OperatingSystem.IsWindows()
            && Win32RegistryHelper.TrySetCurrentUserRunValue(OutlookConstants.StartupEntryName, fullCommand, out string? regError))
        {
            // Confirme l'activation via le mécanisme de repli HKCU\Run.
            return OperationResult.Success(
                "Démarrage automatique activé via HKCU\\Run (repli sans droits administrateur).");
        }
        else
        {
            // Agrège les deux diagnostics pour aider l'utilisateur ou le support IT.
            return OperationResult.Failure(
                $"Impossible d'activer le démarrage automatique : {folderError ?? "dossier Startup inaccessible"}.");
        }
    }

    /// <summary>
    /// Écrit un script lanceur minimal dans le dossier Startup utilisateur qui démarre RelaisOutlook.exe sans bloquer la session.
    /// </summary>
    private bool TryWriteStartupFolderLauncher(string launchArguments, out string? errorMessage)
    {
        // Initialise l'erreur à null.
        errorMessage = null;

        try
        {
            // Vérifie que le chemin du dossier Démarrage est résolu.
            if (string.IsNullOrWhiteSpace(_startupFolderPath))
            {
                // Signale que le dossier système n'a pas été trouvé.
                errorMessage = "Dossier Démarrage utilisateur introuvable sur ce profil Windows.";
                return false;
            }

            // Crée le dossier s'il n'existe pas encore dans le profil utilisateur.
            Directory.CreateDirectory(_startupFolderPath);

            // Construit un lanceur .cmd léger qui démarre l'application graphique en arrière-plan et se ferme aussitôt.
            string scriptContent = string.Join(
                Environment.NewLine,
                "@echo off",
                "rem Lanceur automatique utilisateur Relais Outlook (sans droits administrateur)",
                $"start \"\" \"{_executablePath}\"{launchArguments}");

            // Écrit le fichier lanceur dans le dossier Startup utilisateur.
            File.WriteAllText(StartupLauncherPath, scriptContent);
            // Retourne succès.
            return true;
        }
        catch (Exception ex)
        {
            // Capture toute restriction NTFS ou GPO et renvoie un message lisible.
            errorMessage = $"Impossible d'écrire le lanceur Startup : {ex.Message}";
            return false;
        }
    }

    /// <summary>
    /// Supprime proprement le fichier lanceur du dossier Startup utilisateur s'il est présent.
    /// </summary>
    private void RemoveStartupFolderLauncher()
    {
        try
        {
            // Supprime uniquement si le fichier existe réellement.
            if (File.Exists(StartupLauncherPath))
            {
                // Efface le fichier lanceur.
                File.Delete(StartupLauncherPath);
            }
        }
        catch (IOException)
        {
            // Ignore un éventuel verrouillage temporaire lors du nettoyage.
        }
        catch (UnauthorizedAccessException)
        {
            // Ignore silencieusement si l'accès au fichier est restreint.
        }
    }
}
