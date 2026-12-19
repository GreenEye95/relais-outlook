// Importation de System.Text.Json inclus nativement dans .NET (zéro NuGet).
using System.Text.Json;
// Importation des convertisseurs d'énumérations JSON standard.
using System.Text.Json.Serialization;
// Importation du contrat de persistance défini dans la couche Application.
using RelaisOutlook.Application.Interfaces;
// Importation des constantes métier.
using RelaisOutlook.Domain.Constants;
// Importation de l'agrégat racine de configuration.
using RelaisOutlook.Domain.Entities;

// Déclaration de l'espace de noms dédié à la persistance locale.
namespace RelaisOutlook.Infrastructure.Persistence;

/// <summary>
/// Persiste la configuration utilisateur au format JSON dans un dossier utilisateur ne nécessitant aucun droit administrateur.
/// Utilise une écriture atomique par fichier temporaire pour éviter toute corruption en cas d'arrêt brutal.
/// </summary>
public sealed class JsonFileConfigurationStore : IConfigurationStore
{
    // Options de sérialisation JSON lisibles et tolérantes aux évolutions futures.
    private static readonly JsonSerializerOptions SerializerOptions = new()
    {
        // Indente le fichier JSON pour faciliter la lecture et la maintenance humaine.
        WriteIndented = true,
        // Ignore la casse des noms de propriétés lors de la lecture.
        PropertyNameCaseInsensitive = true,
        // Sérialise les énumérations par leur nom lisible plutôt que par un entier opaque.
        Converters = { new JsonStringEnumConverter() }
    };

    // Sémaphore garantissant qu'une seule écriture disque s'exécute à la fois.
    private readonly SemaphoreSlim _ioSemaphore = new(1, 1);

    // Chemin absolu du fichier JSON stocké dans le profil utilisateur.
    public string ConfigurationFilePath { get; }

    /// <summary>
    /// Initialise le magasin de configuration avec un chemin personnalisé ou le chemin standard LocalApplicationData.
    /// </summary>
    /// <param name="customFilePath">Chemin optionnel (utile pour les tests unitaires isolés).</param>
    public JsonFileConfigurationStore(string? customFilePath = null)
    {
        // Si un chemin explicite est fourni, l'utilise directement.
        if (!string.IsNullOrWhiteSpace(customFilePath))
        {
            // Stocke le chemin personnalisé fourni.
            ConfigurationFilePath = customFilePath;
            return;
        }

        // Récupère le dossier de données applicatives de l'utilisateur courant (toujours accessible en écriture sans admin).
        string localAppData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
        // Construit le chemin final "%LOCALAPPDATA%\RelaisOutlook\config.json".
        ConfigurationFilePath = Path.Combine(localAppData, OutlookConstants.ApplicationName, OutlookConstants.ConfigFileName);
    }

    /// <summary>
    /// Charge la configuration depuis le fichier JSON ou crée une configuration par défaut s'il n'existe pas encore.
    /// </summary>
    public async Task<AppConfiguration> LoadAsync(CancellationToken cancellationToken = default)
    {
        // Acquiert le verrou asynchrone pour éviter toute lecture concurrente pendant une écriture.
        await _ioSemaphore.WaitAsync(cancellationToken).ConfigureAwait(false);
        try
        {
            // Si le fichier n'existe pas encore, retourne immédiatement la configuration initiale par défaut.
            if (!File.Exists(ConfigurationFilePath))
            {
                // Retourne une instance par défaut prête à l'emploi.
                return AppConfiguration.CreateDefault();
            }

            // Lit le contenu texte UTF-8 complet du fichier de configuration.
            string json = await File.ReadAllTextAsync(ConfigurationFilePath, cancellationToken).ConfigureAwait(false);

            // Désérialise le JSON en objet fortement typé.
            AppConfiguration? loaded = JsonSerializer.Deserialize<AppConfiguration>(json, SerializerOptions);

            // Si la désérialisation échoue ou retourne null, revient à la configuration par défaut.
            if (loaded is null)
            {
                // Retourne une configuration propre pour ne jamais bloquer le démarrage.
                return AppConfiguration.CreateDefault();
            }

            // Sécurise les collections potentiellement nulles si le fichier a été modifié manuellement.
            loaded.Recipients ??= new List<RecipientConfig>();
            loaded.Rules ??= new ForwardingRules();
            loaded.Rules.ExcludedDomains ??= new List<string>();
            loaded.Rules.PollingIntervalSec = ForwardingRules.ClampPollingInterval(loaded.Rules.PollingIntervalSec);
            loaded.PstFiles ??= new List<PstArchiveFile>();
            loaded.TransferHistory ??= new List<OutlookEmail>();

            // Retourne la configuration assainie.
            return loaded;
        }
        catch (JsonException)
        {
            // En cas de fichier JSON corrompu manuellement, repart proprement sur les valeurs par défaut.
            return AppConfiguration.CreateDefault();
        }
        catch (IOException)
        {
            // En cas de verrouillage disque temporaire, évite de planter l'application.
            return AppConfiguration.CreateDefault();
        }
        finally
        {
            // Libère systématiquement le verrou d'accès fichier.
            _ioSemaphore.Release();
        }
    }

    /// <summary>
    /// Sauvegarde la configuration de manière atomique via un fichier temporaire suivi d'un remplacement.
    /// </summary>
    public async Task SaveAsync(AppConfiguration configuration, CancellationToken cancellationToken = default)
    {
        // Clause de garde vérifiant que la configuration n'est pas nulle.
        ArgumentNullException.ThrowIfNull(configuration);

        // Acquiert le verrou asynchrone avant d'écrire sur le disque.
        await _ioSemaphore.WaitAsync(cancellationToken).ConfigureAwait(false);
        try
        {
            // Détermine le dossier parent du fichier de configuration.
            string? directory = Path.GetDirectoryName(ConfigurationFilePath);

            // Crée automatiquement le dossier utilisateur s'il n'existe pas encore.
            if (!string.IsNullOrWhiteSpace(directory))
            {
                // Crée l'arborescence manquante sans exiger de droits administrateur.
                Directory.CreateDirectory(directory);
            }

            // Sérialise la configuration en chaîne JSON UTF-8 indentée.
            string json = JsonSerializer.Serialize(configuration, SerializerOptions);

            // Construit un chemin temporaire dans le même répertoire pour garantir un remplacement atomique.
            string tempFilePath = $"{ConfigurationFilePath}.tmp";

            // Écrit intégralement le nouveau contenu dans le fichier temporaire.
            await File.WriteAllTextAsync(tempFilePath, json, cancellationToken).ConfigureAwait(false);

            // Remplace atomiquement le fichier cible par le fichier temporaire valide.
            File.Move(tempFilePath, ConfigurationFilePath, overwrite: true);
        }
        finally
        {
            // Libère systématiquement le verrou d'accès fichier.
            _ioSemaphore.Release();
        }
    }
}
