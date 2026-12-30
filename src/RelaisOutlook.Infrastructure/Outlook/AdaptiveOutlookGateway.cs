// Importation des clients HTTP et sérialisation JSON intégrés à .NET (zéro NuGet).
using System.Net.Http.Json;
using System.Text.Json;
// Importation des interfaces et modèles de la couche Application.
using RelaisOutlook.Application.Interfaces;
using RelaisOutlook.Application.Models;
// Importation des constantes, entités et énumérations du domaine.
using RelaisOutlook.Domain.Constants;
using RelaisOutlook.Domain.Entities;
using RelaisOutlook.Domain.Enums;

// Déclaration de l'espace de noms dédié aux passerelles Outlook.
namespace RelaisOutlook.Infrastructure.Outlook;

/// <summary>
/// Passerelle de production implémentant <see cref="IOutlookGateway"/> :
/// 1. Tente automatiquement la connexion COM native C# vers Microsoft Outlook Classic sur Windows 10/11.
/// 2. Peut également interroger un agent HTTP local (127.0.0.1) si l'utilisateur en configure un.
/// 3. Passe en état <see cref="ConnectionMode.Disconnected"/> si aucune liaison réelle n'est disponible (zéro simulation).
/// </summary>
public sealed class AdaptiveOutlookGateway : IOutlookGateway
{
    // Options JSON tolérantes à la casse pour dialoguer avec un éventuel agent HTTP local.
    private static readonly JsonSerializerOptions JsonOptions = new() { PropertyNameCaseInsensitive = true };

    // Message standard retourné lorsqu'Outlook Classic COM/MAPI n'est pas connecté.
    private const string DisconnectedErrorMessage =
        "Microsoft Outlook Classic (COM/MAPI) n'est pas connecté. Ouvrez Outlook Classic puis réessayez.";

    // Client HTTP standard avec délai court dédié à la détection d'un éventuel agent local sur 127.0.0.1.
    private readonly HttpClient _httpClient = new() { Timeout = TimeSpan.FromSeconds(3) };

    // Passerelle COM native Windows (instanciée uniquement si l'OS est Windows).
    private readonly WindowsComOutlookGateway? _windowsComGateway;

    // État courant de l'environnement détecté.
    private SystemEnvironmentInfo _currentEnvironment;

    // Indique si la passerelle a déjà été libérée.
    private bool _disposed;

    /// <summary>
    /// Événement relayant les nouveaux emails détectés par COM natif.
    /// </summary>
    public event EventHandler<OutlookEmail>? IncomingMailDetected;

    /// <summary>
    /// Événement relayant les journaux techniques internes.
    /// </summary>
    public event EventHandler<ListenerEventLog>? LogRecorded;

    /// <summary>
    /// Initialise la passerelle en instanciant le pont COM uniquement sous Windows.
    /// </summary>
    public AdaptiveOutlookGateway(
        ISmtpRelayService? smtpRelayService = null,
        IOAuthBrowserRelayService? oauthRelayService = null)
    {
        // Initialise l'environnement à l'état déconnecté avant la détection asynchrone.
        _currentEnvironment = BuildDisconnectedEnvironment();

        // Instancie la passerelle COM C# native uniquement lorsque l'application tourne sur Windows.
        if (OperatingSystem.IsWindows())
        {
            // Crée le moteur COM STA natif avec support optionnel des relais SMTP externe et OAuth navigateur.
            _windowsComGateway = new WindowsComOutlookGateway(smtpRelayService, oauthRelayService);
            // Relaie les emails temps réel vers les abonnés de la passerelle.
            _windowsComGateway.IncomingMailDetected += (sender, mail) => IncomingMailDetected?.Invoke(this, mail);
            // Relaie les journaux techniques.
            _windowsComGateway.LogRecorded += (sender, log) => LogRecorded?.Invoke(this, log);
        }
    }

    /// <summary>
    /// Détecte la connexion réelle disponible (COM natif Windows ou Agent HTTP local).
    /// </summary>
    public async Task<SystemEnvironmentInfo> DetectEnvironmentAsync(string? agentUrl = null, CancellationToken cancellationToken = default)
    {
        // Normalise l'URL d'agent éventuellement fournie.
        string effectiveUrl = string.IsNullOrWhiteSpace(agentUrl)
            ? OutlookConstants.DefaultLocalAgentUrl
            : agentUrl.Trim().TrimEnd('/');

        // Priorité 1 : si l'utilisateur n'a pas saisi une URL spécifique, tente d'abord COM natif Windows.
        if (OperatingSystem.IsWindows() && _windowsComGateway is not null && string.IsNullOrWhiteSpace(agentUrl))
        {
            // Tente de se connecter directement à Outlook.Application en C# pur (sans PowerShell).
            SystemEnvironmentInfo? comEnv = await _windowsComGateway.TryConnectAndDetectAsync(cancellationToken).ConfigureAwait(false);
            if (comEnv is not null)
            {
                // Mémorise et retourne l'environnement COM natif Windows 10/11.
                _currentEnvironment = comEnv;
                return _currentEnvironment;
            }
        }

        // Priorité 2 : si une URL d'agent local est testée, tente une requête rapide GET /api/status sur 127.0.0.1.
        if (!string.IsNullOrWhiteSpace(agentUrl))
        {
            // Vérifie si l'agent HTTP local répond sur l'adresse demandée.
            SystemEnvironmentInfo? httpEnv = await TryDetectLocalHttpAgentAsync(effectiveUrl, cancellationToken).ConfigureAwait(false);
            if (httpEnv is not null)
            {
                // Mémorise et retourne l'environnement agent HTTP local.
                _currentEnvironment = httpEnv;
                return _currentEnvironment;
            }

            // Si aucun agent HTTP ne répond mais qu'Outlook COM natif est disponible sur Windows, tente COM en secours.
            if (OperatingSystem.IsWindows() && _windowsComGateway is not null)
            {
                SystemEnvironmentInfo? comFallback = await _windowsComGateway.TryConnectAndDetectAsync(cancellationToken).ConfigureAwait(false);
                if (comFallback is not null)
                {
                    comFallback.AgentUrl = effectiveUrl;
                    _currentEnvironment = comFallback;
                    return _currentEnvironment;
                }
            }
        }

        // Aucune liaison Outlook réelle détectée : reste explicitement en état déconnecté.
        _currentEnvironment = BuildDisconnectedEnvironment(effectiveUrl);
        return _currentEnvironment;
    }

    /// <summary>
    /// Liste les comptes d'envoi configurés dans le profil Outlook local.
    /// </summary>
    public async Task<IReadOnlyList<OutlookAccount>> GetAccountsAsync(CancellationToken cancellationToken = default)
    {
        if (_currentEnvironment.Mode == ConnectionMode.NativeWindowsCom
            && OperatingSystem.IsWindows()
            && _windowsComGateway is not null)
        {
            return await _windowsComGateway.GetAccountsAsync(cancellationToken).ConfigureAwait(false);
        }

        return Array.Empty<OutlookAccount>();
    }

    /// <summary>
    /// Scanne toutes les boîtes Outlook selon le mode de connexion actif.
    /// </summary>
    public async Task<ScanResult> ScanMailboxesAsync(CancellationToken cancellationToken = default)
    {
        // Mode COM natif Windows.
        if (_currentEnvironment.Mode == ConnectionMode.NativeWindowsCom
            && OperatingSystem.IsWindows()
            && _windowsComGateway is not null)
        {
            return await _windowsComGateway.ScanStoresAsync(archivesOnly: false, cancellationToken).ConfigureAwait(false);
        }

        // Mode agent HTTP local.
        if (_currentEnvironment.Mode == ConnectionMode.LocalAgentHttp)
        {
            ScanResult? remote = await _httpClient
                .GetFromJsonAsync<ScanResult>($"{_currentEnvironment.AgentUrl}/api/scan-mailboxes", JsonOptions, cancellationToken)
                .ConfigureAwait(false);
            return remote ?? new ScanResult();
        }

        // Aucune connexion active : signale clairement l'indisponibilité d'Outlook.
        throw new InvalidOperationException(DisconnectedErrorMessage);
    }

    /// <summary>
    /// Scanne uniquement les archives en ligne et les fichiers .pst selon le mode actif.
    /// </summary>
    public async Task<ScanResult> ScanArchivesAsync(CancellationToken cancellationToken = default)
    {
        // Mode COM natif Windows.
        if (_currentEnvironment.Mode == ConnectionMode.NativeWindowsCom
            && OperatingSystem.IsWindows()
            && _windowsComGateway is not null)
        {
            return await _windowsComGateway.ScanStoresAsync(archivesOnly: true, cancellationToken).ConfigureAwait(false);
        }

        // Mode agent HTTP local.
        if (_currentEnvironment.Mode == ConnectionMode.LocalAgentHttp)
        {
            ScanResult? remote = await _httpClient
                .GetFromJsonAsync<ScanResult>($"{_currentEnvironment.AgentUrl}/api/scan-archives", JsonOptions, cancellationToken)
                .ConfigureAwait(false);
            return remote ?? new ScanResult();
        }

        // Aucune connexion active : signale clairement l'indisponibilité d'Outlook.
        throw new InvalidOperationException(DisconnectedErrorMessage);
    }

    /// <summary>
    /// Monte un fichier .pst dans Outlook via MAPI (AddStore).
    /// </summary>
    public async Task<MountPstResult> MountPstFileAsync(MountPstRequest request, CancellationToken cancellationToken = default)
    {
        // Mode COM natif Windows.
        if (_currentEnvironment.Mode == ConnectionMode.NativeWindowsCom
            && OperatingSystem.IsWindows()
            && _windowsComGateway is not null)
        {
            return await _windowsComGateway.MountPstFileAsync(request, cancellationToken).ConfigureAwait(false);
        }

        // Mode agent HTTP local.
        if (_currentEnvironment.Mode == ConnectionMode.LocalAgentHttp)
        {
            using HttpResponseMessage response = await _httpClient
                .PostAsJsonAsync($"{_currentEnvironment.AgentUrl}/api/pst/mount", new { filePath = request.FilePath }, cancellationToken)
                .ConfigureAwait(false);

            if (!response.IsSuccessStatusCode)
            {
                return new MountPstResult { Ok = false, Error = $"Impossible de monter le fichier .pst ({(int)response.StatusCode})." };
            }

            MountPstResult? result = await response.Content.ReadFromJsonAsync<MountPstResult>(JsonOptions, cancellationToken).ConfigureAwait(false);
            return result ?? new MountPstResult { Ok = false, Error = "Réponse vide de l'agent local." };
        }

        // Aucune connexion active.
        return new MountPstResult { Ok = false, Error = DisconnectedErrorMessage };
    }

    /// <summary>
    /// Démonte un fichier .pst d'Outlook via MAPI (RemoveStore).
    /// </summary>
    public async Task<OperationResult> UnmountPstFileAsync(string storeId, CancellationToken cancellationToken = default)
    {
        // Mode COM natif Windows.
        if (_currentEnvironment.Mode == ConnectionMode.NativeWindowsCom
            && OperatingSystem.IsWindows()
            && _windowsComGateway is not null)
        {
            return await _windowsComGateway.UnmountPstFileAsync(storeId, cancellationToken).ConfigureAwait(false);
        }

        // Mode agent HTTP local.
        if (_currentEnvironment.Mode == ConnectionMode.LocalAgentHttp)
        {
            using HttpResponseMessage response = await _httpClient
                .PostAsJsonAsync($"{_currentEnvironment.AgentUrl}/api/pst/unmount", new { storeId }, cancellationToken)
                .ConfigureAwait(false);
            return response.IsSuccessStatusCode
                ? OperationResult.Success("Fichier .pst démonté via l'agent local.")
                : OperationResult.Failure($"Impossible de démonter le .pst ({(int)response.StatusCode}).");
        }

        // Aucune connexion active.
        return OperationResult.Failure(DisconnectedErrorMessage);
    }

    /// <summary>
    /// Active l'écoute temps réel NewMailEx selon le mode de connexion actif.
    /// </summary>
    public async Task<OperationResult> StartListenerAsync(
        IReadOnlyList<string> recipients,
        ForwardingRules rules,
        SenderRelayConfig? senderRelay = null,
        CancellationToken cancellationToken = default)
    {
        // Mode COM natif Windows.
        if (_currentEnvironment.Mode == ConnectionMode.NativeWindowsCom
            && OperatingSystem.IsWindows()
            && _windowsComGateway is not null)
        {
            return await _windowsComGateway.StartListenerAsync(recipients, rules, senderRelay, cancellationToken).ConfigureAwait(false);
        }

        // Mode agent HTTP local.
        if (_currentEnvironment.Mode == ConnectionMode.LocalAgentHttp)
        {
            using HttpResponseMessage response = await _httpClient
                .PostAsJsonAsync($"{_currentEnvironment.AgentUrl}/api/listener/start", new { recipients, rules }, cancellationToken)
                .ConfigureAwait(false);
            return response.IsSuccessStatusCode
                ? OperationResult.Success("Écoute NewMailEx activée sur l'agent local.")
                : OperationResult.Failure($"Impossible de démarrer l'écoute ({(int)response.StatusCode}).");
        }

        // Aucune connexion active.
        return OperationResult.Failure(DisconnectedErrorMessage);
    }

    /// <summary>
    /// Arrête l'écoute temps réel selon le mode actif.
    /// </summary>
    public async Task<OperationResult> StopListenerAsync(CancellationToken cancellationToken = default)
    {
        // Mode COM natif Windows.
        if (_currentEnvironment.Mode == ConnectionMode.NativeWindowsCom
            && OperatingSystem.IsWindows()
            && _windowsComGateway is not null)
        {
            return await _windowsComGateway.StopListenerAsync(cancellationToken).ConfigureAwait(false);
        }

        // Mode agent HTTP local.
        if (_currentEnvironment.Mode == ConnectionMode.LocalAgentHttp)
        {
            using HttpResponseMessage response = await _httpClient
                .PostAsync($"{_currentEnvironment.AgentUrl}/api/listener/stop", null, cancellationToken)
                .ConfigureAwait(false);
            return response.IsSuccessStatusCode
                ? OperationResult.Success("Écoute NewMailEx arrêtée sur l'agent local.")
                : OperationResult.Failure($"Impossible d'arrêter l'écoute ({(int)response.StatusCode}).");
        }

        // Déjà déconnecté : arrêt idempotent.
        return OperationResult.Success("Écoute NewMailEx arrêtée.");
    }

    /// <summary>
    /// Transfère les emails ciblés selon le mode de connexion actif.
    /// </summary>
    public async Task<IReadOnlyList<ForwardEmailItemResult>> ForwardEmailsAsync(
        IReadOnlyList<string> entryIds,
        IReadOnlyList<string> recipients,
        bool markAsRead,
        bool tagForwardedCategory = true,
        SenderRelayConfig? senderRelay = null,
        CancellationToken cancellationToken = default)
    {
        // Mode COM natif Windows.
        if (_currentEnvironment.Mode == ConnectionMode.NativeWindowsCom
            && OperatingSystem.IsWindows()
            && _windowsComGateway is not null)
        {
            return await _windowsComGateway
                .ForwardEmailsAsync(entryIds, recipients, markAsRead, tagForwardedCategory, senderRelay, cancellationToken)
                .ConfigureAwait(false);
        }

        // Mode agent HTTP local.
        if (_currentEnvironment.Mode == ConnectionMode.LocalAgentHttp)
        {
            using HttpResponseMessage response = await _httpClient
                .PostAsJsonAsync(
                    $"{_currentEnvironment.AgentUrl}/api/forward-emails",
                    new { entryIds, recipients, markAsRead },
                    cancellationToken)
                .ConfigureAwait(false);

            response.EnsureSuccessStatusCode();
            ForwardResponseEnvelope? envelope = await response.Content
                .ReadFromJsonAsync<ForwardResponseEnvelope>(JsonOptions, cancellationToken)
                .ConfigureAwait(false);
            return envelope?.Results ?? new List<ForwardEmailItemResult>();
        }

        // Aucune connexion active : retourne un échec explicite pour chaque message demandé.
        return entryIds
            .Select(static id => new ForwardEmailItemResult
            {
                EntryId = id,
                Ok = false,
                Error = DisconnectedErrorMessage
            })
            .ToList();
    }

    /// <summary>
    /// Construit la fiche d'environnement décrivant l'absence de connexion Outlook active.
    /// </summary>
    private static SystemEnvironmentInfo BuildDisconnectedEnvironment(string? agentUrl = null)
    {
        string platform = OperatingSystem.IsWindows()
            ? (Environment.OSVersion.Version.Build >= 22000 ? "Windows 11" : "Windows 10")
            : Environment.OSVersion.Platform.ToString();

        return new SystemEnvironmentInfo
        {
            PlatformLabel = platform,
            OutlookVersion = "Microsoft Outlook Classic non détecté",
            MapiProfile = "Non connecté",
            RuntimeVersion = $".NET {Environment.Version}",
            ComAvailable = false,
            Mode = ConnectionMode.Disconnected,
            AgentUrl = string.IsNullOrWhiteSpace(agentUrl) ? OutlookConstants.DefaultLocalAgentUrl : agentUrl
        };
    }

    /// <summary>
    /// Tente de joindre un pont HTTP local sur 127.0.0.1 pour vérifier son état.
    /// </summary>
    private async Task<SystemEnvironmentInfo?> TryDetectLocalHttpAgentAsync(string agentUrl, CancellationToken cancellationToken)
    {
        try
        {
            // Envoie une requête rapide vers /api/status.
            using HttpResponseMessage response = await _httpClient
                .GetAsync($"{agentUrl}/api/status", cancellationToken)
                .ConfigureAwait(false);

            // Abandonne si le statut HTTP n'est pas 2xx.
            if (!response.IsSuccessStatusCode)
            {
                return null;
            }

            // Lit et parse la réponse JSON.
            using JsonDocument doc = JsonDocument.Parse(await response.Content.ReadAsStringAsync(cancellationToken).ConfigureAwait(false));
            JsonElement root = doc.RootElement;

            // Construit la fiche d'environnement agent local.
            return new SystemEnvironmentInfo
            {
                PlatformLabel = root.TryGetProperty("platformLabel", out JsonElement p) ? p.GetString() ?? "Windows 10/11" : "Windows 10/11",
                OutlookVersion = root.TryGetProperty("outlookVersion", out JsonElement v) ? v.GetString() ?? "Outlook Desktop COM" : "Outlook Desktop COM",
                MapiProfile = root.TryGetProperty("mapiProfile", out JsonElement m) ? m.GetString() ?? "Profil par défaut" : "Profil par défaut",
                RuntimeVersion = root.TryGetProperty("powershellVersion", out JsonElement ps) ? $"Agent HTTP ({ps.GetString()})" : "Agent HTTP local",
                ComAvailable = root.TryGetProperty("comAvailable", out JsonElement c) && c.GetBoolean(),
                Mode = ConnectionMode.LocalAgentHttp,
                AgentUrl = agentUrl
            };
        }
        catch
        {
            // Aucun agent local joignable sur cette URL.
            return null;
        }
    }

    /// <summary>
    /// Libère proprement le client HTTP et la passerelle COM Windows éventuelle.
    /// </summary>
    public void Dispose()
    {
        if (_disposed)
        {
            return;
        }

        if (OperatingSystem.IsWindows())
        {
            _windowsComGateway?.Dispose();
        }
        _httpClient.Dispose();
        _disposed = true;
    }

    // Enveloppe interne utilisée uniquement pour désérialiser la réponse /api/forward-emails.
    private sealed class ForwardResponseEnvelope
    {
        // Liste des résultats unitaires retournés par l'agent HTTP.
        public List<ForwardEmailItemResult> Results { get; set; } = new();
    }
}
