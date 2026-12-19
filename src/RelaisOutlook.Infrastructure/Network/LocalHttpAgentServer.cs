// Importation de HttpListener natif .NET pour l'API HTTP locale 127.0.0.1 (zéro admin, zéro NuGet).
using System.Net;
// Importation de l'encodage UTF-8 et de System.Text.Json.
using System.Text;
using System.Text.Json;
// Importation des interfaces, modèles et cas d'usage de la couche Application.
using RelaisOutlook.Application.Interfaces;
using RelaisOutlook.Application.Models;
using RelaisOutlook.Application.UseCases;
// Importation des constantes métier.
using RelaisOutlook.Domain.Constants;

// Déclaration de l'espace de noms dédié au pont HTTP local optionnel.
namespace RelaisOutlook.Infrastructure.Network;

/// <summary>
/// Expose optionnellement une API REST JSON locale sur http://127.0.0.1:{port}/ sans droits administrateur,
/// permettant à un outil externe d'interroger l'état de Relais Outlook.
/// </summary>
public sealed class LocalHttpAgentServer : ILocalHttpAgentService
{
    // Options JSON camelCase cohérentes avec le contrat HTTP d'origine.
    private static readonly JsonSerializerOptions JsonOptions = new()
    {
        PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
        PropertyNameCaseInsensitive = true
    };

    // Référence vers le coordinateur applicatif pour déléguer toutes les opérations métier.
    private readonly RelaisOutlookCoordinator _coordinator;

    // Écouteur HTTP natif .NET.
    private HttpListener? _listener;

    // Jeton interne commandant l'arrêt propre de la boucle d'acceptation HTTP.
    private CancellationTokenSource? _loopCts;

    // Tâche de fond traitant les requêtes entrantes.
    private Task? _acceptLoopTask;

    // Indique si le serveur est actuellement démarré.
    public bool IsRunning => _listener?.IsListening == true;

    // Adresse URL complète sur laquelle le serveur écoute.
    public string ListeningUrl { get; private set; } = OutlookConstants.DefaultLocalAgentUrl;

    /// <summary>
    /// Initialise le serveur HTTP local en lui injectant le coordinateur applicatif.
    /// </summary>
    public LocalHttpAgentServer(RelaisOutlookCoordinator coordinator)
    {
        // Vérifie la validité de la dépendance injectée.
        _coordinator = coordinator ?? throw new ArgumentNullException(nameof(coordinator));
    }

    /// <summary>
    /// Démarre l'écoute sur 127.0.0.1:{port} (aucun droit administrateur requis sur Windows pour localhost/127.0.0.1).
    /// </summary>
    public Task StartAsync(int port, CancellationToken cancellationToken = default)
    {
        // Si déjà démarré, ne fait rien.
        if (IsRunning)
        {
            return Task.CompletedTask;
        }

        // Sécurise le port dans la plage utilisateur.
        int safePort = port is >= 1024 and <= 65535 ? port : OutlookConstants.DefaultLocalAgentPort;
        string prefix = $"http://127.0.0.1:{safePort}/";
        ListeningUrl = prefix.TrimEnd('/');

        // Initialise et démarre HttpListener sur l'interface de bouclage uniquement.
        _listener = new HttpListener();
        _listener.Prefixes.Add(prefix);
        _listener.Start();

        // Lance la boucle d'acceptation asynchrone en arrière-plan.
        _loopCts = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
        _acceptLoopTask = Task.Run(() => AcceptRequestsLoopAsync(_loopCts.Token), _loopCts.Token);

        return Task.CompletedTask;
    }

    /// <summary>
    /// Arrête proprement le serveur HTTP local et libère le port TCP.
    /// </summary>
    public async Task StopAsync()
    {
        // Signale l'arrêt à la boucle de fond.
        _loopCts?.Cancel();

        try
        {
            // Ferme l'écouteur pour débloquer GetContextAsync().
            _listener?.Stop();
            _listener?.Close();
        }
        catch
        {
            // Ignore les exceptions de fermeture.
        }

        // Attend brièvement la fin propre de la boucle d'acceptation.
        if (_acceptLoopTask is not null)
        {
            try
            {
                await _acceptLoopTask.ConfigureAwait(false);
            }
            catch
            {
                // Ignore les annulations attendues.
            }
        }

        // Nettoie les références internes.
        _listener = null;
        _loopCts?.Dispose();
        _loopCts = null;
        _acceptLoopTask = null;
    }

    /// <summary>
    /// Boucle principale acceptant les requêtes HTTP locales tant que le serveur est actif.
    /// </summary>
    private async Task AcceptRequestsLoopAsync(CancellationToken cancellationToken)
    {
        // Traite chaque connexion entrante jusqu'à l'annulation.
        while (!cancellationToken.IsCancellationRequested && _listener is { IsListening: true })
        {
            try
            {
                // Attend de façon asynchrone la prochaine requête HTTP.
                HttpListenerContext context = await _listener.GetContextAsync().ConfigureAwait(false);
                // Traite la requête sans bloquer les requêtes suivantes.
                _ = HandleRequestAsync(context, cancellationToken);
            }
            catch (HttpListenerException)
            {
                // Sort proprement lorsque le listener est arrêté.
                break;
            }
            catch (ObjectDisposedException)
            {
                // Sort proprement lorsque le listener est libéré.
                break;
            }
        }
    }

    /// <summary>
    /// Route et exécute une requête HTTP locale vers le coordinateur applicatif.
    /// </summary>
    private async Task HandleRequestAsync(HttpListenerContext context, CancellationToken cancellationToken)
    {
        // Extrait le chemin normalisé de la requête.
        string path = context.Request.Url?.AbsolutePath ?? "/";

        try
        {
            // Répond immédiatement aux pré-requêtes CORS OPTIONS locales.
            if (string.Equals(context.Request.HttpMethod, "OPTIONS", StringComparison.OrdinalIgnoreCase))
            {
                await WriteJsonAsync(context.Response, new { ok = true }, 200).ConfigureAwait(false);
                return;
            }

            // Route vers l'action applicative correspondante.
            switch (path)
            {
                case "/api/status":
                    await WriteJsonAsync(context.Response, new
                    {
                        platformLabel = _coordinator.EnvironmentInfo.PlatformLabel,
                        outlookVersion = _coordinator.EnvironmentInfo.OutlookVersion,
                        mapiProfile = _coordinator.EnvironmentInfo.MapiProfile,
                        powershellVersion = _coordinator.EnvironmentInfo.RuntimeVersion,
                        comAvailable = _coordinator.EnvironmentInfo.ComAvailable,
                        mode = "local_agent",
                        agentUrl = ListeningUrl,
                        listening = _coordinator.IsListening
                    }, 200).ConfigureAwait(false);
                    break;

                case "/api/scan-mailboxes":
                    await _coordinator.ScanMailboxesAsync(cancellationToken).ConfigureAwait(false);
                    await WriteJsonAsync(context.Response, new
                    {
                        stores = _coordinator.Stores,
                        folders = _coordinator.Folders,
                        emails = _coordinator.Emails
                    }, 200).ConfigureAwait(false);
                    break;

                case "/api/scan-archives":
                    await _coordinator.ScanArchivesAsync(cancellationToken).ConfigureAwait(false);
                    await WriteJsonAsync(context.Response, new
                    {
                        stores = _coordinator.Stores.Where(static s => s.StoreKind != Domain.Enums.StoreKind.Primary),
                        folders = _coordinator.Folders.Where(static f => f.IsArchive),
                        emails = _coordinator.Emails.Where(static e => e.IsArchive)
                    }, 200).ConfigureAwait(false);
                    break;

                case "/api/listener/start":
                    OperationResult startRes = await _coordinator.StartListenerAsync(cancellationToken).ConfigureAwait(false);
                    await WriteJsonAsync(context.Response, startRes, startRes.Ok ? 200 : 400).ConfigureAwait(false);
                    break;

                case "/api/listener/stop":
                    OperationResult stopRes = await _coordinator.StopListenerAsync(cancellationToken).ConfigureAwait(false);
                    await WriteJsonAsync(context.Response, stopRes, 200).ConfigureAwait(false);
                    break;

                default:
                    await WriteJsonAsync(context.Response, new { error = $"Route inconnue : {path}" }, 404).ConfigureAwait(false);
                    break;
            }
        }
        catch (Exception ex)
        {
            // Retourne une erreur JSON propre en cas d'exception inattendue.
            await WriteJsonAsync(context.Response, new { error = ex.Message }, 500).ConfigureAwait(false);
        }
    }

    /// <summary>
    /// Sérialise un objet en JSON UTF-8 et l'écrit dans la réponse HTTP.
    /// </summary>
    private static async Task WriteJsonAsync(HttpListenerResponse response, object payload, int statusCode)
    {
        // Sérialise la charge utile en octets UTF-8.
        byte[] bytes = Encoding.UTF8.GetBytes(JsonSerializer.Serialize(payload, JsonOptions));
        // Définit le code HTTP, le type MIME et les en-têtes CORS locaux.
        response.StatusCode = statusCode;
        response.ContentType = "application/json; charset=utf-8";
        response.Headers.Add("Access-Control-Allow-Origin", "*");
        response.Headers.Add("Access-Control-Allow-Methods", "GET, POST, OPTIONS");
        response.Headers.Add("Access-Control-Allow-Headers", "Content-Type");
        response.ContentLength64 = bytes.Length;
        // Écrit la réponse complète et ferme le flux.
        await response.OutputStream.WriteAsync(bytes).ConfigureAwait(false);
        response.Close();
    }

    /// <summary>
    /// Libère proprement le serveur HTTP local.
    /// </summary>
    public void Dispose()
    {
        StopAsync().GetAwaiter().GetResult();
    }
}
