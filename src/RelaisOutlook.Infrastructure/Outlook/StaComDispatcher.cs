// Importation des collections concurrentes pour la file de tâches STA.
using System.Collections.Concurrent;
// Importation de P/Invoke pour la pompe de messages Win32 indispensable aux événements COM STA.
using System.Runtime.InteropServices;
// Importation de l'attribut de plateforme Windows.
using System.Runtime.Versioning;

// Déclaration de l'espace de noms dédié à l'accès Outlook COM natif.
namespace RelaisOutlook.Infrastructure.Outlook;

/// <summary>
/// Exécute tous les appels COM/MAPI Outlook sur un thread unique dédié STA (Single-Threaded Apartment)
/// équipé d'une pompe de messages Win32 afin de recevoir les événements COM NewMailEx sans jamais bloquer l'interface WPF.
/// </summary>
[SupportedOSPlatform("windows")]
internal sealed class StaComDispatcher : IDisposable
{
    // Indicateur PeekMessage permettant de retirer les messages traités de la file Win32.
    private const uint PmRemove = 0x0001;

    // Structure Win32 MSG utilisée par PeekMessageW / TranslateMessage / DispatchMessageW.
    [StructLayout(LayoutKind.Sequential)]
    private struct NativeMsg
    {
        // Poignée de fenêtre cible du message Win32.
        public nint Hwnd;
        // Identifiant numérique du message Win32.
        public uint Message;
        // Premier paramètre du message.
        public nuint WParam;
        // Second paramètre du message.
        public nint LParam;
        // Horodatage du message.
        public uint Time;
        // Position X du curseur au moment du message.
        public int PtX;
        // Position Y du curseur au moment du message.
        public int PtY;
    }

    // Déclaration P/Invoke non bloquante pour lire les messages Win32 en attente sur le thread STA.
    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool PeekMessageW(out NativeMsg lpMsg, nint hWnd, uint wMsgFilterMin, uint wMsgFilterMax, uint wRemoveMsg);

    // Déclaration P/Invoke traduisant les messages clavier/virtuels Win32.
    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool TranslateMessage(ref NativeMsg lpMsg);

    // Déclaration P/Invoke distribuant les messages Win32 (dont les rappels COM IConnectionPoint).
    [DllImport("user32.dll")]
    private static extern nint DispatchMessageW(ref NativeMsg lpMsg);

    // File thread-safe contenant les délégués à exécuter sur le thread STA.
    private readonly ConcurrentQueue<Action> _workQueue = new();

    // Signal réveillant immédiatement la boucle STA lorsqu'un nouveau travail arrive.
    private readonly AutoResetEvent _workAvailable = new(false);

    // Jeton interne commandant l'arrêt propre du thread STA.
    private readonly CancellationTokenSource _shutdownCts = new();

    // Thread dédié configuré en mode ApartmentState.STA.
    private readonly Thread _staThread;

    // Indique si le répartiteur a déjà été libéré.
    private bool _disposed;

    /// <summary>
    /// Démarre immédiatement le thread STA en arrière-plan.
    /// </summary>
    public StaComDispatcher()
    {
        // Instancie un thread dédié nommé pour faciliter le diagnostic.
        _staThread = new Thread(RunStaMessageLoop)
        {
            // Nomme explicitement le thread dans le débogueur.
            Name = "RelaisOutlook-COM-STA",
            // Marque le thread en arrière-plan pour ne jamais empêcher la fermeture du processus.
            IsBackground = true
        };

        // Configure obligatoirement l'appartement COM en STA (requis par Outlook.Application).
        _staThread.SetApartmentState(ApartmentState.STA);

        // Lance le thread STA.
        _staThread.Start();
    }

    /// <summary>
    /// Planifie l'exécution d'une fonction sur le thread STA et retourne son résultat de manière asynchrone.
    /// </summary>
    public Task<T> InvokeAsync<T>(Func<T> func, CancellationToken cancellationToken = default)
    {
        // Rejette tout appel si le répartiteur est déjà arrêté.
        ObjectDisposedException.ThrowIf(_disposed, this);

        // Crée une source de tâche asynchrone qui ne capture pas le contexte STA lors des continuations.
        TaskCompletionSource<T> tcs = new(TaskCreationOptions.RunContinuationsAsynchronously);

        // Enfile l'action enveloppée sur la file STA.
        _workQueue.Enqueue(() =>
        {
            // Si le jeton a été annulé avant l'exécution, annule proprement la tâche.
            if (cancellationToken.IsCancellationRequested)
            {
                // Signale l'annulation.
                tcs.TrySetCanceled(cancellationToken);
                return;
            }

            try
            {
                // Exécute la fonction COM sur le thread STA et publie son résultat.
                T result = func();
                tcs.TrySetResult(result);
            }
            catch (Exception ex)
            {
                // Propage proprement toute exception COM à l'appelant asynchrone.
                tcs.TrySetException(ex);
            }
        });

        // Réveille immédiatement le thread STA.
        _workAvailable.Set();

        // Retourne la tâche asynchrone à attendre par l'appelant.
        return tcs.Task;
    }

    /// <summary>
    /// Planifie l'exécution d'une action sans valeur de retour sur le thread STA.
    /// </summary>
    public Task InvokeAsync(Action action, CancellationToken cancellationToken = default)
    {
        // Réutilise InvokeAsync<bool> pour éviter toute duplication de logique.
        return InvokeAsync(() =>
        {
            // Exécute l'action sur le thread STA.
            action();
            // Retourne une valeur factice.
            return true;
        }, cancellationToken);
    }

    /// <summary>
    /// Boucle principale du thread STA alternant pompe de messages Win32 (COM) et dépilement des tâches.
    /// </summary>
    private void RunStaMessageLoop()
    {
        // Continue tant que l'arrêt propre n'est pas demandé.
        while (!_shutdownCts.IsCancellationRequested)
        {
            // Pompe tous les messages Win32 en attente (nécessaire pour livrer les événements NewMailEx COM).
            PumpPendingWin32Messages();

            // Exécute toutes les actions C# en attente dans la file STA.
            while (_workQueue.TryDequeue(out Action? workItem))
            {
                // Exécute le délégué courant.
                workItem();
                // Pompe de nouveau entre deux travaux pour garder COM réactif.
                PumpPendingWin32Messages();
            }

            // Attend brièvement (25 ms) ou jusqu'au prochain réveil pour consommer 0 % de CPU au repos.
            _workAvailable.WaitOne(25);
        }

        // Exécute les dernières actions de nettoyage en attente avant de quitter le thread STA.
        while (_workQueue.TryDequeue(out Action? remaining))
        {
            // Exécute l'action finale (ex. libération des objets COM).
            remaining();
        }
    }

    /// <summary>
    /// Dépile et distribue tous les messages Win32 actuellement présents dans la file du thread STA.
    /// </summary>
    private static void PumpPendingWin32Messages()
    {
        // Retire et traite chaque message Win32 sans bloquer s'il n'y en a aucun.
        while (PeekMessageW(out NativeMsg msg, nint.Zero, 0, 0, PmRemove))
        {
            // Traduit les messages virtuels si nécessaire.
            _ = TranslateMessage(ref msg);
            // Distribue le message vers le destinataire COM / Win32.
            _ = DispatchMessageW(ref msg);
        }
    }

    /// <summary>
    /// Arrête proprement le thread STA et libère les ressources de synchronisation.
    /// </summary>
    public void Dispose()
    {
        // Évite toute double libération.
        if (_disposed)
        {
            // Quitte immédiatement.
            return;
        }

        // Marque l'instance comme libérée.
        _disposed = true;
        // Signale l'arrêt de la boucle STA.
        _shutdownCts.Cancel();
        // Réveille immédiatement le thread s'il attendait.
        _workAvailable.Set();

        // Attend brièvement la sortie propre du thread STA si l'appel ne vient pas du thread lui-même.
        if (Thread.CurrentThread != _staThread && _staThread.IsAlive)
        {
            // Accorde jusqu'à 2 secondes pour le nettoyage COM.
            _staThread.Join(TimeSpan.FromSeconds(2));
        }

        // Libère les objets système internes.
        _workAvailable.Dispose();
        _shutdownCts.Dispose();
    }
}
