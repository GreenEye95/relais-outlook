// Déclaration de l'espace de noms dédié aux cas d'usage applicatifs.
namespace RelaisOutlook.Application.UseCases;

/// <summary>
/// Contrôle de manière thread-safe la mise en pause, la reprise et l'annulation d'un transfert d'archives par lot.
/// </summary>
public sealed class BatchExecutionController
{
    // Verrou privé garantissant la cohérence concurrente des indicateurs de contrôle.
    private readonly object _syncLock = new();

    // Indique si le lot est actuellement suspendu par l'utilisateur.
    private bool _isPaused;

    // Indique si l'annulation du lot a été demandée.
    private bool _isCancelled;

    /// <summary>
    /// Retourne true si le lot est actuellement en pause.
    /// </summary>
    public bool IsPaused
    {
        get
        {
            // Protège la lecture concurrente du drapeau de pause.
            lock (_syncLock)
            {
                // Retourne l'état courant de pause.
                return _isPaused;
            }
        }
    }

    /// <summary>
    /// Retourne true si le lot a été annulé.
    /// </summary>
    public bool IsCancelled
    {
        get
        {
            // Protège la lecture concurrente du drapeau d'annulation.
            lock (_syncLock)
            {
                // Retourne l'état courant d'annulation.
                return _isCancelled;
            }
        }
    }

    /// <summary>
    /// Réinitialise les drapeaux avant le démarrage d'un nouveau lot.
    /// </summary>
    public void Reset()
    {
        // Protège la réinitialisation atomique des deux drapeaux.
        lock (_syncLock)
        {
            // Remet la pause à faux.
            _isPaused = false;
            // Remet l'annulation à faux.
            _isCancelled = false;
        }
    }

    /// <summary>
    /// Bascule l'état Pause / Reprise et retourne le nouvel état de pause.
    /// </summary>
    public bool TogglePause()
    {
        // Protège la bascule atomique du drapeau de pause.
        lock (_syncLock)
        {
            // Inverse l'état de pause uniquement si le lot n'est pas déjà annulé.
            if (!_isCancelled)
            {
                // Bascule pause <-> actif.
                _isPaused = !_isPaused;
            }

            // Retourne le nouvel état de pause.
            return _isPaused;
        }
    }

    /// <summary>
    /// Demande l'annulation immédiate du lot et lève automatiquement une éventuelle pause.
    /// </summary>
    public void Cancel()
    {
        // Protège l'écriture atomique des drapeaux d'arrêt.
        lock (_syncLock)
        {
            // Active le drapeau d'annulation.
            _isCancelled = true;
            // Lève la pause pour débloquer immédiatement toute attente en cours.
            _isPaused = false;
        }
    }

    /// <summary>
    /// Attend de manière asynchrone tant que le lot est en pause et non annulé.
    /// </summary>
    /// <param name="cancellationToken">Jeton d'annulation global.</param>
    public async Task WaitWhilePausedAsync(CancellationToken cancellationToken)
    {
        // Boucle d'attente coopérative sans bloquer aucun thread UI.
        while (IsPaused && !IsCancelled && !cancellationToken.IsCancellationRequested)
        {
            // Patiente brièvement (150 ms) avant de réévaluer l'état de pause.
            await Task.Delay(150, cancellationToken).ConfigureAwait(false);
        }
    }
}
