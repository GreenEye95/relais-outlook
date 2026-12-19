// Importation de l'interface standard ICommand de WPF.
using System.Windows.Input;

// Déclaration de l'espace de noms dédié aux primitives MVVM sans dépendance externe.
namespace RelaisOutlook.Desktop.Presentation.Mvvm;

/// <summary>
/// Implémentation synchrone légère de <see cref="ICommand"/> reliant les boutons XAML aux méthodes des ViewModels.
/// </summary>
public sealed class RelayCommand : ICommand
{
    // Action exécutée lorsque l'utilisateur active la commande.
    private readonly Action<object?> _execute;

    // Prédicat facultatif déterminant si la commande est actuellement activable.
    private readonly Predicate<object?>? _canExecute;

    /// <summary>
    /// Événement signalant à WPF de réévaluer l'état actif/désactivé des boutons liés.
    /// </summary>
    public event EventHandler? CanExecuteChanged;

    /// <summary>
    /// Initialise une commande sans paramètre explicite.
    /// </summary>
    public RelayCommand(Action execute, Func<bool>? canExecute = null)
        : this(
            _ => execute(),
            canExecute is null ? null : _ => canExecute())
    {
        // Vérifie que le délégué d'exécution n'est pas nul.
        ArgumentNullException.ThrowIfNull(execute);
    }

    /// <summary>
    /// Initialise une commande acceptant un paramètre de commande XAML.
    /// </summary>
    public RelayCommand(Action<object?> execute, Predicate<object?>? canExecute = null)
    {
        // Vérifie la validité de l'action.
        _execute = execute ?? throw new ArgumentNullException(nameof(execute));
        // Conserve le prédicat d'activation facultatif.
        _canExecute = canExecute;
    }

    /// <summary>
    /// Indique si la commande peut être exécutée dans l'état actuel.
    /// </summary>
    public bool CanExecute(object? parameter) => _canExecute is null || _canExecute(parameter);

    /// <summary>
    /// Exécute l'action associée si elle est autorisée.
    /// </summary>
    public void Execute(object? parameter) => _execute(parameter);

    /// <summary>
    /// Demande explicitement à WPF de rafraîchir l'état actif/inactif des boutons liés.
    /// </summary>
    public void NotifyCanExecuteChanged() => CanExecuteChanged?.Invoke(this, EventArgs.Empty);
}

/// <summary>
/// Implémentation asynchrone sécurisée de <see cref="ICommand"/> empêchant les doubles clics simultanés
/// et protégeant le thread UI contre toute exception non gérée.
/// </summary>
public sealed class AsyncRelayCommand : ICommand
{
    // Fonction asynchrone exécutée par la commande.
    private readonly Func<object?, Task> _executeAsync;

    // Prédicat facultatif d'activation.
    private readonly Predicate<object?>? _canExecute;

    // Rappel optionnel permettant de remonter proprement une erreur dans la barre de notification.
    private readonly Action<Exception>? _onError;

    // Drapeau empêchant le ré-entrage pendant une exécution asynchrone en cours.
    private bool _isExecuting;

    /// <summary>
    /// Événement signalant à WPF de réévaluer CanExecute.
    /// </summary>
    public event EventHandler? CanExecuteChanged;

    /// <summary>
    /// Initialise une commande asynchrone sans paramètre.
    /// </summary>
    public AsyncRelayCommand(Func<Task> executeAsync, Func<bool>? canExecute = null, Action<Exception>? onError = null)
        : this(
            _ => executeAsync(),
            canExecute is null ? null : _ => canExecute(),
            onError)
    {
        // Vérifie la validité du délégué asynchrone.
        ArgumentNullException.ThrowIfNull(executeAsync);
    }

    /// <summary>
    /// Initialise une commande asynchrone avec paramètre.
    /// </summary>
    public AsyncRelayCommand(Func<object?, Task> executeAsync, Predicate<object?>? canExecute = null, Action<Exception>? onError = null)
    {
        // Stocke les dépendances de la commande.
        _executeAsync = executeAsync ?? throw new ArgumentNullException(nameof(executeAsync));
        _canExecute = canExecute;
        _onError = onError;
    }

    /// <summary>
    /// Retourne true uniquement si aucune exécution n'est déjà en cours et que le prédicat l'autorise.
    /// </summary>
    public bool CanExecute(object? parameter) => !_isExecuting && (_canExecute is null || _canExecute(parameter));

    /// <summary>
    /// Lance l'exécution asynchrone en protégeant l'état de verrouillage et les exceptions.
    /// </summary>
    public async void Execute(object? parameter)
    {
        // Ignore si déjà en cours ou désactivée.
        if (!CanExecute(parameter))
        {
            return;
        }

        // Verrouille la commande et rafraîchit l'état des boutons.
        _isExecuting = true;
        NotifyCanExecuteChanged();

        try
        {
            // Exécute la tâche asynchrone sur le contexte courant.
            await _executeAsync(parameter);
        }
        catch (Exception ex)
        {
            // Remonte l'exception au gestionnaire de notification plutôt que de faire planter WPF.
            _onError?.Invoke(ex);
        }
        finally
        {
            // Libère systématiquement la commande et réactive les boutons.
            _isExecuting = false;
            NotifyCanExecuteChanged();
        }
    }

    /// <summary>
    /// Demande à WPF de réévaluer l'état de la commande.
    /// </summary>
    public void NotifyCanExecuteChanged() => CanExecuteChanged?.Invoke(this, EventArgs.Empty);
}
