// Importation des types WPF nécessaires à la fenêtre et à l'événement Closing.
using System.ComponentModel;
using System.Windows;
// Importation des ViewModels liés.
using RelaisOutlook.Desktop.Presentation.ViewModels;

// Déclaration de l'espace de noms des vues WPF.
namespace RelaisOutlook.Desktop.Presentation.Views;

/// <summary>
/// Code-behind minimal Clean Code de la fenêtre principale :
/// gère uniquement la réduction dans le System Tray et l'ouverture de la modale de confirmation d'archives.
/// </summary>
public partial class MainWindow : Window
{
    // Référence au ViewModel principal.
    private readonly MainViewModel _viewModel;

    // Drapeau autorisant la fermeture définitive lorsque l'utilisateur clique sur "Quitter" dans le System Tray.
    private bool _allowRealClose;

    /// <summary>
    /// Initialise la fenêtre principale avec son ViewModel racine.
    /// </summary>
    public MainWindow(MainViewModel viewModel)
    {
        // Charge l'arborescence XAML compilée.
        InitializeComponent();

        // Associe le DataContext au ViewModel principal.
        _viewModel = viewModel ?? throw new ArgumentNullException(nameof(viewModel));
        DataContext = _viewModel;

        // S'abonne à la demande d'ouverture de la boîte de dialogue modale de redirection d'archives.
        _viewModel.ArchiveRedirectDialogRequested += OnArchiveRedirectDialogRequested;
    }

    /// <summary>
    /// Autorise la fermeture réelle de la fenêtre (appelé par App.ExitApplicationCleanly).
    /// </summary>
    public void AllowRealClose()
    {
        _allowRealClose = true;
    }

    /// <summary>
    /// Intercepte la fermeture (croix X) pour masquer discrètement la fenêtre dans la zone de notification
    /// lorsque l'écoute est active ou que l'option System Tray est activée.
    /// </summary>
    protected override void OnClosing(CancelEventArgs e)
    {
        // Si la fermeture définitive n'est pas demandée et que l'écoute tourne, masque dans le System Tray.
        if (!_allowRealClose && _viewModel.IsListening)
        {
            e.Cancel = true;
            Hide();
            return;
        }

        // Si l'utilisateur ferme normalement la fenêtre sans écoute active, quitte proprement toute l'application.
        if (!_allowRealClose && System.Windows.Application.Current is App app)
        {
            _allowRealClose = true;
            app.ExitApplicationCleanly();
        }

        base.OnClosing(e);
    }

    /// <summary>
    /// Masque volontairement la fenêtre dans la zone de notification Windows.
    /// </summary>
    private void OnMinimizeToTrayClick(object sender, RoutedEventArgs e)
    {
        Hide();
    }

    /// <summary>
    /// Ouvre la modale de confirmation des archives et lance le lot si l'utilisateur confirme.
    /// </summary>
    private async void OnArchiveRedirectDialogRequested(object? sender, ArchiveRedirectDialogViewModel dialogViewModel)
    {
        // Instancie la fenêtre modale centrée sur la fenêtre principale.
        ArchiveRedirectWindow modal = new(dialogViewModel)
        {
            Owner = IsVisible ? this : null
        };

        // Si l'utilisateur confirme, exécute immédiatement le lot de redirection.
        if (modal.ShowDialog() == true)
        {
            await _viewModel.ConfirmArchiveRedirectAsync(dialogViewModel.BuildOptions());
        }
    }
}
