// Importation explicite des types WPF (évite toute ambiguïté avec System.Windows.Forms).
using System.Windows;
// Importation des interfaces et cas d'usage de la couche Application.
using RelaisOutlook.Application.Interfaces;
using RelaisOutlook.Application.UseCases;
// Importation du contrôleur System Tray, des ViewModels et de la fenêtre principale.
using RelaisOutlook.Desktop.Presentation.Tray;
using RelaisOutlook.Desktop.Presentation.ViewModels;
using RelaisOutlook.Desktop.Presentation.Views;
// Importation des constantes métier.
using RelaisOutlook.Domain.Constants;
// Importation des implémentations concrètes de la couche Infrastructure (Composition Root).
using RelaisOutlook.Infrastructure.Export;
using RelaisOutlook.Infrastructure.Network;
using RelaisOutlook.Infrastructure.Outlook;
using RelaisOutlook.Infrastructure.Persistence;
using RelaisOutlook.Infrastructure.Security;
using RelaisOutlook.Infrastructure.Startup;

// Déclaration de l'espace de noms racine de l'application Desktop.
namespace RelaisOutlook.Desktop;

/// <summary>
/// Racine de composition (Composition Root) de l'application WPF Relais Outlook.
/// Assemble toutes les couches Clean Architecture par injection de dépendances pure sans aucun conteneur NuGet,
/// gère l'icône System Tray, le lancement discret (--hidden) et la libération déterministe des ressources COM.
/// </summary>
public partial class App : System.Windows.Application
{
    // Verrou inter-processus utilisateur (Session locale uniquement, sans droits admin) évitant les doublons d'instance.
    private Mutex? _singleInstanceMutex;

    // Références conservées jusqu'à l'arrêt propre de l'application.
    private RelaisOutlookCoordinator? _coordinator;
    private OAuthBrowserMailRelayService? _oauthRelayService;
    private MainViewModel? _mainViewModel;
    private SystemTrayController? _trayController;
    private MainWindow? _mainWindow;

    /// <summary>
    /// Initialise l'application bureau lors du lancement de RelaisOutlook.exe.
    /// </summary>
    protected override async void OnStartup(StartupEventArgs e)
    {
        // Appelle le comportement de démarrage standard WPF.
        base.OnStartup(e);

        // Vérifie qu'une seule instance utilisateur de Relais Outlook tourne sur cette session Windows.
        _singleInstanceMutex = new Mutex(initiallyOwned: true, name: @"Local\RelaisOutlook_SingleInstance_User", out bool createdNew);
        if (!createdNew)
        {
            // Informe discrètement l'utilisateur qu'une instance est déjà active dans la zone de notification.
            System.Windows.MessageBox.Show(
                "Relais Outlook est déjà en cours d'exécution dans votre zone de notification (près de l'horloge Windows).",
                OutlookConstants.ApplicationDisplayName,
                MessageBoxButton.OK,
                MessageBoxImage.Information);
            Shutdown();
            return;
        }

        // Détecte si l'application a été lancée avec l'argument --hidden (démarrage automatique discret).
        bool startHidden = e.Args.Any(static arg =>
            string.Equals(arg, OutlookConstants.HiddenLaunchArgument, StringComparison.OrdinalIgnoreCase));

        // 1. Assemble manuellement la couche Infrastructure (zéro conteneur DI externe).
        IConfigurationStore configurationStore = new JsonFileConfigurationStore();
        IStartupRegistrationService startupService = new WindowsUserStartupService();
        ISecretProtector secretProtector = new WindowsDpapiSecretProtector();
        ISmtpRelayService smtpRelayService = new SmtpEmailRelayService(secretProtector);
        _oauthRelayService = new OAuthBrowserMailRelayService(secretProtector);
        IOutlookGateway outlookGateway = new AdaptiveOutlookGateway(smtpRelayService, _oauthRelayService);
        IScriptExportService exportService = new PowerShellAndZipExportService();

        // 2. Assemble la couche Application.
        RecipientManagementService recipientService = new(configurationStore, startupService);
        _coordinator = new RelaisOutlookCoordinator(
            outlookGateway,
            configurationStore,
            recipientService,
            smtpRelayService,
            secretProtector,
            _oauthRelayService);

        // 3. Initialise l'icône native de la zone de notification Windows (System Tray).
        _trayController = new SystemTrayController();

        // 4. Assemble le ViewModel principal en lui passant les rappels de thème et System Tray.
        _mainViewModel = new MainViewModel(
            _coordinator,
            exportService,
            ApplyTheme,
            isListening => _trayController.UpdateListenerStatus(isListening),
            ShowTrayNotificationWhenHidden);

        // 5. Crée la fenêtre principale liée au MainViewModel.
        _mainWindow = new MainWindow(_mainViewModel);
        MainWindow = _mainWindow;

        // 6. Connecte les actions du menu contextuel System Tray.
        _trayController.OpenRequested += (_, _) => Dispatcher.Invoke(ShowMainWindow);
        _trayController.ToggleListenerRequested += (_, _) => Dispatcher.Invoke(() => _ = _mainViewModel.ExecuteToggleListenerAsync());
        _trayController.ExitRequested += (_, _) => Dispatcher.Invoke(ExitApplicationCleanly);

        // 7. Affiche la fenêtre sauf si l'argument --hidden a été demandé au démarrage Windows.
        if (!startHidden)
        {
            _mainWindow.Show();
        }
        else
        {
            // Informe discrètement que l'application veille en arrière-plan.
            _trayController.ShowBalloonNotification(
                OutlookConstants.ApplicationDisplayName,
                "Démarré discrètement en arrière-plan. Double-cliquez sur l'icône pour ouvrir.");
        }

        // 8. Exécute le chargement asynchrone de la configuration, la détection Outlook COM et le scan initial.
        try
        {
            await _mainViewModel.InitializeAsync();
        }
        catch (Exception ex)
        {
            // Évite tout crash au démarrage et affiche un diagnostic clair.
            System.Windows.MessageBox.Show(
                $"Erreur lors de l'initialisation : {ex.Message}",
                OutlookConstants.ApplicationDisplayName,
                MessageBoxButton.OK,
                MessageBoxImage.Warning);
        }
    }

    /// <summary>
    /// Remplace dynamiquement le dictionnaire de thème Clair / Sombre à chaud dans WPF.
    /// </summary>
    private void ApplyTheme(bool darkMode)
    {
        // Choisit le fichier XAML de palette correspondant.
        Uri themeUri = new(
            darkMode ? "Presentation/Themes/DarkTheme.xaml" : "Presentation/Themes/LightTheme.xaml",
            UriKind.Relative);

        // Charge le nouveau dictionnaire de couleurs.
        ResourceDictionary newTheme = new() { Source = themeUri };

        // Remplace le premier dictionnaire fusionné (celui réservé aux couleurs de thème).
        if (Resources.MergedDictionaries.Count > 0)
        {
            Resources.MergedDictionaries[0] = newTheme;
        }
        else
        {
            Resources.MergedDictionaries.Add(newTheme);
        }
    }

    /// <summary>
    /// Restaure et met au premier plan la fenêtre principale depuis le System Tray.
    /// </summary>
    private void ShowMainWindow()
    {
        if (_mainWindow is null)
        {
            return;
        }

        // Rend la fenêtre visible si elle était masquée.
        if (!_mainWindow.IsVisible)
        {
            _mainWindow.Show();
        }

        // Restaure la fenêtre si elle était réduite.
        if (_mainWindow.WindowState == WindowState.Minimized)
        {
            _mainWindow.WindowState = WindowState.Normal;
        }

        // Met la fenêtre au premier plan.
        _mainWindow.Activate();
    }

    /// <summary>
    /// Affiche une notification System Tray uniquement lorsque la fenêtre principale n'est pas visible.
    /// </summary>
    private void ShowTrayNotificationWhenHidden(string message)
    {
        if (_mainWindow is null || !_mainWindow.IsVisible)
        {
            _trayController?.ShowBalloonNotification(OutlookConstants.ApplicationDisplayName, message);
        }
    }

    /// <summary>
    /// Ferme définitivement l'application et libère proprement COM, System Tray et Mutex.
    /// </summary>
    public void ExitApplicationCleanly()
    {
        // Autorise la fermeture définitive de la fenêtre principale sans interception vers le System Tray.
        _mainWindow?.AllowRealClose();
        _mainWindow?.Close();

        // Libère les ressources gérées et COM dans l'ordre inverse d'initialisation.
        _mainViewModel?.Dispose();
        _coordinator?.Dispose();
        _oauthRelayService?.Dispose();
        _trayController?.Dispose();
        _singleInstanceMutex?.Dispose();

        // Termine proprement la boucle WPF.
        Shutdown();
    }
}
