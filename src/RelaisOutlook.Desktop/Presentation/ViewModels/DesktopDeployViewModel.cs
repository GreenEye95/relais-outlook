// Importation des entrées/sorties disque standard .NET et du presse-papiers WPF.
using System.IO;
using System.Windows;
using Microsoft.Win32;
// Importation des interfaces, modèles et cas d'usage applicatifs.
using RelaisOutlook.Application.Interfaces;
using RelaisOutlook.Application.Models;
using RelaisOutlook.Application.UseCases;
// Importation des primitives MVVM.
using RelaisOutlook.Desktop.Presentation.Mvvm;
// Importation des constantes, entités et énumérations du domaine.
using RelaisOutlook.Domain.Constants;
using RelaisOutlook.Domain.Entities;
using RelaisOutlook.Domain.Enums;

// Déclaration de l'espace de noms dédié aux ViewModels WPF.
namespace RelaisOutlook.Desktop.Presentation.ViewModels;

/// <summary>
/// ViewModel de la vue "Déploiement Bureau" : diagnostic Outlook COM/MAPI, test d'agent local,
/// interrupteur de démarrage Windows sans droits admin, export .zip/.ps1/.bat et inspecteur de code.
/// </summary>
public sealed class DesktopDeployViewModel : ObservableObject
{
    // Dépendances injectées.
    private readonly RelaisOutlookCoordinator _coordinator;
    private readonly IScriptExportService _exportService;
    private readonly RecipientsViewModel _recipientsViewModel;
    private readonly Action<string> _raiseNotice;

    // URL saisie pour tester un pont local.
    private string _agentUrlInput = OutlookConstants.DefaultLocalAgentUrl;

    // Onglet actif de l'inspecteur de code ("standalone", "agent", "startup", "launcher").
    private string _previewTab = "standalone";

    // Message de retour après test de connexion.
    private string? _connectionFeedback;

    // États transitoires d'UI.
    private bool _isTestingConnection;
    private bool _copiedToClipboard;
    private bool _isSyncingStartup;
    private bool _launchAtStartup;

    // Commandes exposées à la vue XAML.
    public AsyncRelayCommand TestConnectionCommand { get; }
    public AsyncRelayCommand ReconnectNativeComCommand { get; }
    public RelayCommand SelectPreviewTabCommand { get; }
    public RelayCommand CopyCodeCommand { get; }
    public RelayCommand ExportStandalonePs1Command { get; }
    public RelayCommand ExportAgentZipCommand { get; }
    public RelayCommand ExportPortableZipCommand { get; }

    /// <summary>
    /// Initialise le ViewModel de déploiement et d'export.
    /// </summary>
    public DesktopDeployViewModel(
        RelaisOutlookCoordinator coordinator,
        IScriptExportService exportService,
        RecipientsViewModel recipientsViewModel,
        Action<string> raiseNotice)
    {
        _coordinator = coordinator ?? throw new ArgumentNullException(nameof(coordinator));
        _exportService = exportService ?? throw new ArgumentNullException(nameof(exportService));
        _recipientsViewModel = recipientsViewModel ?? throw new ArgumentNullException(nameof(recipientsViewModel));
        _raiseNotice = raiseNotice ?? throw new ArgumentNullException(nameof(raiseNotice));

        // Commande testant l'URL d'agent HTTP local saisie.
        TestConnectionCommand = new AsyncRelayCommand(() => ExecuteTestConnectionAsync(_agentUrlInput));

        // Commande retentant directement la connexion COM native C# vers Microsoft Outlook Classic.
        ReconnectNativeComCommand = new AsyncRelayCommand(() => ExecuteTestConnectionAsync(null));

        // Commande basculant l'onglet de l'inspecteur de scripts.
        SelectPreviewTabCommand = new RelayCommand(param =>
        {
            if (param is string tab)
            {
                PreviewTab = tab;
            }
        });

        // Commande copiant le script affiché dans le presse-papiers Windows.
        CopyCodeCommand = new RelayCommand(ExecuteCopyCode);

        // Commandes d'export natif via SaveFileDialog (zéro dépendance externe).
        ExportStandalonePs1Command = new RelayCommand(ExecuteExportStandalonePs1);
        ExportAgentZipCommand = new RelayCommand(ExecuteExportAgentZip);
        ExportPortableZipCommand = new RelayCommand(ExecuteExportPortableZip);
    }

    // URL du pont local éditable.
    public string AgentUrlInput
    {
        get => _agentUrlInput;
        set => SetProperty(ref _agentUrlInput, value);
    }

    // Onglet courant de l'inspecteur de code.
    public string PreviewTab
    {
        get => _previewTab;
        set
        {
            if (SetProperty(ref _previewTab, value))
            {
                OnPropertyChanged(nameof(CurrentCodePreview));
            }
        }
    }

    // Feedback texte du dernier test de liaison.
    public string? ConnectionFeedback
    {
        get => _connectionFeedback;
        private set => SetProperty(ref _connectionFeedback, value);
    }

    // Indique qu'un test de connexion est en cours.
    public bool IsTestingConnection
    {
        get => _isTestingConnection;
        private set
        {
            if (SetProperty(ref _isTestingConnection, value))
            {
                OnPropertyChanged(nameof(TestButtonLabel));
            }
        }
    }

    // Indique que le code vient d'être copié.
    public bool CopiedToClipboard
    {
        get => _copiedToClipboard;
        private set
        {
            if (SetProperty(ref _copiedToClipboard, value))
            {
                OnPropertyChanged(nameof(CopyButtonLabel));
            }
        }
    }

    // Interrupteur rapide du démarrage automatique sans droits admin.
    public bool LaunchAtStartup
    {
        get => _launchAtStartup;
        set
        {
            if (SetProperty(ref _launchAtStartup, value) && !_isSyncingStartup)
            {
                _ = _recipientsViewModel.ApplyWindowsStartupAsync(
                    value,
                    _coordinator.Configuration.Rules.StartMinimizedToTray,
                    _coordinator.Configuration.Rules.StartupStrategy);
            }
        }
    }

    // Propriétés d'affichage liées à la vue.
    public string TestButtonLabel => IsTestingConnection ? "Connexion en cours..." : "Tester l'agent HTTP";
    public string CopyButtonLabel => CopiedToClipboard ? "Copié !" : "Copier le code";
    public string StartupSwitchLabel => LaunchAtStartup ? "Activé au démarrage (0 admin)" : "Désactivé";

    public string ConnectionStatusLabel => _coordinator.EnvironmentInfo.Mode switch
    {
        ConnectionMode.NativeWindowsCom => "Application Bureau .NET connectée en COM/MAPI natif",
        ConnectionMode.LocalAgentHttp => "Pont local HTTP Windows connecté à Outlook COM",
        _ => "Outlook Classic non détecté (déconnecté)"
    };

    public string EnvironmentDetailsLine =>
        $"{_coordinator.EnvironmentInfo.PlatformLabel}  ·  {_coordinator.EnvironmentInfo.OutlookVersion}  ·  {_coordinator.EnvironmentInfo.RuntimeVersion}";

    public string StandaloneDescription =>
        $"Pré-rempli avec vos {_coordinator.GetActiveRecipientEmails().Count} destinataire(s), vos {_coordinator.Configuration.PstFiles.Count} fichier(s) .pst et votre option de démarrage utilisateur sans droits admin.";

    // Code généré en direct pour l'onglet sélectionné dans l'inspecteur.
    public string CurrentCodePreview => _previewTab switch
    {
        "agent" => _exportService.GenerateLocalAgentPowerShellScript(OutlookConstants.DefaultLocalAgentPort),
        "startup" => _exportService.GenerateNonAdminStartupInstallBat(_coordinator.Configuration.Rules.StartMinimizedToTray, "RelaisOutlook.exe"),
        "launcher" => _exportService.GenerateWindowsBatchLauncher(OutlookConstants.DefaultLocalAgentPort),
        _ => _exportService.GenerateStandalonePowerShellScript(
            _coordinator.Configuration.Recipients,
            _coordinator.Configuration.Rules,
            _coordinator.Configuration.PstFiles)
    };

    /// <summary>
    /// Rafraîchit toutes les données calculées et le code généré.
    /// </summary>
    public void Refresh()
    {
        _isSyncingStartup = true;
        try
        {
            SetProperty(ref _launchAtStartup, _coordinator.Configuration.Rules.LaunchAtStartup, nameof(LaunchAtStartup));
        }
        finally
        {
            _isSyncingStartup = false;
        }

        OnPropertyChanged(nameof(ConnectionStatusLabel));
        OnPropertyChanged(nameof(EnvironmentDetailsLine));
        OnPropertyChanged(nameof(StartupSwitchLabel));
        OnPropertyChanged(nameof(StandaloneDescription));
        OnPropertyChanged(nameof(CurrentCodePreview));
    }

    /// <summary>
    /// Teste la connexion COM native ou vers une URL d'agent HTTP local.
    /// </summary>
    private async Task ExecuteTestConnectionAsync(string? agentUrl)
    {
        IsTestingConnection = true;
        ConnectionFeedback = null;
        try
        {
            SystemEnvironmentInfo detected = await _coordinator.TestConnectionAsync(agentUrl);
            if (detected.Mode is ConnectionMode.NativeWindowsCom or ConnectionMode.LocalAgentHttp)
            {
                ConnectionFeedback = $"Connexion établie avec {detected.OutlookVersion} ({detected.PlatformLabel}).";
                _raiseNotice("Connecté à votre Outlook local Windows.");
            }
            else
            {
                ConnectionFeedback = agentUrl is null
                    ? "Outlook Classic (COM/MAPI) n'a pas été détecté sur ce poste. Vérifiez qu'Outlook Classic (Bureau) est installé et configuré."
                    : $"Aucun pont local détecté sur {agentUrl}. Vérifiez que le pont est démarré ou utilisez la connexion COM native directe.";
            }
            Refresh();
        }
        finally
        {
            IsTestingConnection = false;
        }
    }

    /// <summary>
    /// Copie le code actuellement inspecté dans le presse-papiers Windows.
    /// </summary>
    private void ExecuteCopyCode()
    {
        try
        {
            Clipboard.SetText(CurrentCodePreview);
            CopiedToClipboard = true;
            _raiseNotice("Code copié dans le presse-papiers.");
            _ = ResetCopiedBadgeLaterAsync();
        }
        catch
        {
            _raiseNotice("Impossible d'accéder au presse-papiers Windows.");
        }
    }

    /// <summary>
    /// Réinitialise le libellé "Copié !" après 1,8 seconde.
    /// </summary>
    private async Task ResetCopiedBadgeLaterAsync()
    {
        await Task.Delay(1800);
        CopiedToClipboard = false;
    }

    /// <summary>
    /// Enregistre le script PowerShell autonome pré-rempli via SaveFileDialog.
    /// </summary>
    private void ExecuteExportStandalonePs1()
    {
        SaveFileDialog dialog = new()
        {
            FileName = "Relais-Outlook-Autonome.ps1",
            Filter = "Script PowerShell (*.ps1)|*.ps1"
        };

        if (dialog.ShowDialog() == true)
        {
            string script = _exportService.GenerateStandalonePowerShellScript(
                _coordinator.Configuration.Recipients,
                _coordinator.Configuration.Rules,
                _coordinator.Configuration.PstFiles);
            File.WriteAllText(dialog.FileName, script);
            _raiseNotice($"Script exporté : {dialog.FileName}");
        }
    }

    /// <summary>
    /// Enregistre le pack Agent Windows 10/11 compressé au format .zip natif.
    /// </summary>
    private void ExecuteExportAgentZip()
    {
        SaveFileDialog dialog = new()
        {
            FileName = "Relais-Outlook-Pack-Windows-10-11.zip",
            Filter = "Archive ZIP (*.zip)|*.zip"
        };

        if (dialog.ShowDialog() == true)
        {
            IReadOnlyList<ExportBundleEntry> entries = _exportService.BuildWindowsAgentBundle(
                _coordinator.Configuration.Recipients,
                _coordinator.Configuration.Rules,
                _coordinator.Configuration.PstFiles,
                OutlookConstants.DefaultLocalAgentPort);
            byte[] zipBytes = _exportService.CreateZipArchiveBytes(entries);
            File.WriteAllBytes(dialog.FileName, zipBytes);
            _raiseNotice($"Pack Windows exporté : {dialog.FileName}");
        }
    }

    /// <summary>
    /// Enregistre le pack de déploiement portable sans droits administrateur au format .zip natif.
    /// </summary>
    private void ExecuteExportPortableZip()
    {
        SaveFileDialog dialog = new()
        {
            FileName = "Relais-Outlook-Portable-Sans-Admin.zip",
            Filter = "Archive ZIP (*.zip)|*.zip"
        };

        if (dialog.ShowDialog() == true)
        {
            IReadOnlyList<ExportBundleEntry> entries = _exportService.BuildPortableDeploymentBundle(
                _coordinator.Configuration.Recipients,
                _coordinator.Configuration.Rules,
                _coordinator.Configuration.PstFiles);
            byte[] zipBytes = _exportService.CreateZipArchiveBytes(entries);
            File.WriteAllBytes(dialog.FileName, zipBytes);
            _raiseNotice($"Pack portable sans droits admin exporté : {dialog.FileName}");
        }
    }
}
