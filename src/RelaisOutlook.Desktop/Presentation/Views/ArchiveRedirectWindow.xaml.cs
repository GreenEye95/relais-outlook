// Importation des types WPF.
using System.Windows;
// Importation du ViewModel de la boîte de dialogue.
using RelaisOutlook.Desktop.Presentation.ViewModels;

// Déclaration de l'espace de noms des vues WPF.
namespace RelaisOutlook.Desktop.Presentation.Views;

/// <summary>
/// Code-behind minimal de la fenêtre modale de confirmation de redirection des archives.
/// </summary>
public partial class ArchiveRedirectWindow : Window
{
    /// <summary>
    /// Initialise la fenêtre modale avec son ViewModel dédié.
    /// </summary>
    public ArchiveRedirectWindow(ArchiveRedirectDialogViewModel viewModel)
    {
        // Charge le XAML compilé.
        InitializeComponent();
        // Associe le contexte de données.
        DataContext = viewModel ?? throw new ArgumentNullException(nameof(viewModel));
    }

    /// <summary>
    /// Ferme la modale sans lancer le transfert.
    /// </summary>
    private void OnCancelClick(object sender, RoutedEventArgs e)
    {
        DialogResult = false;
    }

    /// <summary>
    /// Valide la modale et déclenche le lot de transfert.
    /// </summary>
    private void OnConfirmClick(object sender, RoutedEventArgs e)
    {
        DialogResult = true;
    }
}
