// Importation du contrôle utilisateur WPF.
using System.Windows.Controls;

// Déclaration de l'espace de noms des vues WPF.
namespace RelaisOutlook.Desktop.Presentation.Views;

/// <summary>
/// Code-behind minimal de la vue "Transferts récents" (toute la logique réside dans RecentTransfersViewModel).
/// </summary>
public partial class RecentTransfersView : UserControl
{
    /// <summary>
    /// Initialise les composants XAML de la vue.
    /// </summary>
    public RecentTransfersView()
    {
        InitializeComponent();
    }
}
