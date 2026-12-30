// Importation des types WPF pour relier proprement les PasswordBox (SMTP et Client Secret OAuth) sans les exposer en clair en XAML.
using System.Windows;
using System.Windows.Controls;
using RelaisOutlook.Desktop.Presentation.ViewModels;

// Déclaration de l'espace de noms des vues WPF.
namespace RelaisOutlook.Desktop.Presentation.Views;

/// <summary>
/// Code-behind minimal de la vue "Redirections &amp; Règles" (relie uniquement les PasswordBox au ViewModel).
/// </summary>
public partial class RecipientsView : UserControl
{
    /// <summary>
    /// Initialise les composants XAML de la vue.
    /// </summary>
    public RecipientsView()
    {
        InitializeComponent();
    }

    /// <summary>
    /// Transmet la saisie du mot de passe SMTP au ViewModel (chiffré via DPAPI à l'enregistrement).
    /// </summary>
    private void OnSmtpPasswordChanged(object sender, RoutedEventArgs e)
    {
        if (DataContext is RecipientsViewModel vm && sender is PasswordBox passwordBox)
        {
            vm.SmtpPasswordInput = passwordBox.Password;
        }
    }

    /// <summary>
    /// Transmet la saisie du Client Secret OAuth Google au ViewModel (chiffré via DPAPI lors de la connexion).
    /// </summary>
    private void OnOAuthClientSecretChanged(object sender, RoutedEventArgs e)
    {
        if (DataContext is RecipientsViewModel vm && sender is PasswordBox passwordBox)
        {
            vm.OAuthClientSecretInput = passwordBox.Password;
        }
    }
}
