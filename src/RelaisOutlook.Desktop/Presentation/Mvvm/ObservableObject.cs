// Importation de l'interface standard de notification de changement de propriété.
using System.ComponentModel;
// Importation de l'attribut CallerMemberName pour éviter les chaînes magiques de noms de propriétés.
using System.Runtime.CompilerServices;

// Déclaration de l'espace de noms dédié aux primitives MVVM sans dépendance externe.
namespace RelaisOutlook.Desktop.Presentation.Mvvm;

/// <summary>
/// Classe de base Clean Code implémentant <see cref="INotifyPropertyChanged"/> sans aucun framework externe.
/// </summary>
public abstract class ObservableObject : INotifyPropertyChanged
{
    /// <summary>
    /// Événement émis chaque fois qu'une propriété liée en XAML change de valeur.
    /// </summary>
    public event PropertyChangedEventHandler? PropertyChanged;

    /// <summary>
    /// Met à jour un champ privé et notifie automatiquement l'interface uniquement si la valeur change réellement.
    /// </summary>
    protected bool SetProperty<T>(ref T field, T value, [CallerMemberName] string? propertyName = null)
    {
        // Évite toute notification superflue si l'ancienne et la nouvelle valeur sont identiques.
        if (EqualityComparer<T>.Default.Equals(field, value))
        {
            // Indique qu'aucun changement n'a eu lieu.
            return false;
        }

        // Affecte la nouvelle valeur au champ privé.
        field = value;
        // Notifie le moteur de binding WPF.
        OnPropertyChanged(propertyName);
        // Confirme que la valeur a bien été modifiée.
        return true;
    }

    /// <summary>
    /// Déclenche manuellement la notification de changement pour une propriété calculée ou dépendante.
    /// </summary>
    protected void OnPropertyChanged([CallerMemberName] string? propertyName = null)
    {
        // Invoque les abonnés si au moins un contrôle XAML écoute cette propriété.
        PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(propertyName));
    }
}
