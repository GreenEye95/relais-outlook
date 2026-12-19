// Importation de la culture pour les conversions XAML.
using System.Globalization;
// Importation des types WPF pour les convertisseurs de valeurs et la visibilité.
using System.Windows;
using System.Windows.Data;
// Importation des énumérations du domaine pour le formatage lisible en français.
using RelaisOutlook.Domain.Enums;

// Déclaration de l'espace de noms dédié aux convertisseurs WPF.
namespace RelaisOutlook.Desktop.Presentation.Converters;

/// <summary>
/// Convertit un booléen en <see cref="Visibility"/> (true -> Visible, false -> Collapsed).
/// </summary>
public sealed class BoolToVisibilityConverter : IValueConverter
{
    // Inverse la logique lorsque cette propriété vaut true.
    public bool Invert { get; set; }

    /// <summary>
    /// Effectue la conversion bool -> Visibility.
    /// </summary>
    public object Convert(object? value, Type targetType, object? parameter, CultureInfo culture)
    {
        // Extrait le booléen source (false par défaut si nul).
        bool flag = value is bool b && b;
        // Applique l'inversion éventuelle.
        if (Invert)
        {
            flag = !flag;
        }
        // Retourne Visible ou Collapsed.
        return flag ? Visibility.Visible : Visibility.Collapsed;
    }

    /// <summary>
    /// Conversion inverse non requise pour la visibilité unidirectionnelle.
    /// </summary>
    public object ConvertBack(object? value, Type targetType, object? parameter, CultureInfo culture) => Binding.DoNothing;
}

/// <summary>
/// Affiche un contrôle uniquement lorsqu'une chaîne de caractères n'est ni nulle ni blanche.
/// </summary>
public sealed class StringNotEmptyToVisibilityConverter : IValueConverter
{
    /// <summary>
    /// Retourne Visible si la chaîne contient du texte, sinon Collapsed.
    /// </summary>
    public object Convert(object? value, Type targetType, object? parameter, CultureInfo culture)
    {
        // Vérifie la présence de caractères visibles.
        return value is string text && !string.IsNullOrWhiteSpace(text)
            ? Visibility.Visible
            : Visibility.Collapsed;
    }

    /// <summary>
    /// Conversion inverse non utilisée.
    /// </summary>
    public object ConvertBack(object? value, Type targetType, object? parameter, CultureInfo culture) => Binding.DoNothing;
}

/// <summary>
/// Affiche un contrôle uniquement lorsqu'un objet lié n'est pas nul.
/// </summary>
public sealed class NotNullToVisibilityConverter : IValueConverter
{
    /// <summary>
    /// Retourne Visible si la valeur est non nulle, sinon Collapsed.
    /// </summary>
    public object Convert(object? value, Type targetType, object? parameter, CultureInfo culture)
    {
        return value is not null ? Visibility.Visible : Visibility.Collapsed;
    }

    /// <summary>
    /// Conversion inverse non utilisée.
    /// </summary>
    public object ConvertBack(object? value, Type targetType, object? parameter, CultureInfo culture) => Binding.DoNothing;
}

/// <summary>
/// Retourne Visible lorsque la valeur liée est égale au paramètre XAML (pratique pour les onglets et sections).
/// </summary>
public sealed class EqualsToVisibilityConverter : IValueConverter
{
    /// <summary>
    /// Compare la représentation textuelle de la valeur et du paramètre.
    /// </summary>
    public object Convert(object? value, Type targetType, object? parameter, CultureInfo culture)
    {
        // Compare de manière insensible à la casse.
        bool isMatch = string.Equals(value?.ToString(), parameter?.ToString(), StringComparison.OrdinalIgnoreCase);
        return isMatch ? Visibility.Visible : Visibility.Collapsed;
    }

    /// <summary>
    /// Conversion inverse non utilisée.
    /// </summary>
    public object ConvertBack(object? value, Type targetType, object? parameter, CultureInfo culture) => Binding.DoNothing;
}

/// <summary>
/// Convertit un booléen en booléen inverse (utile pour IsEnabled).
/// </summary>
public sealed class InverseBoolConverter : IValueConverter
{
    /// <summary>
    /// Retourne l'inverse logique du booléen fourni.
    /// </summary>
    public object Convert(object? value, Type targetType, object? parameter, CultureInfo culture)
    {
        return value is bool b ? !b : true;
    }

    /// <summary>
    /// Convertit inversement le booléen.
    /// </summary>
    public object ConvertBack(object? value, Type targetType, object? parameter, CultureInfo culture)
    {
        return value is bool b ? !b : false;
    }
}

/// <summary>
/// Traduit une valeur <see cref="EmailTransferStatus"/> en libellé français clair.
/// </summary>
public sealed class TransferStatusToFrenchConverter : IValueConverter
{
    /// <summary>
    /// Convertit le statut énuméré en texte français.
    /// </summary>
    public object Convert(object? value, Type targetType, object? parameter, CultureInfo culture)
    {
        return value switch
        {
            EmailTransferStatus.Forwarded => "Transféré",
            EmailTransferStatus.Error => "Erreur",
            EmailTransferStatus.Skipped => "Ignoré",
            _ => "En attente"
        };
    }

    /// <summary>
    /// Conversion inverse non utilisée.
    /// </summary>
    public object ConvertBack(object? value, Type targetType, object? parameter, CultureInfo culture) => Binding.DoNothing;
}

/// <summary>
/// Traduit une valeur <see cref="EmailTransferOrigin"/> en libellé français clair.
/// </summary>
public sealed class TransferOriginToFrenchConverter : IValueConverter
{
    /// <summary>
    /// Convertit l'origine de transfert en texte français.
    /// </summary>
    public object Convert(object? value, Type targetType, object? parameter, CultureInfo culture)
    {
        return value switch
        {
            EmailTransferOrigin.NewMail => "Réception auto (NewMailEx)",
            EmailTransferOrigin.Manual => "Transfert manuel",
            EmailTransferOrigin.Archive => "Archive en ligne",
            EmailTransferOrigin.Pst => "Archive .pst",
            _ => "Réception auto (NewMailEx)"
        };
    }

    /// <summary>
    /// Conversion inverse non utilisée.
    /// </summary>
    public object ConvertBack(object? value, Type targetType, object? parameter, CultureInfo culture) => Binding.DoNothing;
}
