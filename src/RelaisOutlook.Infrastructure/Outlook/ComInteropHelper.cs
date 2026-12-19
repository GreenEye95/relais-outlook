// Importation de la réflexion .NET pour les appels COM à liaison tardive (zéro PIA / zéro NuGet).
using System.Reflection;
// Importation de Marshal pour la libération déterministe des objets COM.
using System.Runtime.InteropServices;
// Importation des attributs de plateforme cible.
using System.Runtime.Versioning;

// Déclaration de l'espace de noms dédié à l'accès Outlook COM natif.
namespace RelaisOutlook.Infrastructure.Outlook;

/// <summary>
/// Fournit des primitives propres et sécurisées de liaison tardive COM (IDispatch) vers Microsoft Outlook
/// sans importer Microsoft.Office.Interop.Outlook ni aucune bibliothèque externe.
/// </summary>
[SupportedOSPlatform("windows")]
internal static class ComInteropHelper
{
    /// <summary>
    /// Lit la valeur d'une propriété sur un objet COM à liaison tardive.
    /// </summary>
    public static object? GetProperty(object comObject, string propertyName)
    {
        // Vérifie que la référence COM n'est pas nulle.
        ArgumentNullException.ThrowIfNull(comObject);
        // Appelle GetProperty via IDispatch (InvokeMember).
        return comObject.GetType().InvokeMember(propertyName, BindingFlags.GetProperty, null, comObject, null);
    }

    /// <summary>
    /// Lit une propriété COM et la convertit en chaîne de caractères sécurisée (jamais nulle).
    /// </summary>
    public static string GetStringProperty(object comObject, string propertyName)
    {
        try
        {
            // Lit la propriété et la convertit en texte ou chaîne vide.
            return Convert.ToString(GetProperty(comObject, propertyName)) ?? string.Empty;
        }
        catch
        {
            // Retourne une chaîne vide si la propriété n'est pas exposée par cet objet MAPI.
            return string.Empty;
        }
    }

    /// <summary>
    /// Lit une propriété COM entière en retournant une valeur de secours en cas d'indisponibilité.
    /// </summary>
    public static int GetIntProperty(object comObject, string propertyName, int fallback = 0)
    {
        try
        {
            // Lit la valeur brute via IDispatch.
            object? raw = GetProperty(comObject, propertyName);
            // Convertit en entier 32 bits si non nul.
            return raw is not null ? Convert.ToInt32(raw) : fallback;
        }
        catch
        {
            // Retourne la valeur de repli en cas d'erreur COM.
            return fallback;
        }
    }

    /// <summary>
    /// Lit une propriété COM entière longue (ex. taille en octets) avec valeur de secours.
    /// </summary>
    public static long GetLongProperty(object comObject, string propertyName, long fallback = 0)
    {
        try
        {
            // Lit la valeur brute via IDispatch.
            object? raw = GetProperty(comObject, propertyName);
            // Convertit en entier 64 bits si non nul.
            return raw is not null ? Convert.ToInt64(raw) : fallback;
        }
        catch
        {
            // Retourne la valeur de repli.
            return fallback;
        }
    }

    /// <summary>
    /// Lit une propriété COM booléenne avec valeur de secours.
    /// </summary>
    public static bool GetBoolProperty(object comObject, string propertyName, bool fallback = false)
    {
        try
        {
            // Lit la valeur brute via IDispatch.
            object? raw = GetProperty(comObject, propertyName);
            // Convertit en booléen si non nul.
            return raw is not null ? Convert.ToBoolean(raw) : fallback;
        }
        catch
        {
            // Retourne la valeur de repli.
            return fallback;
        }
    }

    /// <summary>
    /// Lit une propriété COM de type DateTime et la convertit en DateTimeOffset.
    /// </summary>
    public static DateTimeOffset GetDateTimeProperty(object comObject, string propertyName, DateTimeOffset fallback)
    {
        try
        {
            // Lit la propriété date exposée par Outlook.
            object? raw = GetProperty(comObject, propertyName);
            // Convertit le DateTime local retourné par COM en DateTimeOffset.
            return raw is DateTime dt ? new DateTimeOffset(dt) : fallback;
        }
        catch
        {
            // Retourne la date de repli en cas d'échec.
            return fallback;
        }
    }

    /// <summary>
    /// Modifie la valeur d'une propriété sur un objet COM à liaison tardive.
    /// </summary>
    public static void SetProperty(object comObject, string propertyName, object? value)
    {
        // Vérifie la validité de l'objet COM.
        ArgumentNullException.ThrowIfNull(comObject);
        // Écrit la propriété via IDispatch.
        comObject.GetType().InvokeMember(propertyName, BindingFlags.SetProperty, null, comObject, new[] { value });
    }

    /// <summary>
    /// Appelle une méthode sur un objet COM à liaison tardive avec ses paramètres éventuels.
    /// </summary>
    public static object? InvokeMethod(object comObject, string methodName, params object?[] args)
    {
        // Vérifie la validité de l'objet COM.
        ArgumentNullException.ThrowIfNull(comObject);
        // Appelle la méthode COM via IDispatch.
        return comObject.GetType().InvokeMember(methodName, BindingFlags.InvokeMethod, null, comObject, args);
    }

    /// <summary>
    /// Libère proprement le compteur de références d'un objet COM (RCW) sans lever d'exception.
    /// </summary>
    public static void SafeReleaseComObject(object? comObject)
    {
        // Ignore les références nulles ou non-COM.
        if (comObject is null || !Marshal.IsComObject(comObject))
        {
            // Rien à libérer.
            return;
        }

        try
        {
            // Décrémente le compteur de références COM.
            _ = Marshal.ReleaseComObject(comObject);
        }
        catch
        {
            // Ignore silencieusement les objets déjà libérés lors de la fermeture d'Outlook.
        }
    }
}
