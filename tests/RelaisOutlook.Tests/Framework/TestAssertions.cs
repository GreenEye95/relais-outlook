// Déclaration de l'espace de noms de notre mini-moteur d'assertions (0 NuGet).
namespace RelaisOutlook.Tests.Framework;

/// <summary>
/// Exception levée lorsqu'une assertion de test unitaire échoue.
/// </summary>
internal sealed class TestAssertionException : Exception
{
    /// <summary>
    /// Initialise l'exception d'assertion avec le message explicatif.
    /// </summary>
    public TestAssertionException(string message) : base(message) { }
}

/// <summary>
/// Fournit les assertions Clean Code sans aucune bibliothèque de test externe (xUnit/NUnit/MSTest interdits sur machine cible).
/// </summary>
internal static class Assert
{
    /// <summary>
    /// Vérifie qu'une condition booléenne est vraie.
    /// </summary>
    public static void True(bool condition, string message)
    {
        if (!condition)
        {
            throw new TestAssertionException($"Échec Assert.True : {message}");
        }
    }

    /// <summary>
    /// Vérifie qu'une condition booléenne est fausse.
    /// </summary>
    public static void False(bool condition, string message)
    {
        if (condition)
        {
            throw new TestAssertionException($"Échec Assert.False : {message}");
        }
    }

    /// <summary>
    /// Vérifie que deux valeurs sont égales.
    /// </summary>
    public static void Equal<T>(T expected, T actual, string context)
    {
        if (!EqualityComparer<T>.Default.Equals(expected, actual))
        {
            throw new TestAssertionException($"Échec Assert.Equal ({context}) : attendu '{expected}', obtenu '{actual}'.");
        }
    }

    /// <summary>
    /// Vérifie qu'une chaîne contient une sous-chaîne attendue.
    /// </summary>
    public static void Contains(string expectedSubstring, string actualText, string context)
    {
        if (string.IsNullOrEmpty(actualText) || !actualText.Contains(expectedSubstring, StringComparison.Ordinal))
        {
            throw new TestAssertionException($"Échec Assert.Contains ({context}) : '{expectedSubstring}' introuvable.");
        }
    }
}
