// Déclaration de l'espace de noms dédié aux contrats d'abstraction de la couche Application.
namespace RelaisOutlook.Application.Interfaces;

/// <summary>
/// Protège localement un secret (mot de passe SMTP) pour l'utilisateur Windows courant sans jamais le stocker en clair.
/// </summary>
public interface ISecretProtector
{
    /// <summary>
    /// Chiffre une chaîne en clair pour l'utilisateur courant.
    /// </summary>
    string Protect(string plainText);

    /// <summary>
    /// Déchiffre une chaîne précédemment protégée par <see cref="Protect"/>.
    /// </summary>
    string Unprotect(string protectedText);
}

