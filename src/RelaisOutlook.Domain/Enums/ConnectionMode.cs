// Déclaration de l'espace de noms dédié aux énumérations du domaine.
namespace RelaisOutlook.Domain.Enums;

/// <summary>
/// Indique le mode de connexion actif entre Relais Outlook et la messagerie Outlook locale.
/// </summary>
public enum ConnectionMode
{
    // Connexion directe native via COM / MAPI C# vers Microsoft Outlook Classic installé sur Windows 10/11.
    NativeWindowsCom = 0,

    // Connexion via un pont HTTP local (127.0.0.1) lorsqu'un agent externe est joignable.
    LocalAgentHttp = 1,

    // Aucune connexion Outlook COM ou agent local actuellement disponible.
    Disconnected = 2
}
