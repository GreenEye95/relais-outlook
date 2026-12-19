// Déclaration de l'espace de noms dédié aux énumérations du domaine.
namespace RelaisOutlook.Domain.Enums;

/// <summary>
/// Définit les cinq sections principales accessibles depuis la barre latérale de navigation.
/// </summary>
public enum NavigationSection
{
    // Vue listant les emails récemment transférés avec recherche, filtres et renvoi manuel.
    Transfers = 0,

    // Vue de gestion des destinataires, du démarrage Windows sans admin et des règles MAPI.
    Recipients = 1,

    // Vue explorateur maître-détail des magasins et dossiers Outlook locaux.
    Mailboxes = 2,

    // Vue de gestion des archives en ligne, du montage/démontage .pst et des transferts par lots.
    Archives = 3,

    // Vue de diagnostic, liaison locale, démarrage Windows et export des packs/scripts.
    Desktop = 4,

    // Vue de documentation intégrée (installation, configuration, utilisation discrète et désinstallation).
    Documentation = 5
}
