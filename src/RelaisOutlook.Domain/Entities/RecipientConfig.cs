// Déclaration de l'espace de noms dédié aux entités du domaine.
namespace RelaisOutlook.Domain.Entities;

/// <summary>
/// Représente une adresse email destinataire configurée pour recevoir les transferts Outlook.
/// </summary>
public sealed class RecipientConfig
{
    // Identifiant unique interne de ce destinataire dans la configuration locale.
    public string Id { get; set; } = string.Empty;

    // Adresse email normalisée en minuscules vers laquelle les messages sont transférés.
    public string Email { get; set; } = string.Empty;

    // Libellé descriptif lisible par l'utilisateur (ex. "Boîte de secours principale").
    public string Label { get; set; } = string.Empty;

    // Indique si cette adresse est actuellement active pour les prochains transferts.
    public bool Enabled { get; set; } = true;

    // Date et heure UTC ISO-8601 d'ajout du destinataire dans l'application.
    public DateTimeOffset AddedAt { get; set; } = DateTimeOffset.UtcNow;

    // Nombre cumulé d'emails transférés vers cette adresse depuis sa création.
    public int ForwardedCount { get; set; }

    /// <summary>
    /// Crée une copie indépendante de l'entité afin d'éviter les mutations partagées involontaires.
    /// </summary>
    /// <returns>Une nouvelle instance <see cref="RecipientConfig"/> contenant les mêmes valeurs.</returns>
    public RecipientConfig Clone()
    {
        // Instancie et retourne une copie complète champ par champ.
        return new RecipientConfig
        {
            // Copie l'identifiant unique.
            Id = Id,
            // Copie l'adresse email.
            Email = Email,
            // Copie le libellé utilisateur.
            Label = Label,
            // Copie l'état d'activation.
            Enabled = Enabled,
            // Copie la date d'ajout.
            AddedAt = AddedAt,
            // Copie le compteur de messages transférés.
            ForwardedCount = ForwardedCount
        };
    }
}
