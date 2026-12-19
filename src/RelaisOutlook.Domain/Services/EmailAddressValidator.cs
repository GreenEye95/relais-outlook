// Importation des expressions régulières standard .NET pour valider les adresses email.
using System.Text.RegularExpressions;
// Importation de l'objet valeur de résultat de validation groupée.
using RelaisOutlook.Domain.ValueObjects;

// Déclaration de l'espace de noms dédié aux services purs du domaine.
namespace RelaisOutlook.Domain.Services;

/// <summary>
/// Fournit les règles pures de validation, normalisation et filtrage des adresses email et domaines.
/// </summary>
public static partial class EmailAddressValidator
{
    // Expression régulière compilée vérifiant une structure email standard (local@domaine.tld).
    [GeneratedRegex(@"^[^\s@]+@[^\s@]+\.[^\s@]{2,}$", RegexOptions.Compiled | RegexOptions.CultureInvariant)]
    private static partial Regex StandardEmailRegex();

    // Expression régulière compilée séparant une saisie multi-adresses par virgule, point-virgule ou espaces.
    [GeneratedRegex(@"[,;\s]+", RegexOptions.Compiled | RegexOptions.CultureInvariant)]
    private static partial Regex BatchSeparatorRegex();

    /// <summary>
    /// Vérifie si une adresse email unique respecte la syntaxe attendue.
    /// </summary>
    /// <param name="email">Adresse email brute à vérifier.</param>
    /// <returns>True si l'adresse est syntaxiquement valide, sinon false.</returns>
    public static bool IsValidEmail(string? email)
    {
        // Rejette immédiatement une chaîne nulle, vide ou composée uniquement d'espaces.
        if (string.IsNullOrWhiteSpace(email))
        {
            // Retourne faux pour toute entrée vide.
            return false;
        }

        // Supprime les espaces en début et fin puis teste l'expression régulière compilée.
        return StandardEmailRegex().IsMatch(email.Trim());
    }

    /// <summary>
    /// Normalise un nom de domaine saisi par l'utilisateur (ex. "@Exemple.FR " -> "exemple.fr").
    /// </summary>
    /// <param name="rawDomain">Domaine brut saisi dans le formulaire d'exclusion.</param>
    /// <returns>Le domaine normalisé en minuscules, ou null s'il est invalide.</returns>
    public static string? NormalizeDomain(string? rawDomain)
    {
        // Rejette immédiatement une saisie vide ou blanche.
        if (string.IsNullOrWhiteSpace(rawDomain))
        {
            // Retourne null pour signaler un domaine non exploitable.
            return null;
        }

        // Nettoie les espaces, passe en minuscules invariantes et retire un éventuel préfixe '@'.
        string cleaned = rawDomain.Trim().ToLowerInvariant().TrimStart('@');

        // Un domaine valide doit contenir au moins un point et aucun espace interne.
        if (cleaned.Length < 3 || !cleaned.Contains('.') || cleaned.Contains(' '))
        {
            // Retourne null lorsque le format de domaine est incorrect.
            return null;
        }

        // Retourne le domaine normalisé prêt à être enregistré.
        return cleaned;
    }

    /// <summary>
    /// Extrait la partie domaine en minuscules d'une adresse email expéditeur.
    /// </summary>
    /// <param name="emailAddress">Adresse email complète (ex. "alice@entreprise.fr").</param>
    /// <returns>Le domaine en minuscules ou une chaîne vide si introuvable.</returns>
    public static string ExtractDomain(string? emailAddress)
    {
        // Protège contre les adresses nulles ou vides.
        if (string.IsNullOrWhiteSpace(emailAddress))
        {
            // Retourne une chaîne vide sans lever d'exception.
            return string.Empty;
        }

        // Recherche la dernière occurrence du séparateur '@'.
        int atIndex = emailAddress.LastIndexOf('@');

        // Vérifie que '@' existe et qu'au moins un caractère le suit.
        if (atIndex < 0 || atIndex >= emailAddress.Length - 1)
        {
            // Retourne une chaîne vide pour une adresse non standard (ex. chemin Exchange X500).
            return string.Empty;
        }

        // Extrait la sous-chaîne située après '@' et la normalise en minuscules.
        return emailAddress[(atIndex + 1)..].Trim().ToLowerInvariant();
    }

    /// <summary>
    /// Indique si l'expéditeur appartient à l'un des domaines exclus configurés.
    /// </summary>
    /// <param name="senderEmail">Adresse email de l'expéditeur du message.</param>
    /// <param name="excludedDomains">Collection des domaines exclus.</param>
    /// <returns>True si le domaine de l'expéditeur est exclu, sinon false.</returns>
    public static bool IsSenderDomainExcluded(string? senderEmail, IEnumerable<string>? excludedDomains)
    {
        // Si aucune liste d'exclusion n'est fournie, aucun expéditeur n'est exclu.
        if (excludedDomains is null)
        {
            // Retourne faux par défaut.
            return false;
        }

        // Extrait le domaine de l'expéditeur en minuscules.
        string senderDomain = ExtractDomain(senderEmail);

        // Si aucun domaine exploitable n'a pu être extrait, on ne peut pas exclure par domaine.
        if (string.IsNullOrEmpty(senderDomain))
        {
            // Retourne faux en l'absence de domaine SMTP.
            return false;
        }

        // Parcourt chaque domaine configuré dans la liste d'exclusion.
        foreach (string rawExcluded in excludedDomains)
        {
            // Normalise le domaine exclu pour une comparaison insensible à la casse.
            string? normalizedExcluded = NormalizeDomain(rawExcluded);

            // Compare exactement le domaine de l'expéditeur avec le domaine exclu normalisé.
            if (normalizedExcluded is not null && string.Equals(senderDomain, normalizedExcluded, StringComparison.OrdinalIgnoreCase))
            {
                // Retourne vrai dès qu'une correspondance est trouvée.
                return true;
            }
        }

        // Aucun domaine exclu ne correspond à cet expéditeur.
        return false;
    }

    /// <summary>
    /// Analyse une saisie contenant une ou plusieurs adresses séparées par virgule, point-virgule ou espace.
    /// </summary>
    /// <param name="rawInput">Chaîne brute saisie par l'utilisateur.</param>
    /// <param name="existingEmails">Adresses déjà présentes dans la configuration pour détecter les doublons.</param>
    /// <returns>Un objet <see cref="EmailBatchValidationResult"/> détaillant adresses valides, invalides et doublons.</returns>
    public static EmailBatchValidationResult ParseAndValidateBatch(string? rawInput, IEnumerable<string> existingEmails)
    {
        // Vérifie la présence d'au moins un caractère non blanc dans la saisie.
        if (string.IsNullOrWhiteSpace(rawInput))
        {
            // Retourne un résultat en échec avec le message explicatif attendu.
            return new EmailBatchValidationResult
            {
                // Renseigne le message d'erreur pour l'utilisateur.
                ErrorMessage = "Veuillez saisir au moins une adresse email de destination."
            };
        }

        // Découpe la saisie sur tous les séparateurs pris en charge et ignore les segments vides.
        string[] tokens = BatchSeparatorRegex()
            .Split(rawInput.Trim())
            .Where(static token => !string.IsNullOrWhiteSpace(token))
            .ToArray();

        // Si aucun jeton exploitable n'est extrait après découpage, retourne une erreur.
        if (tokens.Length == 0)
        {
            // Retourne le même message d'erreur clair.
            return new EmailBatchValidationResult
            {
                // Message affiché dans le formulaire des destinataires.
                ErrorMessage = "Veuillez saisir au moins une adresse email de destination."
            };
        }

        // Construit un ensemble insensible à la casse des adresses déjà configurées.
        HashSet<string> knownEmails = new(
            existingEmails.Select(static email => email.Trim().ToLowerInvariant()),
            StringComparer.OrdinalIgnoreCase);

        // Prépare la liste des nouvelles adresses valides.
        List<string> validEmails = new();
        // Prépare la liste des jetons syntaxiquement invalides.
        List<string> invalidTokens = new();
        // Prépare la liste des doublons détectés.
        List<string> duplicateTokens = new();

        // Évalue chaque jeton extrait de la saisie utilisateur.
        foreach (string token in tokens)
        {
            // Normalise le jeton en minuscules invariantes.
            string normalized = token.Trim().ToLowerInvariant();

            // Vérifie d'abord la validité syntaxique de l'adresse.
            if (!IsValidEmail(normalized))
            {
                // Enregistre le jeton invalide tel que saisi pour guider la correction.
                invalidTokens.Add(token);
            }
            // Vérifie ensuite si l'adresse existe déjà ou apparaît deux fois dans la saisie.
            else if (!knownEmails.Add(normalized))
            {
                // Enregistre le doublon détecté.
                duplicateTokens.Add(token);
            }
            else
            {
                // Ajoute l'adresse valide et unique à la liste de sortie.
                validEmails.Add(normalized);
            }
        }

        // Construit un message d'erreur synthétique si des invalides ou uniquement des doublons sont présents.
        string? errorMessage = null;

        // Priorise le signalement des adresses syntaxiquement invalides.
        if (invalidTokens.Count > 0)
        {
            // Formate la liste des adresses invalides pour le retour utilisateur.
            errorMessage = $"Adresse(s) invalide(s) : {string.Join(", ", invalidTokens)}";
        }
        // Si aucune adresse nouvelle n'est retenue à cause de doublons, informe l'utilisateur.
        else if (validEmails.Count == 0 && duplicateTokens.Count > 0)
        {
            // Formate la liste des adresses déjà configurées.
            errorMessage = $"Déjà configurée(s) : {string.Join(", ", duplicateTokens)}";
        }

        // Retourne l'objet valeur complet contenant tous les détails de l'analyse.
        return new EmailBatchValidationResult
        {
            // Expose les adresses valides à créer.
            ValidEmails = validEmails,
            // Expose les jetons rejetés.
            InvalidTokens = invalidTokens,
            // Expose les doublons détectés.
            DuplicateTokens = duplicateTokens,
            // Expose le message d'erreur éventuel.
            ErrorMessage = errorMessage
        };
    }
}
