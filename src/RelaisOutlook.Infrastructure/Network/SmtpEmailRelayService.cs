// Importation des primitives SMTP, MIME, sockets et TLS natives .NET (zéro package NuGet).
using System.Globalization;
using System.Net;
using System.Net.Mail;
using System.Net.Mime;
using System.Net.Sockets;
using System.Security.Authentication;
using System.Text;
// Importation des interfaces et modèles applicatifs.
using RelaisOutlook.Application.Interfaces;
using RelaisOutlook.Application.Models;
// Importation des entités et services purs du domaine.
using RelaisOutlook.Domain.Entities;
using RelaisOutlook.Domain.Services;

// Déclaration de l'espace de noms dédié au relais réseau SMTP.
namespace RelaisOutlook.Infrastructure.Network;

/// <summary>
/// Reconstruit un email extrait d'Outlook (en-têtes, corps HTML/texte, images intégrées CID et pièces jointes)
/// et l'expédie via un serveur SMTP sécurisé TLS à l'aide de System.Net.Mail (.NET natif, 0 NuGet).
/// </summary>
public sealed class SmtpEmailRelayService : ISmtpRelayService
{
    private readonly ISecretProtector _secretProtector;

    /// <summary>
    /// Initialise le service de relais SMTP avec son déchiffreur de mots de passe local (DPAPI).
    /// </summary>
    public SmtpEmailRelayService(ISecretProtector secretProtector)
    {
        _secretProtector = secretProtector ?? throw new ArgumentNullException(nameof(secretProtector));
    }

    /// <summary>
    /// Envoie un email extrait d'Outlook vers tous les destinataires actifs depuis le compte SMTP configuré.
    /// </summary>
    public async Task<OperationResult> SendExtractedEmailAsync(
        ExtractedEmailContent email,
        SenderRelayConfig senderConfig,
        IReadOnlyList<string> recipients,
        bool includeAttachments = true,
        CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(email);
        ArgumentNullException.ThrowIfNull(senderConfig);

        if (!senderConfig.IsValidForSending(out string? validationError))
        {
            return OperationResult.Failure(validationError ?? "Configuration SMTP invalide.");
        }

        if (recipients.Count == 0)
        {
            return OperationResult.Failure("Aucun destinataire actif configuré.");
        }

        // Planifie la livraison selon la limite réelle du serveur SMTP (ex. 25 Mo Gmail, 20 Mo iCloud) :
        // exclut les fichiers individuellement trop lourds avec note explicative, ou fractionne en [1/N]..[N/N].
        ProviderSizeLimit sizeLimit = AttachmentDeliveryPlanner.ResolveSizeLimit(senderConfig);
        IReadOnlyList<PlannedEmailDelivery> plan = AttachmentDeliveryPlanner.PlanDelivery(email, sizeLimit, includeAttachments);

        try
        {
            using SmtpClient client = BuildSmtpClient(senderConfig);

            foreach (PlannedEmailDelivery part in plan)
            {
                // Conserve tous les flux mémoire ouverts jusqu'à la fin de l'envoi de cette partie puis les libère.
                List<MemoryStream> ownedStreams = new();
                try
                {
                    using MailMessage message = BuildMailMessage(
                        part.EmailPart,
                        senderConfig,
                        recipients,
                        includeAttachments,
                        ownedStreams,
                        part.Subject,
                        part.Annotation);

                    await client.SendMailAsync(message, cancellationToken).ConfigureAwait(false);
                }
                finally
                {
                    foreach (MemoryStream stream in ownedStreams)
                    {
                        stream.Dispose();
                    }
                }
            }

            return OperationResult.Success(
                AttachmentDeliveryPlanner.BuildDeliverySummary(plan, $"SMTP {senderConfig.SmtpFromEmail}"));
        }
        catch (SmtpException ex)
        {
            return OperationResult.Failure(FormatFriendlySmtpError(senderConfig, ex));
        }
        catch (Exception ex)
        {
            return OperationResult.Failure($"Échec de l'envoi SMTP ({senderConfig.SmtpHost}:{senderConfig.SmtpPort}) : {ExtractDetailedExceptionMessage(ex)}");
        }
    }

    /// <summary>
    /// Envoie un message de test via le serveur SMTP configuré afin de valider immédiatement hôte, port, TLS et identifiants.
    /// </summary>
    public async Task<OperationResult> TestConnectionAsync(
        SenderRelayConfig senderConfig,
        string testRecipientEmail,
        CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(senderConfig);

        if (!senderConfig.IsValidForSending(out string? validationError))
        {
            return OperationResult.Failure(validationError ?? "Configuration SMTP incomplète.");
        }

        string target = !string.IsNullOrWhiteSpace(testRecipientEmail) && EmailAddressValidator.IsValidEmail(testRecipientEmail)
            ? testRecipientEmail.Trim()
            : senderConfig.SmtpFromEmail.Trim();

        try
        {
            using MailMessage testMail = new()
            {
                From = CreateFromAddress(senderConfig),
                Subject = "Test de liaison SMTP — Relais Outlook",
                Body = $"Bonjour,\n\nCe message confirme que le compte expéditeur {senderConfig.SmtpFromEmail} est correctement configuré sur {senderConfig.SmtpHost}:{senderConfig.SmtpPort} (TLS : {(senderConfig.SmtpUseSsl ? "activé" : "désactivé")}).\n\nRelais Outlook est prêt à transférer vos emails extraits.",
                IsBodyHtml = false,
                SubjectEncoding = Encoding.UTF8,
                BodyEncoding = Encoding.UTF8
            };
            testMail.To.Add(target);

            using SmtpClient client = BuildSmtpClient(senderConfig);
            await client.SendMailAsync(testMail, cancellationToken).ConfigureAwait(false);

            return OperationResult.Success($"Connexion SMTP validée ! Un email de test a été envoyé à {target}.");
        }
        catch (SmtpException ex)
        {
            return OperationResult.Failure(FormatFriendlySmtpError(senderConfig, ex));
        }
        catch (Exception ex)
        {
            return OperationResult.Failure($"Impossible de joindre {senderConfig.SmtpHost}:{senderConfig.SmtpPort} : {ExtractDetailedExceptionMessage(ex)}");
        }
    }

    /// <summary>
    /// Assemble le MailMessage MIME complet (texte brut + vue HTML Base64 avec mise en forme 100 % préservée, images CID et pièces jointes).
    /// </summary>
    private static MailMessage BuildMailMessage(
        ExtractedEmailContent email,
        SenderRelayConfig senderConfig,
        IReadOnlyList<string> recipients,
        bool includeAttachments,
        List<MemoryStream> ownedStreams,
        string? subjectOverride = null,
        EmailDeliveryAnnotation? annotation = null)
    {
        string cleanSubject = (string.IsNullOrWhiteSpace(subjectOverride)
                ? ExtractedEmailComposer.BuildForwardedSubject(email.Subject)
                : subjectOverride)
            .Replace("\r", " ", StringComparison.Ordinal)
            .Replace("\n", " ", StringComparison.Ordinal)
            .Trim();

        MailMessage message = new()
        {
            From = CreateFromAddress(senderConfig),
            Subject = cleanSubject,
            SubjectEncoding = Encoding.UTF8,
            BodyEncoding = Encoding.UTF8,
            HeadersEncoding = Encoding.UTF8
        };

        // Ajoute l'expéditeur original en Reply-To pour permettre de répondre directement à l'auteur initial.
        if (!string.IsNullOrWhiteSpace(email.SenderEmail) && EmailAddressValidator.IsValidEmail(email.SenderEmail))
        {
            try
            {
                message.ReplyToList.Add(string.IsNullOrWhiteSpace(email.SenderName)
                    ? new MailAddress(email.SenderEmail)
                    : new MailAddress(email.SenderEmail, email.SenderName, Encoding.UTF8));
            }
            catch
            {
                // Ignore une adresse Reply-To malformée sans bloquer l'envoi.
            }
        }

        // Ajoute tous les destinataires actifs de redirection.
        foreach (string recipient in recipients)
        {
            message.To.Add(recipient.Trim());
        }

        // Vue 1 : Texte brut encodé en Base64 UTF-8 (repli universel sans altération).
        string plainBody = ExtractedEmailComposer.BuildForwardedPlainTextBody(email, annotation);
        AlternateView plainView = AlternateView.CreateAlternateViewFromString(plainBody, Encoding.UTF8, MediaTypeNames.Text.Plain);
        plainView.TransferEncoding = TransferEncoding.Base64;
        message.AlternateViews.Add(plainView);

        // Vue 2 : HTML fidèle encodé en Base64 UTF-8 (préserve intégralement couleurs, gras, italique, polices, CSS, tableaux et images CID).
        string htmlBody = ExtractedEmailComposer.BuildForwardedHtmlBody(email, annotation);
        AlternateView htmlView = AlternateView.CreateAlternateViewFromString(htmlBody, Encoding.UTF8, MediaTypeNames.Text.Html);
        htmlView.TransferEncoding = TransferEncoding.Base64;

        if (includeAttachments && email.Attachments.Count > 0)
        {
            foreach (ExtractedAttachment att in email.Attachments)
            {
                if (att.ContentBytes.Length == 0)
                {
                    continue;
                }

                string mimeType = string.IsNullOrWhiteSpace(att.ContentType)
                    ? ExtractedEmailComposer.GuessMimeType(att.FileName)
                    : att.ContentType;

                if (att.IsInline && !string.IsNullOrWhiteSpace(att.ContentId))
                {
                    MemoryStream inlineStream = new(att.ContentBytes, writable: false);
                    ownedStreams.Add(inlineStream);
                    LinkedResource resource = new(inlineStream, mimeType)
                    {
                        ContentId = SanitizeContentId(att.ContentId)
                    };
                    htmlView.LinkedResources.Add(resource);
                }
                else
                {
                    MemoryStream fileStream = new(att.ContentBytes, writable: false);
                    ownedStreams.Add(fileStream);
                    string safeName = SanitizeHeaderFileName(att.FileName);
                    Attachment attachment = new(fileStream, safeName, mimeType)
                    {
                        NameEncoding = Encoding.UTF8
                    };
                    // Évite FormatException de System.Net.Mail lorsque ContentDisposition.FileName reçoit des accents/caractères non-ASCII.
                    if (attachment.ContentDisposition is not null)
                    {
                        attachment.ContentDisposition.FileName = ToAsciiSafeFileName(safeName);
                    }
                    message.Attachments.Add(attachment);
                }
            }
        }

        message.AlternateViews.Add(htmlView);
        return message;
    }

    private SmtpClient BuildSmtpClient(SenderRelayConfig senderConfig)
    {
        string username = string.IsNullOrWhiteSpace(senderConfig.SmtpUsername)
            ? senderConfig.SmtpFromEmail.Trim()
            : senderConfig.SmtpUsername.Trim();

        string password = NormalizeAppPasswordIfNeeded(
            senderConfig.SmtpHost,
            _secretProtector.Unprotect(senderConfig.SmtpPasswordProtected));

        SmtpClient client = new(senderConfig.SmtpHost.Trim(), senderConfig.SmtpPort)
        {
            EnableSsl = senderConfig.SmtpUseSsl,
            DeliveryMethod = SmtpDeliveryMethod.Network,
            UseDefaultCredentials = false,
            // 2 minutes afin de laisser aboutir un email légitime de 15 à 18 Mo sur connexion montante modérée.
            Timeout = 120000
        };

        if (!string.IsNullOrWhiteSpace(username) && !string.IsNullOrEmpty(password))
        {
            client.Credentials = new NetworkCredential(username, password);
        }

        return client;
    }

    private static MailAddress CreateFromAddress(SenderRelayConfig senderConfig)
    {
        return string.IsNullOrWhiteSpace(senderConfig.SmtpDisplayName)
            ? new MailAddress(senderConfig.SmtpFromEmail.Trim())
            : new MailAddress(senderConfig.SmtpFromEmail.Trim(), senderConfig.SmtpDisplayName.Trim(), Encoding.UTF8);
    }

    /// <summary>
    /// Supprime tous les espaces (y compris insécables U+00A0, tabulations et caractères invisibles) copiés-collés
    /// dans les codes d'accès de 16 lettres générés par Gmail / Yahoo.
    /// </summary>
    public static string NormalizeAppPasswordIfNeeded(string host, string password)
    {
        if (string.IsNullOrEmpty(password))
        {
            return password;
        }

        string lowerHost = host.Trim().ToLowerInvariant();
        if (lowerHost.Contains("gmail.com", StringComparison.Ordinal) || lowerHost.Contains("yahoo.com", StringComparison.Ordinal))
        {
            StringBuilder sb = new(password.Length);
            foreach (char c in password)
            {
                if (!char.IsWhiteSpace(c) && c != '\u200B' && c != '\uFEFF')
                {
                    sb.Append(c);
                }
            }

            string compact = sb.ToString();
            if (compact.Length == 16 && compact.All(char.IsAsciiLetter))
            {
                return compact;
            }
        }

        return password;
    }

    private static string SanitizeHeaderFileName(string? fileName)
    {
        string raw = string.IsNullOrWhiteSpace(fileName) ? "piece-jointe.bin" : fileName;
        return raw.Replace("\r", string.Empty, StringComparison.Ordinal)
            .Replace("\n", string.Empty, StringComparison.Ordinal)
            .Replace("\"", string.Empty, StringComparison.Ordinal)
            .Trim();
    }

    private static string ToAsciiSafeFileName(string fileName)
    {
        string normalized = fileName.Normalize(NormalizationForm.FormD);
        StringBuilder sb = new(normalized.Length);
        foreach (char c in normalized)
        {
            if (CharUnicodeInfo.GetUnicodeCategory(c) == UnicodeCategory.NonSpacingMark)
            {
                continue;
            }

            if (c is >= (char)32 and <= (char)126 && c != '"' && c != '\\' && c != ';')
            {
                sb.Append(c);
            }
            else if (c > 126)
            {
                sb.Append('_');
            }
        }

        string ascii = sb.ToString().Trim();
        return string.IsNullOrWhiteSpace(ascii) ? "piece-jointe.bin" : ascii;
    }

    private static string SanitizeContentId(string contentId)
    {
        string trimmed = contentId.Trim().Trim('<', '>');
        StringBuilder sb = new(trimmed.Length);
        foreach (char c in trimmed)
        {
            if (c is >= (char)33 and <= (char)126 && c != '<' && c != '>')
            {
                sb.Append(c);
            }
        }

        return sb.Length > 0 ? sb.ToString() : $"cid-{Guid.NewGuid():N}";
    }

    private static string FormatFriendlySmtpError(SenderRelayConfig cfg, SmtpException ex)
    {
        string fullDetail = ExtractDetailedExceptionMessage(ex);
        string host = cfg.SmtpHost.Trim().ToLowerInvariant();

        // 1. Erreur certificat TLS/SSL (fréquent si l'horloge Windows est décalée ou si un antivirus/proxy intercepte le TLS).
        if (HasExceptionOfType<AuthenticationException>(ex)
            || fullDetail.Contains("certificate", StringComparison.OrdinalIgnoreCase)
            || fullDetail.Contains("SSL", StringComparison.OrdinalIgnoreCase)
            || fullDetail.Contains("TLS", StringComparison.OrdinalIgnoreCase))
        {
            return $"Erreur TLS/SSL vers {cfg.SmtpHost}:{cfg.SmtpPort} (vérifiez la date/heure de Windows ou l'analyse antivirus SMTP). Détail : {fullDetail}";
        }

        // 2. Erreur réseau / pare-feu bloquant le port 587.
        if (HasExceptionOfType<SocketException>(ex)
            || fullDetail.Contains("Unable to connect", StringComparison.OrdinalIgnoreCase)
            || fullDetail.Contains("timed out", StringComparison.OrdinalIgnoreCase))
        {
            return $"Impossible de joindre {cfg.SmtpHost}:{cfg.SmtpPort} (le port {cfg.SmtpPort} est probablement bloqué par le pare-feu/réseau ou pas de connexion Internet). Conseil : utilisez plutôt le mode « Compte connecté dans Outlook ». Détail : {fullDetail}";
        }

        // 3. Refus d'authentification Gmail (5.7.x).
        if (host.Contains("gmail.com", StringComparison.Ordinal)
            && (fullDetail.Contains("5.7.", StringComparison.Ordinal) || fullDetail.Contains("Authentication", StringComparison.OrdinalIgnoreCase)))
        {
            return $"Authentification Gmail refusée ({fullDetail}). Vérifiez que le code de 16 lettres a bien été généré sur le compte {cfg.SmtpFromEmail} (Validation en 2 étapes active), ou ajoutez ce compte Gmail dans Outlook Classic puis sélectionnez « Compte connecté dans Outlook ».";
        }

        // 4. Refus d'authentification Microsoft (5.7.x).
        if ((host.Contains("office365.com", StringComparison.Ordinal) || host.Contains("outlook.com", StringComparison.Ordinal))
            && fullDetail.Contains("5.7.", StringComparison.Ordinal))
        {
            return $"Authentification Microsoft SMTP refusée ({fullDetail}). Ajoutez ce compte dans Outlook Classic puis choisissez « Compte connecté dans Outlook » (recommandé, 2FA native et permanent).";
        }

        return $"Erreur SMTP ({cfg.SmtpHost}:{cfg.SmtpPort}) : {fullDetail}";
    }

    private static string ExtractDetailedExceptionMessage(Exception ex)
    {
        List<string> parts = new();
        Exception? current = ex;
        int depth = 0;
        while (current is not null && depth < 6)
        {
            string msg = current.Message?.Trim() ?? string.Empty;
            if (!string.IsNullOrWhiteSpace(msg)
                && !string.Equals(msg, "Failure sending mail.", StringComparison.OrdinalIgnoreCase)
                && !parts.Contains(msg, StringComparer.OrdinalIgnoreCase))
            {
                parts.Add(msg);
            }

            current = current.InnerException;
            depth++;
        }

        return parts.Count > 0 ? string.Join(" → ", parts) : ex.Message;
    }

    private static bool HasExceptionOfType<TException>(Exception ex) where TException : Exception
    {
        Exception? current = ex;
        int depth = 0;
        while (current is not null && depth < 6)
        {
            if (current is TException)
            {
                return true;
            }

            current = current.InnerException;
            depth++;
        }

        return false;
    }
}

