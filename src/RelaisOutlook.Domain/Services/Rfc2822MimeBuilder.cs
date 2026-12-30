// Importation de l'encodage UTF-8 et de StringBuilder (0 NuGet).
using System.Globalization;
using System.Text;
// Importation des entités du domaine.
using RelaisOutlook.Domain.Entities;

// Déclaration de l'espace de noms dédié aux services purs du domaine.
namespace RelaisOutlook.Domain.Services;

/// <summary>
/// Construit un message MIME RFC 2822 complet (texte + HTML + images intégrées CID + pièces jointes)
/// encodé en Base64Url pour l'envoi direct via Gmail REST API sans aucune bibliothèque tierce.
/// </summary>
public static class Rfc2822MimeBuilder
{
    /// <summary>
    /// Construit le message RFC 2822 brut complet en UTF-8.
    /// </summary>
    public static string BuildRawMimeMessage(
        ExtractedEmailContent email,
        string fromEmail,
        string? fromDisplayName,
        IReadOnlyList<string> recipients,
        bool includeAttachments = true,
        string? subjectOverride = null,
        EmailDeliveryAnnotation? annotation = null)
    {
        ArgumentNullException.ThrowIfNull(email);

        string mixedBoundary = $"relais_mix_{Guid.NewGuid():N}";
        string relatedBoundary = $"relais_rel_{Guid.NewGuid():N}";
        string altBoundary = $"relais_alt_{Guid.NewGuid():N}";

        List<ExtractedAttachment> inlineAttachments = includeAttachments
            ? email.Attachments.Where(static a => a.IsInline && !string.IsNullOrWhiteSpace(a.ContentId) && a.ContentBytes.Length > 0).ToList()
            : new List<ExtractedAttachment>();

        List<ExtractedAttachment> fileAttachments = includeAttachments
            ? email.Attachments.Where(static a => !(a.IsInline && !string.IsNullOrWhiteSpace(a.ContentId)) && a.ContentBytes.Length > 0).ToList()
            : new List<ExtractedAttachment>();

        string subject = string.IsNullOrWhiteSpace(subjectOverride)
            ? ExtractedEmailComposer.BuildForwardedSubject(email.Subject)
            : subjectOverride.Trim();
        string plainBody = ExtractedEmailComposer.BuildForwardedPlainTextBody(email, annotation);
        string htmlBody = ExtractedEmailComposer.BuildForwardedHtmlBody(email, annotation);

        StringBuilder sb = new();
        sb.Append("From: ").AppendLine(FormatAddressHeader(fromDisplayName, fromEmail));
        sb.Append("To: ").AppendLine(string.Join(", ", recipients.Select(static r => r.Trim())));
        if (!string.IsNullOrWhiteSpace(email.SenderEmail) && EmailAddressValidator.IsValidEmail(email.SenderEmail))
        {
            sb.Append("Reply-To: ").AppendLine(FormatAddressHeader(email.SenderName, email.SenderEmail));
        }
        sb.Append("Date: ").AppendLine(DateTimeOffset.UtcNow.ToString("ddd, dd MMM yyyy HH:mm:ss +0000", CultureInfo.InvariantCulture));
        sb.Append("Subject: ").AppendLine(EncodeRfc2047Utf8(subject));
        sb.AppendLine("MIME-Version: 1.0");
        sb.AppendLine($"Content-Type: multipart/mixed; boundary=\"{mixedBoundary}\"");
        sb.AppendLine();

        // Partie 1 : corps (related -> alternative plain + html + inline CID images).
        sb.AppendLine($"--{mixedBoundary}");
        sb.AppendLine($"Content-Type: multipart/related; boundary=\"{relatedBoundary}\"");
        sb.AppendLine();

        sb.AppendLine($"--{relatedBoundary}");
        sb.AppendLine($"Content-Type: multipart/alternative; boundary=\"{altBoundary}\"");
        sb.AppendLine();

        // Sous-partie texte brut.
        sb.AppendLine($"--{altBoundary}");
        sb.AppendLine("Content-Type: text/plain; charset=\"utf-8\"");
        sb.AppendLine("Content-Transfer-Encoding: base64");
        sb.AppendLine();
        AppendWrappedBase64(sb, Encoding.UTF8.GetBytes(plainBody));

        // Sous-partie HTML.
        sb.AppendLine($"--{altBoundary}");
        sb.AppendLine("Content-Type: text/html; charset=\"utf-8\"");
        sb.AppendLine("Content-Transfer-Encoding: base64");
        sb.AppendLine();
        AppendWrappedBase64(sb, Encoding.UTF8.GetBytes(htmlBody));

        sb.AppendLine($"--{altBoundary}--");

        // Images intégrées (CID).
        foreach (ExtractedAttachment inlineAtt in inlineAttachments)
        {
            string mime = string.IsNullOrWhiteSpace(inlineAtt.ContentType)
                ? ExtractedEmailComposer.GuessMimeType(inlineAtt.FileName)
                : inlineAtt.ContentType;
            string cleanCid = inlineAtt.ContentId!.Trim().Trim('<', '>');
            string encodedName = EncodeRfc2047Utf8(inlineAtt.FileName);

            sb.AppendLine($"--{relatedBoundary}");
            sb.AppendLine($"Content-Type: {mime}; name=\"{encodedName}\"");
            sb.AppendLine("Content-Transfer-Encoding: base64");
            sb.AppendLine($"Content-ID: <{cleanCid}>");
            sb.AppendLine($"Content-Disposition: inline; filename=\"{encodedName}\"");
            sb.AppendLine();
            AppendWrappedBase64(sb, inlineAtt.ContentBytes);
        }

        sb.AppendLine($"--{relatedBoundary}--");

        // Pièces jointes fichiers classiques.
        foreach (ExtractedAttachment fileAtt in fileAttachments)
        {
            string mime = string.IsNullOrWhiteSpace(fileAtt.ContentType)
                ? ExtractedEmailComposer.GuessMimeType(fileAtt.FileName)
                : fileAtt.ContentType;
            string encodedName = EncodeRfc2047Utf8(fileAtt.FileName);

            sb.AppendLine($"--{mixedBoundary}");
            sb.AppendLine($"Content-Type: {mime}; name=\"{encodedName}\"");
            sb.AppendLine("Content-Transfer-Encoding: base64");
            sb.AppendLine($"Content-Disposition: attachment; filename=\"{encodedName}\"");
            sb.AppendLine();
            AppendWrappedBase64(sb, fileAtt.ContentBytes);
        }

        sb.AppendLine($"--{mixedBoundary}--");
        return sb.ToString();
    }

    /// <summary>
    /// Construit et encode le message RFC 2822 au format Base64Url requis par l'API REST Gmail.
    /// </summary>
    public static string BuildBase64UrlMime(
        ExtractedEmailContent email,
        string fromEmail,
        string? fromDisplayName,
        IReadOnlyList<string> recipients,
        bool includeAttachments = true,
        string? subjectOverride = null,
        EmailDeliveryAnnotation? annotation = null)
    {
        string rawMime = BuildRawMimeMessage(email, fromEmail, fromDisplayName, recipients, includeAttachments, subjectOverride, annotation);
        return ToBase64Url(Encoding.UTF8.GetBytes(rawMime));
    }

    /// <summary>
    /// Encode un tableau d'octets en Base64Url sans remplissage '=' (RFC 4648 §5).
    /// </summary>
    public static string ToBase64Url(byte[] bytes)
    {
        return Convert.ToBase64String(bytes)
            .Replace('+', '-')
            .Replace('/', '_')
            .TrimEnd('=');
    }

    private static string FormatAddressHeader(string? displayName, string email)
    {
        string cleanEmail = email.Trim().Replace("\r", string.Empty).Replace("\n", string.Empty);
        if (string.IsNullOrWhiteSpace(displayName))
        {
            return cleanEmail;
        }

        string cleanName = displayName.Trim().Replace("\r", string.Empty).Replace("\n", string.Empty);
        return $"{EncodeRfc2047Utf8(cleanName)} <{cleanEmail}>";
    }

    private static string EncodeRfc2047Utf8(string value)
    {
        string sanitized = value.Replace("\r", string.Empty).Replace("\n", string.Empty);
        bool isPureAscii = sanitized.All(static c => c is >= (char)32 and <= (char)126 && c != '"' && c != '\\');
        if (isPureAscii)
        {
            return sanitized;
        }

        return $"=?UTF-8?B?{Convert.ToBase64String(Encoding.UTF8.GetBytes(sanitized))}?=";
    }

    private static void AppendWrappedBase64(StringBuilder sb, byte[] bytes)
    {
        string b64 = Convert.ToBase64String(bytes);
        const int lineLen = 76;
        for (int i = 0; i < b64.Length; i += lineLen)
        {
            int len = Math.Min(lineLen, b64.Length - i);
            sb.Append(b64, i, len).Append("\r\n");
        }
    }
}

