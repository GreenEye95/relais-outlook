// Importation des outils d'encodage HTML et de culture française intégrés à .NET (0 NuGet).
using System.Globalization;
using System.Net;
using System.Text;
using System.Text.RegularExpressions;
// Importation des entités du domaine.
using RelaisOutlook.Domain.Entities;

// Déclaration de l'espace de noms dédié aux services métier purs du domaine.
namespace RelaisOutlook.Domain.Services;

/// <summary>
/// Informations d'annotation insérées par Relais Outlook en tête du corps d'un email lorsque
/// des pièces jointes trop lourdes ont été exclues ou lorsque l'envoi a été fractionné en plusieurs parties.
/// </summary>
public sealed record EmailDeliveryAnnotation(
    int PartIndex,
    int TotalParts,
    int DisplayLimitMegabytes,
    string ProviderLabel,
    IReadOnlyList<ExtractedAttachment> IncludedAttachments,
    IReadOnlyList<ExtractedAttachment> OversizedAttachments);

/// <summary>
/// Reconstruit fidèlement l'objet, le corps HTML/texte (en préservant intégralement la mise en page,
/// couleurs, gras, italique, polices et tableaux d'origine), les types MIME et les notes de livraison.
/// </summary>
public static partial class ExtractedEmailComposer
{
    private static readonly CultureInfo FrenchCulture = CultureInfo.ReadOnly(new CultureInfo("fr-FR", useUserOverride: false));

    // Détecte une balise <body> ouvrante (avec éventuels attributs) pour insérer proprement l'en-tête sans toucher au <head>/<style>.
    [GeneratedRegex(@"<body\b[^>]*>", RegexOptions.IgnoreCase | RegexOptions.Compiled | RegexOptions.CultureInvariant)]
    private static partial Regex BodyOpenTagRegex();

    /// <summary>
    /// Formate l'objet du message transféré ("TR: ...") sans empiler de préfixes redondants.
    /// </summary>
    public static string BuildForwardedSubject(string? originalSubject)
    {
        string subject = string.IsNullOrWhiteSpace(originalSubject) ? "(Sans objet)" : originalSubject.Trim();
        if (subject.StartsWith("TR:", StringComparison.OrdinalIgnoreCase)
            || subject.StartsWith("FW:", StringComparison.OrdinalIgnoreCase)
            || subject.StartsWith("FWD:", StringComparison.OrdinalIgnoreCase))
        {
            return subject;
        }

        return $"TR: {subject}";
    }

    /// <summary>
    /// Construit le corps HTML complet du message transféré en préservant 100 % du HTML et des styles CSS d'origine
    /// (couleurs, gras, italique, tableaux, images CID) et en insérant les éventuelles notes Relais Outlook.
    /// </summary>
    public static string BuildForwardedHtmlBody(ExtractedEmailContent email, EmailDeliveryAnnotation? annotation = null)
    {
        ArgumentNullException.ThrowIfNull(email);

        string notesHtml = annotation is not null ? BuildDeliveryNotesHtml(annotation) : string.Empty;
        string headerHtml = notesHtml + BuildOriginHeaderHtml(email);

        if (email.IsHtml && !string.IsNullOrWhiteSpace(email.HtmlBody))
        {
            Match bodyMatch = BodyOpenTagRegex().Match(email.HtmlBody);
            if (bodyMatch.Success)
            {
                int insertPos = bodyMatch.Index + bodyMatch.Length;
                return email.HtmlBody.Insert(insertPos, headerHtml);
            }

            return $"<html><body>{headerHtml}{email.HtmlBody}</body></html>";
        }

        string encodedPlain = WebUtility.HtmlEncode(email.TextBody ?? string.Empty)
            .Replace("\r\n", "<br/>", StringComparison.Ordinal)
            .Replace("\n", "<br/>", StringComparison.Ordinal);

        return $"<html><body style=\"font-family:Segoe UI,Arial,sans-serif;font-size:13.5px;color:#0F172A;\">{headerHtml}<div>{encodedPlain}</div></body></html>";
    }

    /// <summary>
    /// Construit le corps en texte brut du message transféré avec les éventuelles notes Relais Outlook et les métadonnées d'origine.
    /// </summary>
    public static string BuildForwardedPlainTextBody(ExtractedEmailContent email, EmailDeliveryAnnotation? annotation = null)
    {
        ArgumentNullException.ThrowIfNull(email);

        StringBuilder sb = new();

        if (annotation is not null)
        {
            AppendDeliveryNotesPlainText(sb, annotation);
        }

        sb.AppendLine("---------- Message transféré ----------");
        sb.AppendLine($"De : {FormatSenderLine(email.SenderName, email.SenderEmail)}");
        sb.AppendLine($"Date : {email.ReceivedAt.ToLocalTime().ToString("dddd dd MMMM yyyy à HH:mm", FrenchCulture)}");
        if (!string.IsNullOrWhiteSpace(email.OriginalTo))
        {
            sb.AppendLine($"À : {email.OriginalTo}");
        }
        if (!string.IsNullOrWhiteSpace(email.OriginalCc))
        {
            sb.AppendLine($"Cc : {email.OriginalCc}");
        }
        sb.AppendLine($"Objet : {(string.IsNullOrWhiteSpace(email.Subject) ? "(Sans objet)" : email.Subject)}");
        sb.AppendLine("---------------------------------------");
        sb.AppendLine();
        sb.Append(email.TextBody ?? string.Empty);
        return sb.ToString();
    }

    /// <summary>
    /// Retourne le type de document lisible en français d'après l'extension du fichier (PDF, Word, PowerPoint, Excel, Image, Vidéo...).
    /// </summary>
    public static string DescribeFileType(string? fileName)
    {
        string ext = string.IsNullOrWhiteSpace(fileName)
            ? string.Empty
            : Path.GetExtension(fileName).ToLowerInvariant();

        return ext switch
        {
            ".pdf" => "PDF",
            ".doc" or ".docx" or ".docm" or ".odt" or ".rtf" => "Word",
            ".ppt" or ".pptx" or ".pptm" or ".odp" or ".pps" or ".ppsx" => "PowerPoint",
            ".xls" or ".xlsx" or ".xlsm" or ".ods" or ".csv" => "Excel",
            ".zip" or ".rar" or ".7z" or ".tar" or ".gz" => "Archive compressée",
            ".png" or ".jpg" or ".jpeg" or ".gif" or ".bmp" or ".webp" or ".svg" or ".tif" or ".tiff" or ".heic" => "Image",
            ".mp4" or ".mov" or ".avi" or ".mkv" or ".wmv" or ".webm" => "Vidéo",
            ".mp3" or ".wav" or ".m4a" or ".ogg" or ".flac" or ".aac" => "Audio",
            ".txt" or ".log" or ".md" => "Texte",
            ".eml" or ".msg" => "Email",
            ".html" or ".htm" => "Page Web HTML",
            ".json" or ".xml" => "Données structurées",
            ".exe" or ".msi" or ".bat" or ".ps1" => "Programme / Script",
            _ when ext.Length > 1 => $"Fichier {ext.TrimStart('.').ToUpperInvariant()}",
            _ => "Fichier"
        };
    }

    /// <summary>
    /// Formate une taille en octets en français lisible (ex. "100,0 Mo", "420,5 Ko", "850 o").
    /// </summary>
    public static string FormatFileSizeFr(long bytes)
    {
        if (bytes < 1024)
        {
            return $"{bytes} o";
        }

        if (bytes < 1024L * 1024L)
        {
            return $"{(bytes / 1024.0).ToString("0.0", FrenchCulture)} Ko";
        }

        return $"{(bytes / (1024.0 * 1024.0)).ToString("0.0", FrenchCulture)} Mo";
    }

    /// <summary>
    /// Détermine le type MIME standard d'une pièce jointe d'après son extension de fichier.
    /// </summary>
    public static string GuessMimeType(string? fileName)
    {
        string ext = string.IsNullOrWhiteSpace(fileName)
            ? string.Empty
            : Path.GetExtension(fileName).ToLowerInvariant();

        return ext switch
        {
            ".png" => "image/png",
            ".jpg" or ".jpeg" => "image/jpeg",
            ".gif" => "image/gif",
            ".bmp" => "image/bmp",
            ".webp" => "image/webp",
            ".svg" => "image/svg+xml",
            ".pdf" => "application/pdf",
            ".txt" or ".log" => "text/plain",
            ".csv" => "text/csv",
            ".html" or ".htm" => "text/html",
            ".xml" => "application/xml",
            ".json" => "application/json",
            ".zip" => "application/zip",
            ".doc" => "application/msword",
            ".docx" => "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            ".xls" => "application/vnd.ms-excel",
            ".xlsx" => "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            ".ppt" => "application/vnd.ms-powerpoint",
            ".pptx" => "application/vnd.openxmlformats-officedocument.presentationml.presentation",
            ".eml" => "message/rfc822",
            _ => "application/octet-stream"
        };
    }

    private static string BuildDeliveryNotesHtml(EmailDeliveryAnnotation annotation)
    {
        StringBuilder sb = new();

        // Encadré rouge : pièces jointes individuellement trop volumineuses non livrées.
        if (annotation.OversizedAttachments.Count > 0)
        {
            sb.Append("<div style=\"border:1px solid #FCA5A5;border-left:4px solid #DC2626;background:#FEF2F2;padding:12px 14px;margin:0 0 12px 0;font-family:Segoe UI,Arial,sans-serif;font-size:12.5px;line-height:1.45;color:#7F1D1D;text-align:left;font-weight:normal;font-style:normal;\">");
            if (annotation.OversizedAttachments.Count == 1)
            {
                ExtractedAttachment att = annotation.OversizedAttachments[0];
                string safeName = WebUtility.HtmlEncode(att.FileName);
                string safeType = WebUtility.HtmlEncode(DescribeFileType(att.FileName));
                string safeSize = WebUtility.HtmlEncode(FormatFileSizeFr(att.EffectiveSizeBytes));

                sb.Append("<div style=\"font-weight:700;color:#B91C1C;margin-bottom:4px;\">Note Relais Outlook — Pièce jointe non livrée</div>");
                sb.Append($"<div>La pièce jointe se composant du fichier <strong>{safeName}</strong> dont le type est <strong>{safeType}</strong> ({safeSize}) n'a pas pu être livrée à cause de sa taille (limite d'envoi : {annotation.DisplayLimitMegabytes} Mo).</div>");
            }
            else
            {
                sb.Append("<div style=\"font-weight:700;color:#B91C1C;margin-bottom:6px;\">Note Relais Outlook — Pièces jointes non livrées</div>");
                sb.Append($"<div style=\"margin-bottom:6px;\">Les pièces jointes suivantes n'ont pas pu être livrées à cause de leur taille (limite d'envoi : {annotation.DisplayLimitMegabytes} Mo) :</div>");
                sb.Append("<ul style=\"margin:0;padding-left:18px;\">");
                foreach (ExtractedAttachment att in annotation.OversizedAttachments)
                {
                    string safeName = WebUtility.HtmlEncode(att.FileName);
                    string safeType = WebUtility.HtmlEncode(DescribeFileType(att.FileName));
                    string safeSize = WebUtility.HtmlEncode(FormatFileSizeFr(att.EffectiveSizeBytes));
                    sb.Append($"<li>La pièce jointe se composant du fichier <strong>{safeName}</strong> dont le type est <strong>{safeType}</strong> ({safeSize})</li>");
                }
                sb.Append("</ul>");
            }
            sb.Append("</div>");
        }

        // Encadré bleu : envoi fractionné en plusieurs parties [1/N]..[N/N].
        if (annotation.TotalParts > 1)
        {
            sb.Append("<div style=\"border:1px solid #93C5FD;border-left:4px solid #0F6CBD;background:#EFF6FF;padding:10px 14px;margin:0 0 12px 0;font-family:Segoe UI,Arial,sans-serif;font-size:12.5px;line-height:1.45;color:#1E3A8A;text-align:left;font-weight:normal;font-style:normal;\">");
            sb.Append($"<div style=\"font-weight:700;color:#0F6CBD;margin-bottom:4px;\">Note Relais Outlook — Envoi fractionné (Partie {annotation.PartIndex} / {annotation.TotalParts})</div>");
            sb.Append($"<div>La taille cumulée des pièces jointes dépassait la limite d'un seul email ({annotation.DisplayLimitMegabytes} Mo). Cet email a été réparti en {annotation.TotalParts} envois avec le maximum de pièces jointes par message.</div>");
            if (annotation.IncludedAttachments.Count > 0)
            {
                string includedList = string.Join(", ", annotation.IncludedAttachments.Select(static a =>
                    $"<strong>{WebUtility.HtmlEncode(a.FileName)}</strong> ({WebUtility.HtmlEncode(DescribeFileType(a.FileName))} · {WebUtility.HtmlEncode(FormatFileSizeFr(a.EffectiveSizeBytes))})"));
                sb.Append($"<div style=\"margin-top:4px;\">Pièces jointes de cette partie : {includedList}.</div>");
            }
            sb.Append("</div>");
        }

        return sb.ToString();
    }

    private static void AppendDeliveryNotesPlainText(StringBuilder sb, EmailDeliveryAnnotation annotation)
    {
        if (annotation.OversizedAttachments.Count > 0)
        {
            sb.AppendLine("=== NOTE RELAIS OUTLOOK — PIÈCE JOINTE NON LIVRÉE ===");
            foreach (ExtractedAttachment att in annotation.OversizedAttachments)
            {
                sb.AppendLine($"La pièce jointe se composant du fichier {att.FileName} dont le type est {DescribeFileType(att.FileName)} ({FormatFileSizeFr(att.EffectiveSizeBytes)}) n'a pas pu être livrée à cause de sa taille (limite d'envoi : {annotation.DisplayLimitMegabytes} Mo).");
            }
            sb.AppendLine("=====================================================");
            sb.AppendLine();
        }

        if (annotation.TotalParts > 1)
        {
            sb.AppendLine($"=== NOTE RELAIS OUTLOOK — ENVOI FRACTIONNÉ (PARTIE {annotation.PartIndex}/{annotation.TotalParts}) ===");
            sb.AppendLine($"La taille cumulée des pièces jointes dépassait la limite d'un seul email ({annotation.DisplayLimitMegabytes} Mo).");
            if (annotation.IncludedAttachments.Count > 0)
            {
                string includedList = string.Join(", ", annotation.IncludedAttachments.Select(static a =>
                    $"{a.FileName} ({DescribeFileType(a.FileName)} - {FormatFileSizeFr(a.EffectiveSizeBytes)})"));
                sb.AppendLine($"Pièces jointes incluses dans cette partie : {includedList}.");
            }
            sb.AppendLine("=================================================================");
            sb.AppendLine();
        }
    }

    private static string BuildOriginHeaderHtml(ExtractedEmailContent email)
    {
        string from = WebUtility.HtmlEncode(FormatSenderLine(email.SenderName, email.SenderEmail));
        string date = WebUtility.HtmlEncode(email.ReceivedAt.ToLocalTime().ToString("dddd dd MMMM yyyy à HH:mm", FrenchCulture));
        string subject = WebUtility.HtmlEncode(string.IsNullOrWhiteSpace(email.Subject) ? "(Sans objet)" : email.Subject);

        StringBuilder sb = new();
        sb.Append("<div style=\"border-left:3px solid #0F6CBD;background:#F8FAFC;padding:10px 14px;margin:0 0 16px 0;font-family:Segoe UI,Arial,sans-serif;font-size:12.5px;line-height:1.45;color:#334155;text-align:left;font-weight:normal;font-style:normal;\">");
        sb.Append("<div style=\"font-weight:600;color:#0F6CBD;margin-bottom:6px;\">Message transféré automatiquement par Relais Outlook</div>");
        sb.Append($"<div><strong>De :</strong> {from}</div>");
        sb.Append($"<div><strong>Envoyé :</strong> {date}</div>");
        if (!string.IsNullOrWhiteSpace(email.OriginalTo))
        {
            sb.Append($"<div><strong>À :</strong> {WebUtility.HtmlEncode(email.OriginalTo)}</div>");
        }
        if (!string.IsNullOrWhiteSpace(email.OriginalCc))
        {
            sb.Append($"<div><strong>Cc :</strong> {WebUtility.HtmlEncode(email.OriginalCc)}</div>");
        }
        sb.Append($"<div><strong>Objet :</strong> {subject}</div>");
        sb.Append("</div>");
        return sb.ToString();
    }

    private static string FormatSenderLine(string senderName, string senderEmail)
    {
        if (!string.IsNullOrWhiteSpace(senderName) && !string.IsNullOrWhiteSpace(senderEmail)
            && !string.Equals(senderName, senderEmail, StringComparison.OrdinalIgnoreCase))
        {
            return $"{senderName} <{senderEmail}>";
        }

        return !string.IsNullOrWhiteSpace(senderEmail) ? senderEmail : (!string.IsNullOrWhiteSpace(senderName) ? senderName : "Expéditeur inconnu");
    }
}
