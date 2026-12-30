// Importation des types d'encodage UTF-8 et des entités/énumérations du domaine.
using System.Text;
using RelaisOutlook.Domain.Entities;
using RelaisOutlook.Domain.Enums;

// Déclaration de l'espace de noms dédié aux services métier purs du domaine.
namespace RelaisOutlook.Domain.Services;

/// <summary>
/// Limite d'envoi connue d'un fournisseur d'expédition (en octets encodés MIME Base64 + affichage Mo).
/// </summary>
public sealed record ProviderSizeLimit(
    long MaxEncodedBytes,
    int DisplayLimitMegabytes,
    string ProviderLabel);

/// <summary>
/// Décrit un email planifié pour envoi (avec son objet éventuel numéroté [1/N], ses pièces jointes affectées et ses notes Relais Outlook).
/// </summary>
public sealed record PlannedEmailDelivery(
    ExtractedEmailContent EmailPart,
    string Subject,
    EmailDeliveryAnnotation? Annotation);

/// <summary>
/// Planifie intelligemment la livraison des pièces jointes d'un email extrait selon la limite réelle du serveur d'envoi :
/// 1. Conserve toujours le contenu complet et toute la mise en forme HTML d'origine (couleurs, gras, italique, tableaux, images CID).
/// 2. Écarte toute pièce jointe individuellement trop lourde et insère une note Relais Outlook (nom, type, taille).
/// 3. Lorsque plusieurs pièces jointes sont livrables individuellement mais que leur somme dépasse la limite,
///    les regroupe de façon optimale (Best-Fit Decreasing) pour maximiser le nombre de pièces jointes par email
///    et numérote l'objet à partir de 1 ([1/N], [2/N], ...).
/// </summary>
public static class AttachmentDeliveryPlanner
{
    private const long OneMiB = 1024L * 1024L;

    // Marge fixe réservée aux en-têtes SMTP/MIME, aux frontières multipart et à la note Relais Outlook.
    private const long FramingReserveBytes = 96L * 1024L;

    /// <summary>
    /// Détermine la limite sécurisée de taille encodée MIME d'après le compte expéditeur configuré.
    /// </summary>
    public static ProviderSizeLimit ResolveSizeLimit(SenderRelayConfig? senderConfig)
    {
        if (senderConfig is null)
        {
            return new ProviderSizeLimit(24 * OneMiB, 25, "Outlook");
        }

        if (senderConfig.Mode == SenderRelayMode.OAuthBrowserAccount)
        {
            return senderConfig.OAuthProvider == OAuthMailProvider.Google
                ? new ProviderSizeLimit(24 * OneMiB, 25, "Google Gmail")
                : new ProviderSizeLimit(32 * OneMiB, 35, "Microsoft 365 / Outlook");
        }

        if (senderConfig.Mode == SenderRelayMode.ExternalSmtpAccount)
        {
            string host = (senderConfig.SmtpHost ?? string.Empty).Trim().ToLowerInvariant();
            if (host.Contains("gmail.com", StringComparison.Ordinal))
            {
                return new ProviderSizeLimit(24 * OneMiB, 25, "Google Gmail");
            }
            if (host.Contains("yahoo.com", StringComparison.Ordinal))
            {
                return new ProviderSizeLimit(24 * OneMiB, 25, "Yahoo Mail");
            }
            if (host.Contains("mail.me.com", StringComparison.Ordinal))
            {
                return new ProviderSizeLimit(19 * OneMiB, 20, "Apple iCloud");
            }
            if (host.Contains("laposte.net", StringComparison.Ordinal))
            {
                return new ProviderSizeLimit(19 * OneMiB, 20, "La Poste");
            }
            if (host.Contains("office365.com", StringComparison.Ordinal))
            {
                return new ProviderSizeLimit(32 * OneMiB, 35, "Microsoft 365");
            }
            if (host.Contains("outlook.com", StringComparison.Ordinal))
            {
                return new ProviderSizeLimit(24 * OneMiB, 25, "Microsoft Outlook / Hotmail");
            }

            return new ProviderSizeLimit(24 * OneMiB, 25, "serveur SMTP");
        }

        // Modes Outlook COM (Auto ou compte Outlook spécifique) : limite universelle sûre (25 Mo).
        return new ProviderSizeLimit(24 * OneMiB, 25, "Outlook");
    }

    /// <summary>
    /// Estime la taille réelle d'une pièce jointe une fois encodée en Base64 MIME (retours à la ligne + en-têtes compris).
    /// </summary>
    public static long EstimateEncodedAttachmentBytes(long rawBytes)
    {
        if (rawBytes <= 0)
        {
            return 0;
        }

        long base64Bytes = ((rawBytes + 2) / 3) * 4;
        long crlfOverhead = (base64Bytes / 76) * 2;
        return base64Bytes + crlfOverhead + 512;
    }

    /// <summary>
    /// Calcule le plan d'envoi optimal (1 email standard, 1 email avec note de fichier trop lourd,
    /// ou N emails numérotés [1/N]..[N/N] maximisant les pièces jointes par envoi).
    /// </summary>
    public static IReadOnlyList<PlannedEmailDelivery> PlanDelivery(
        ExtractedEmailContent email,
        ProviderSizeLimit limit,
        bool includeAttachments = true)
    {
        ArgumentNullException.ThrowIfNull(email);
        ArgumentNullException.ThrowIfNull(limit);

        string baseSubject = ExtractedEmailComposer.BuildForwardedSubject(email.Subject);

        if (!includeAttachments || email.Attachments.Count == 0)
        {
            ExtractedEmailContent noAttEmail = includeAttachments
                ? email
                : email.CloneWithAttachments(Array.Empty<ExtractedAttachment>());
            return new[] { new PlannedEmailDelivery(noAttEmail, baseSubject, Annotation: null) };
        }

        // Calcule la taille encodée du corps (texte + HTML) + marge de cadrage MIME.
        long bodyEncodedBytes =
            EstimateEncodedAttachmentBytes(Encoding.UTF8.GetByteCount(email.HtmlBody ?? string.Empty))
            + EstimateEncodedAttachmentBytes(Encoding.UTF8.GetByteCount(email.TextBody ?? string.Empty))
            + FramingReserveBytes;

        // Sépare les images intégrées HTML (CID, essentielles à la mise en page) des pièces jointes fichiers classiques.
        List<ExtractedAttachment> inlineImages = new();
        List<ExtractedAttachment> fileAttachments = new();

        foreach (ExtractedAttachment att in email.Attachments)
        {
            bool isValidInline = att.IsInline
                && !string.IsNullOrWhiteSpace(att.ContentId)
                && !att.SkippedDuringExtractionForSize
                && att.ContentBytes.Length > 0;

            if (isValidInline)
            {
                inlineImages.Add(att);
            }
            else if (att.EffectiveSizeBytes > 0)
            {
                fileAttachments.Add(att);
            }
        }

        // Vérifie que les images inline elles-mêmes ne dépassent pas le budget global.
        long inlineEncodedBytes = 0;
        List<ExtractedAttachment> keptInlineImages = new();
        List<ExtractedAttachment> oversizedAttachments = new();

        foreach (ExtractedAttachment inlineAtt in inlineImages)
        {
            long est = EstimateEncodedAttachmentBytes(inlineAtt.EffectiveSizeBytes);
            if (bodyEncodedBytes + inlineEncodedBytes + est <= limit.MaxEncodedBytes)
            {
                keptInlineImages.Add(inlineAtt);
                inlineEncodedBytes += est;
            }
            else
            {
                oversizedAttachments.Add(inlineAtt);
            }
        }

        long perEmailAttachmentBudget = Math.Max(0, limit.MaxEncodedBytes - bodyEncodedBytes - inlineEncodedBytes);

        // Sépare les pièces jointes individuellement trop lourdes de celles pouvant être expédiées.
        List<(int OriginalIndex, ExtractedAttachment Attachment, long EncodedBytes)> sendable = new();
        for (int i = 0; i < fileAttachments.Count; i++)
        {
            ExtractedAttachment att = fileAttachments[i];
            long encodedSize = EstimateEncodedAttachmentBytes(att.EffectiveSizeBytes);

            if (att.SkippedDuringExtractionForSize || att.ContentBytes.Length == 0 || encodedSize > perEmailAttachmentBudget)
            {
                oversizedAttachments.Add(att);
            }
            else
            {
                sendable.Add((i, att, encodedSize));
            }
        }

        // Cas 1 & Cas 2 : toutes les pièces jointes livrables tiennent dans 1 seul email (avec ou sans fichiers trop lourds exclus).
        long totalSendableEncoded = sendable.Sum(static s => s.EncodedBytes);
        if (totalSendableEncoded <= perEmailAttachmentBudget)
        {
            List<ExtractedAttachment> includedFiles = sendable.Select(static s => s.Attachment).ToList();
            List<ExtractedAttachment> combined = new(keptInlineImages.Count + includedFiles.Count);
            combined.AddRange(keptInlineImages);
            combined.AddRange(includedFiles);

            EmailDeliveryAnnotation? annotation = oversizedAttachments.Count > 0
                ? new EmailDeliveryAnnotation(
                    PartIndex: 1,
                    TotalParts: 1,
                    DisplayLimitMegabytes: limit.DisplayLimitMegabytes,
                    ProviderLabel: limit.ProviderLabel,
                    IncludedAttachments: includedFiles,
                    OversizedAttachments: oversizedAttachments)
                : null;

            return new[]
            {
                new PlannedEmailDelivery(email.CloneWithAttachments(combined), baseSubject, annotation)
            };
        }

        // Cas 3 & Cas 4 : la somme des pièces jointes livrables dépasse la limite -> regroupement optimal (Best-Fit Decreasing)
        // afin de placer le maximum de pièces jointes dans chaque email et minimiser le nombre d'envois.
        List<AttachmentBin> bins = PackAttachmentsBestFitDecreasing(sendable, perEmailAttachmentBudget);

        // Restaure un ordre naturel : tri interne par indice d'origine, puis tri des lots par leur premier fichier.
        foreach (AttachmentBin bin in bins)
        {
            bin.Items.Sort(static (a, b) => a.OriginalIndex.CompareTo(b.OriginalIndex));
        }
        bins.Sort(static (a, b) => a.Items[0].OriginalIndex.CompareTo(b.Items[0].OriginalIndex));

        int totalParts = bins.Count;
        List<PlannedEmailDelivery> plan = new(totalParts);

        for (int idx = 0; idx < totalParts; idx++)
        {
            int partNumber = idx + 1;
            List<ExtractedAttachment> partFiles = bins[idx].Items.Select(static x => x.Attachment).ToList();
            List<ExtractedAttachment> combined = new(keptInlineImages.Count + partFiles.Count);
            combined.AddRange(keptInlineImages);
            combined.AddRange(partFiles);

            string numberedSubject = $"{baseSubject} [{partNumber}/{totalParts}]";
            EmailDeliveryAnnotation annotation = new(
                PartIndex: partNumber,
                TotalParts: totalParts,
                DisplayLimitMegabytes: limit.DisplayLimitMegabytes,
                ProviderLabel: limit.ProviderLabel,
                IncludedAttachments: partFiles,
                OversizedAttachments: oversizedAttachments);

            plan.Add(new PlannedEmailDelivery(email.CloneWithAttachments(combined), numberedSubject, annotation));
        }

        return plan;
    }

    /// <summary>
    /// Construit un résumé français concis d'un plan d'envoi terminé (succès simple, pièces jointes exclues ou fractionnement).
    /// </summary>
    public static string BuildDeliverySummary(
        IReadOnlyList<PlannedEmailDelivery> plan,
        string transportLabel)
    {
        if (plan.Count == 0)
        {
            return $"Email envoyé ({transportLabel}).";
        }

        EmailDeliveryAnnotation? firstNote = plan[0].Annotation;
        int oversizedCount = firstNote?.OversizedAttachments.Count ?? 0;

        if (plan.Count > 1 && oversizedCount > 0)
        {
            return $"Email fractionné en {plan.Count} parties ({transportLabel}) ; {oversizedCount} pièce(s) jointe(s) trop lourde(s) signalée(s) par note.";
        }

        if (plan.Count > 1)
        {
            return $"Email fractionné et envoyé en {plan.Count} parties ({transportLabel}).";
        }

        if (oversizedCount > 0)
        {
            string names = string.Join(", ", firstNote!.OversizedAttachments.Select(static a => a.FileName));
            return $"Email envoyé sans {oversizedCount} pièce(s) jointe(s) trop volumineuse(s) ({names}) avec note explicative ({transportLabel}).";
        }

        return $"Email envoyé ({transportLabel}).";
    }

    private static List<AttachmentBin> PackAttachmentsBestFitDecreasing(
        List<(int OriginalIndex, ExtractedAttachment Attachment, long EncodedBytes)> items,
        long binCapacity)
    {
        List<(int OriginalIndex, ExtractedAttachment Attachment, long EncodedBytes)> sorted = items
            .OrderByDescending(static x => x.EncodedBytes)
            .ThenBy(static x => x.OriginalIndex)
            .ToList();

        List<AttachmentBin> bins = new();
        foreach (var item in sorted)
        {
            AttachmentBin? bestBin = null;
            long smallestRemaining = long.MaxValue;

            foreach (AttachmentBin bin in bins)
            {
                long remainingAfter = binCapacity - (bin.UsedEncodedBytes + item.EncodedBytes);
                if (remainingAfter >= 0 && remainingAfter < smallestRemaining)
                {
                    smallestRemaining = remainingAfter;
                    bestBin = bin;
                }
            }

            if (bestBin is null)
            {
                bestBin = new AttachmentBin();
                bins.Add(bestBin);
            }

            bestBin.Items.Add((item.OriginalIndex, item.Attachment));
            bestBin.UsedEncodedBytes += item.EncodedBytes;
        }

        return bins;
    }

    private sealed class AttachmentBin
    {
        public List<(int OriginalIndex, ExtractedAttachment Attachment)> Items { get; } = new();
        public long UsedEncodedBytes { get; set; }
    }
}

