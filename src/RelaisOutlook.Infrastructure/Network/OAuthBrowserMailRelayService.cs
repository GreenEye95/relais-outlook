// Importation des outils réseau, cryptographie, processus et JSON natifs .NET 9 (zéro package NuGet).
using System.Diagnostics;
using System.Net;
using System.Net.Http.Headers;
using System.Net.Sockets;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
// Importation des interfaces et modèles applicatifs.
using RelaisOutlook.Application.Interfaces;
using RelaisOutlook.Application.Models;
// Importation des constantes, entités, énumérations et services purs du domaine.
using RelaisOutlook.Domain.Constants;
using RelaisOutlook.Domain.Entities;
using RelaisOutlook.Domain.Enums;
using RelaisOutlook.Domain.Services;

// Déclaration de l'espace de noms dédié au relais réseau sécurisé.
namespace RelaisOutlook.Infrastructure.Network;

/// <summary>
/// Implémente l'authentification OAuth 2.0 Authorization Code + PKCE (RFC 7636 / RFC 8252) dans le navigateur système
/// (compatible 2FA/MFA, Authenticator, SMS, Passkeys) et expédie directement les emails extraits via
/// Microsoft Graph API (Outlook / Hotmail / Microsoft 365) ou Gmail REST API (Gmail / Google Workspace).
/// 100 % .NET 9 natif, zéro package NuGet, zéro droits administrateur.
/// </summary>
public sealed class OAuthBrowserMailRelayService : IOAuthBrowserRelayService, IDisposable
{
    private const string MicrosoftScopes =
        "openid email profile offline_access https://graph.microsoft.com/Mail.Send https://graph.microsoft.com/User.Read";

    private const string GoogleScopes =
        "openid email profile https://www.googleapis.com/auth/gmail.send";

    // Seuil de bascule vers la session d'upload Microsoft Graph (en dessous de la limite de 4 Mo JSON incluant Base64).
    private const int GraphInlineAttachmentLimitBytes = 2_500_000;

    // Taille d'un bloc d'upload Microsoft Graph (multiple exact de 320 Kio exigé par l'API Graph : 10 x 320 Kio = 3 276 800 o).
    private const int GraphUploadChunkSizeBytes = 3_276_800;

    // Seuil de bascule vers l'upload media Gmail (jusqu'à 35 Mo).
    private const int GmailJsonUploadLimitBytes = 4_000_000;

    // Délai maximal laissé à l'utilisateur pour valider sa connexion + 2FA dans le navigateur.
    private static readonly TimeSpan BrowserSignInTimeout = TimeSpan.FromMinutes(3);

    private static readonly JsonSerializerOptions JsonReadOptions = new()
    {
        PropertyNameCaseInsensitive = true
    };

    private readonly ISecretProtector _secretProtector;
    private readonly HttpClient _httpClient;
    private readonly SemaphoreSlim _refreshLock = new(1, 1);
    private bool _disposed;

    /// <inheritdoc />
    public event EventHandler<SenderRelayConfig>? TokensRefreshed;

    /// <summary>
    /// Initialise le service OAuth navigateur avec son protecteur DPAPI Windows local.
    /// </summary>
    public OAuthBrowserMailRelayService(ISecretProtector secretProtector)
    {
        _secretProtector = secretProtector ?? throw new ArgumentNullException(nameof(secretProtector));
        _httpClient = new HttpClient
        {
            Timeout = TimeSpan.FromSeconds(60)
        };
        _httpClient.DefaultRequestHeaders.UserAgent.ParseAdd("RelaisOutlook/2.2");
    }

    /// <inheritdoc />
    public OAuthDefaultClientConfig LoadBundledDefaults()
    {
        string[] candidatePaths =
        {
            Path.Combine(AppContext.BaseDirectory, "oauth-defaults.json"),
            Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                OutlookConstants.ApplicationName,
                "oauth-defaults.json")
        };

        foreach (string path in candidatePaths)
        {
            try
            {
                if (!File.Exists(path))
                {
                    continue;
                }

                string json = File.ReadAllText(path, Encoding.UTF8);
                OAuthDefaultClientConfig? loaded = JsonSerializer.Deserialize<OAuthDefaultClientConfig>(json, JsonReadOptions);
                if (loaded is not null)
                {
                    if (string.IsNullOrWhiteSpace(loaded.MicrosoftTenantId))
                    {
                        loaded.MicrosoftTenantId = "common";
                    }

                    return loaded;
                }
            }
            catch
            {
                // Ignore un fichier oauth-defaults.json illisible sans bloquer l'application.
            }
        }

        return new OAuthDefaultClientConfig();
    }

    /// <inheritdoc />
    public async Task<OAuthSignInResult> SignInInBrowserAsync(
        OAuthMailProvider provider,
        string clientId,
        string? clientSecret,
        string? tenantId,
        string? loginHintEmail = null,
        CancellationToken cancellationToken = default)
    {
        string cleanClientId = (clientId ?? string.Empty).Trim();
        string cleanSecret = (clientSecret ?? string.Empty).Trim();
        string cleanTenant = string.IsNullOrWhiteSpace(tenantId) ? "common" : tenantId.Trim();

        if (string.IsNullOrWhiteSpace(cleanClientId))
        {
            return OAuthSignInResult.Failure(
                provider,
                provider == OAuthMailProvider.Microsoft
                    ? "Saisissez le Client ID (ID d'application) Microsoft Entra ID dans la section Paramètres OAuth."
                    : "Saisissez le Client ID (et le Client Secret) Google Cloud OAuth dans la section Paramètres OAuth.");
        }

        // Génère les paramètres cryptographiques PKCE (RFC 7636) et l'état anti-CSRF.
        string codeVerifier = GenerateRandomBase64Url(32);
        string codeChallenge = Rfc2822MimeBuilder.ToBase64Url(SHA256.HashData(Encoding.ASCII.GetBytes(codeVerifier)));
        string state = GenerateRandomBase64Url(24);

        // Démarre un serveur loopback local éphémère (sans droits administrateur).
        using HttpListener listener = CreateLoopbackListener(out string redirectUri);

        try
        {
            string authorizeUrl = BuildAuthorizeUrl(
                provider,
                cleanClientId,
                cleanTenant,
                redirectUri,
                codeChallenge,
                state,
                loginHintEmail);

            // Ouvre le navigateur système par défaut sur la page officielle Microsoft ou Google.
            try
            {
                Process.Start(new ProcessStartInfo(authorizeUrl) { UseShellExecute = true });
            }
            catch (Exception ex)
            {
                return OAuthSignInResult.Failure(provider, $"Impossible d'ouvrir le navigateur système : {ex.Message}");
            }

            // Attend le retour de redirection OAuth (max 3 minutes ou annulation).
            using CancellationTokenSource timeoutCts = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
            timeoutCts.CancelAfter(BrowserSignInTimeout);

            (string? authCode, string? oauthError) = await WaitForLoopbackCallbackAsync(listener, state, timeoutCts.Token)
                .ConfigureAwait(false);

            if (!string.IsNullOrWhiteSpace(oauthError))
            {
                return OAuthSignInResult.Failure(provider, oauthError);
            }

            if (string.IsNullOrWhiteSpace(authCode))
            {
                return OAuthSignInResult.Failure(provider, "Aucun code d'autorisation n'a été reçu du navigateur.");
            }

            // Échange le code d'autorisation + PKCE code_verifier contre les jetons d'accès et de renouvellement.
            TokenExchangeResponse tokens = await ExchangeAuthorizationCodeAsync(
                provider,
                cleanClientId,
                cleanSecret,
                cleanTenant,
                authCode,
                redirectUri,
                codeVerifier,
                cancellationToken).ConfigureAwait(false);

            if (!tokens.Ok || string.IsNullOrWhiteSpace(tokens.AccessToken))
            {
                return OAuthSignInResult.Failure(provider, tokens.Error ?? "Échec de l'échange de jetons OAuth.");
            }

            // Découvre automatiquement l'adresse email réelle et le nom du compte connecté.
            (string email, string displayName) = await ResolveConnectedUserIdentityAsync(
                provider,
                tokens.AccessToken,
                tokens.IdToken,
                loginHintEmail,
                cancellationToken).ConfigureAwait(false);

            if (string.IsNullOrWhiteSpace(email))
            {
                return OAuthSignInResult.Failure(
                    provider,
                    "Connexion OAuth acceptée mais impossible de déterminer l'adresse email du compte.");
            }

            string protectedAccess = _secretProtector.Protect(tokens.AccessToken);
            string protectedRefresh = string.IsNullOrWhiteSpace(tokens.RefreshToken)
                ? string.Empty
                : _secretProtector.Protect(tokens.RefreshToken);
            string protectedClientSecret = string.IsNullOrWhiteSpace(cleanSecret)
                ? string.Empty
                : _secretProtector.Protect(cleanSecret);

            DateTimeOffset expiresAt = DateTimeOffset.UtcNow.AddSeconds(Math.Max(60, tokens.ExpiresInSeconds - 60));

            string providerLabel = provider == OAuthMailProvider.Microsoft ? "Microsoft" : "Google";
            return new OAuthSignInResult
            {
                Ok = true,
                Provider = provider,
                ConnectedEmail = email,
                ConnectedName = displayName,
                AccessTokenProtected = protectedAccess,
                RefreshTokenProtected = protectedRefresh,
                ExpiresAt = expiresAt,
                ClientId = cleanClientId,
                ClientSecretProtected = protectedClientSecret,
                TenantId = cleanTenant,
                Message = $"Compte {providerLabel} connecté via navigateur : {email}."
            };
        }
        catch (OperationCanceledException)
        {
            return OAuthSignInResult.Failure(
                provider,
                "La connexion dans le navigateur a été annulée ou a expiré (délai de 3 minutes dépassé).");
        }
        catch (Exception ex)
        {
            return OAuthSignInResult.Failure(provider, $"Erreur lors de la connexion OAuth : {ex.Message}");
        }
        finally
        {
            try
            {
                if (listener.IsListening)
                {
                    listener.Stop();
                }
            }
            catch
            {
                // Ignore toute erreur de fermeture du listener local.
            }
        }
    }

    /// <inheritdoc />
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
            return OperationResult.Failure(validationError ?? "Session OAuth non connectée.");
        }

        if (recipients.Count == 0)
        {
            return OperationResult.Failure("Aucun destinataire actif configuré.");
        }

        (bool tokenOk, string accessToken, string? tokenError) = await EnsureFreshAccessTokenAsync(
            senderConfig,
            forceRefresh: false,
            cancellationToken).ConfigureAwait(false);

        if (!tokenOk)
        {
            return OperationResult.Failure(tokenError ?? "Session OAuth expirée. Reconnectez votre compte dans le navigateur.");
        }

        OperationResult attempt = await SendWithAccessTokenAsync(
            email,
            senderConfig,
            accessToken,
            recipients,
            includeAttachments,
            cancellationToken).ConfigureAwait(false);

        // En cas de 401 ponctuel (horloge décalée ou jeton révoqué avant expiration), retente une seule fois après rafraîchissement forcé.
        if (!attempt.Ok && attempt.Message.Contains("(401)", StringComparison.Ordinal))
        {
            (bool retryOk, string refreshedToken, string? retryError) = await EnsureFreshAccessTokenAsync(
                senderConfig,
                forceRefresh: true,
                cancellationToken).ConfigureAwait(false);

            if (!retryOk)
            {
                return OperationResult.Failure(retryError ?? attempt.Message);
            }

            return await SendWithAccessTokenAsync(
                email,
                senderConfig,
                refreshedToken,
                recipients,
                includeAttachments,
                cancellationToken).ConfigureAwait(false);
        }

        return attempt;
    }

    /// <inheritdoc />
    public async Task<OperationResult> TestConnectionAsync(
        SenderRelayConfig senderConfig,
        string testRecipientEmail,
        CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(senderConfig);

        string target = !string.IsNullOrWhiteSpace(testRecipientEmail) && EmailAddressValidator.IsValidEmail(testRecipientEmail)
            ? testRecipientEmail.Trim()
            : senderConfig.OAuthConnectedEmail.Trim();

        if (string.IsNullOrWhiteSpace(target))
        {
            return OperationResult.Failure("Aucune adresse destinataire disponible pour envoyer le message de test.");
        }

        string providerName = senderConfig.OAuthProvider == OAuthMailProvider.Microsoft
            ? "Microsoft Graph API (Outlook / Microsoft 365)"
            : "Google Gmail REST API";

        ExtractedEmailContent testMail = new()
        {
            Subject = "Test de connexion navigateur OAuth 2.0 — Relais Outlook",
            SenderName = string.IsNullOrWhiteSpace(senderConfig.OAuthConnectedName)
                ? "Relais Outlook"
                : senderConfig.OAuthConnectedName,
            SenderEmail = senderConfig.OAuthConnectedEmail,
            OriginalTo = target,
            ReceivedAt = DateTimeOffset.UtcNow,
            IsHtml = false,
            TextBody =
                $"Bonjour,\n\nCe message confirme que votre compte {senderConfig.OAuthConnectedEmail} est connecté de façon sécurisée (compatible 2FA/MFA) via {providerName}.\n\nRelais Outlook est prêt à transférer automatiquement vos emails sans configuration SMTP manuelle."
        };

        OperationResult sendResult = await SendExtractedEmailAsync(
            testMail,
            senderConfig,
            new[] { target },
            includeAttachments: false,
            cancellationToken).ConfigureAwait(false);

        return sendResult.Ok
            ? OperationResult.Success($"Connexion OAuth validée ! Un email de test a été envoyé à {target} depuis {senderConfig.OAuthConnectedEmail}.")
            : sendResult;
    }

    private async Task<OperationResult> SendWithAccessTokenAsync(
        ExtractedEmailContent email,
        SenderRelayConfig senderConfig,
        string accessToken,
        IReadOnlyList<string> recipients,
        bool includeAttachments,
        CancellationToken cancellationToken)
    {
        ProviderSizeLimit limit = AttachmentDeliveryPlanner.ResolveSizeLimit(senderConfig);
        IReadOnlyList<PlannedEmailDelivery> plan = AttachmentDeliveryPlanner.PlanDelivery(email, limit, includeAttachments);

        foreach (PlannedEmailDelivery part in plan)
        {
            OperationResult partResult = senderConfig.OAuthProvider == OAuthMailProvider.Microsoft
                ? await SendViaMicrosoftGraphAsync(part.EmailPart, senderConfig, accessToken, recipients, includeAttachments, part.Subject, part.Annotation, cancellationToken).ConfigureAwait(false)
                : await SendViaGmailApiAsync(part.EmailPart, senderConfig, accessToken, recipients, includeAttachments, part.Subject, part.Annotation, cancellationToken).ConfigureAwait(false);

            if (!partResult.Ok)
            {
                return partResult;
            }
        }

        string apiLabel = senderConfig.OAuthProvider == OAuthMailProvider.Microsoft
            ? $"Microsoft Graph ({senderConfig.OAuthConnectedEmail})"
            : $"Gmail API ({senderConfig.OAuthConnectedEmail})";

        return OperationResult.Success(AttachmentDeliveryPlanner.BuildDeliverySummary(plan, apiLabel));
    }

    private async Task<OperationResult> SendViaMicrosoftGraphAsync(
        ExtractedEmailContent email,
        SenderRelayConfig senderConfig,
        string accessToken,
        IReadOnlyList<string> recipients,
        bool includeAttachments,
        string subjectOverride,
        EmailDeliveryAnnotation? annotation,
        CancellationToken cancellationToken)
    {
        try
        {
            List<ExtractedAttachment> validAttachments = includeAttachments
                ? email.Attachments.Where(static a => a.ContentBytes.Length > 0).ToList()
                : new List<ExtractedAttachment>();

            long totalAttachmentBytes = validAttachments.Sum(static a => (long)a.ContentBytes.Length);
            bool useUploadSession = totalAttachmentBytes > GraphInlineAttachmentLimitBytes;

            if (!useUploadSession)
            {
                Dictionary<string, object?> messagePayload = BuildGraphMessagePayload(email, recipients, validAttachments, subjectOverride, annotation);
                Dictionary<string, object?> sendMailBody = new()
                {
                    ["message"] = messagePayload,
                    ["saveToSentItems"] = true
                };

                using HttpRequestMessage request = CreateBearerJsonRequest(
                    HttpMethod.Post,
                    "https://graph.microsoft.com/v1.0/me/sendMail",
                    accessToken,
                    sendMailBody);

                using HttpResponseMessage response = await _httpClient.SendAsync(request, cancellationToken).ConfigureAwait(false);
                if (response.IsSuccessStatusCode)
                {
                    return OperationResult.Success($"Email envoyé via Microsoft Graph ({senderConfig.OAuthConnectedEmail}).");
                }

                string errorBody = await response.Content.ReadAsStringAsync(cancellationToken).ConfigureAwait(false);
                return OperationResult.Failure(FormatFriendlyApiError(OAuthMailProvider.Microsoft, response.StatusCode, errorBody));
            }

            // Envoi avec pièces jointes volumineuses (> 2,5 Mo) : création brouillon + upload par morceaux + envoi.
            return await SendLargeMessageViaMicrosoftGraphAsync(
                email,
                senderConfig,
                accessToken,
                recipients,
                validAttachments,
                subjectOverride,
                annotation,
                cancellationToken).ConfigureAwait(false);
        }
        catch (Exception ex)
        {
            return OperationResult.Failure($"Erreur d'envoi Microsoft Graph ({senderConfig.OAuthConnectedEmail}) : {ex.Message}");
        }
    }

    private async Task<OperationResult> SendLargeMessageViaMicrosoftGraphAsync(
        ExtractedEmailContent email,
        SenderRelayConfig senderConfig,
        string accessToken,
        IReadOnlyList<string> recipients,
        List<ExtractedAttachment> attachments,
        string subjectOverride,
        EmailDeliveryAnnotation? annotation,
        CancellationToken cancellationToken)
    {
        string? draftId = null;
        try
        {
            // 1. Crée le brouillon sur la boîte Microsoft de l'expéditeur.
            Dictionary<string, object?> draftPayload = BuildGraphMessagePayload(email, recipients, Array.Empty<ExtractedAttachment>(), subjectOverride, annotation);
            using HttpRequestMessage createDraftReq = CreateBearerJsonRequest(
                HttpMethod.Post,
                "https://graph.microsoft.com/v1.0/me/messages",
                accessToken,
                draftPayload);

            using HttpResponseMessage createDraftResp = await _httpClient.SendAsync(createDraftReq, cancellationToken).ConfigureAwait(false);
            string draftJson = await createDraftResp.Content.ReadAsStringAsync(cancellationToken).ConfigureAwait(false);
            if (!createDraftResp.IsSuccessStatusCode)
            {
                return OperationResult.Failure(FormatFriendlyApiError(OAuthMailProvider.Microsoft, createDraftResp.StatusCode, draftJson));
            }

            using (JsonDocument doc = JsonDocument.Parse(draftJson))
            {
                if (doc.RootElement.TryGetProperty("id", out JsonElement idEl))
                {
                    draftId = idEl.GetString();
                }
            }

            if (string.IsNullOrWhiteSpace(draftId))
            {
                return OperationResult.Failure("Microsoft Graph n'a pas renvoyé l'identifiant du brouillon pour les pièces jointes volumineuses.");
            }

            // 2. Ajoute chaque pièce jointe (directe si <= 2,5 Mo, session d'upload par blocs sinon).
            foreach (ExtractedAttachment att in attachments)
            {
                string mimeType = string.IsNullOrWhiteSpace(att.ContentType)
                    ? ExtractedEmailComposer.GuessMimeType(att.FileName)
                    : att.ContentType;

                if (att.ContentBytes.Length <= GraphInlineAttachmentLimitBytes)
                {
                    Dictionary<string, object?> inlineAtt = BuildGraphFileAttachmentObject(att, mimeType);
                    using HttpRequestMessage attReq = CreateBearerJsonRequest(
                        HttpMethod.Post,
                        $"https://graph.microsoft.com/v1.0/me/messages/{Uri.EscapeDataString(draftId)}/attachments",
                        accessToken,
                        inlineAtt);

                    using HttpResponseMessage attResp = await _httpClient.SendAsync(attReq, cancellationToken).ConfigureAwait(false);
                    if (!attResp.IsSuccessStatusCode)
                    {
                        string attErr = await attResp.Content.ReadAsStringAsync(cancellationToken).ConfigureAwait(false);
                        await TryDeleteGraphDraftAsync(draftId, accessToken).ConfigureAwait(false);
                        return OperationResult.Failure(FormatFriendlyApiError(OAuthMailProvider.Microsoft, attResp.StatusCode, attErr));
                    }
                }
                else
                {
                    OperationResult uploadResult = await UploadLargeGraphAttachmentAsync(
                        draftId,
                        att,
                        mimeType,
                        accessToken,
                        cancellationToken).ConfigureAwait(false);

                    if (!uploadResult.Ok)
                    {
                        await TryDeleteGraphDraftAsync(draftId, accessToken).ConfigureAwait(false);
                        return uploadResult;
                    }
                }
            }

            // 3. Expédie le brouillon complété.
            using HttpRequestMessage sendReq = new(
                HttpMethod.Post,
                $"https://graph.microsoft.com/v1.0/me/messages/{Uri.EscapeDataString(draftId)}/send");
            sendReq.Headers.Authorization = new AuthenticationHeaderValue("Bearer", accessToken);

            using HttpResponseMessage sendResp = await _httpClient.SendAsync(sendReq, cancellationToken).ConfigureAwait(false);
            if (sendResp.IsSuccessStatusCode)
            {
                return OperationResult.Success($"Email envoyé via Microsoft Graph ({senderConfig.OAuthConnectedEmail}).");
            }

            string sendErr = await sendResp.Content.ReadAsStringAsync(cancellationToken).ConfigureAwait(false);
            await TryDeleteGraphDraftAsync(draftId, accessToken).ConfigureAwait(false);
            return OperationResult.Failure(FormatFriendlyApiError(OAuthMailProvider.Microsoft, sendResp.StatusCode, sendErr));
        }
        catch (Exception ex)
        {
            if (!string.IsNullOrWhiteSpace(draftId))
            {
                await TryDeleteGraphDraftAsync(draftId, accessToken).ConfigureAwait(false);
            }

            return OperationResult.Failure($"Erreur d'envoi des pièces jointes volumineuses via Microsoft Graph : {ex.Message}");
        }
    }

    private async Task<OperationResult> UploadLargeGraphAttachmentAsync(
        string draftId,
        ExtractedAttachment attachment,
        string mimeType,
        string accessToken,
        CancellationToken cancellationToken)
    {
        Dictionary<string, object?> attachmentItem = new()
        {
            ["attachmentType"] = "file",
            ["name"] = attachment.FileName,
            ["size"] = attachment.ContentBytes.Length,
            ["contentType"] = mimeType,
            ["isInline"] = attachment.IsInline && !string.IsNullOrWhiteSpace(attachment.ContentId)
        };
        if (attachment.IsInline && !string.IsNullOrWhiteSpace(attachment.ContentId))
        {
            attachmentItem["contentId"] = attachment.ContentId.Trim().Trim('<', '>');
        }

        using HttpRequestMessage sessionReq = CreateBearerJsonRequest(
            HttpMethod.Post,
            $"https://graph.microsoft.com/v1.0/me/messages/{Uri.EscapeDataString(draftId)}/attachments/createUploadSession",
            accessToken,
            new Dictionary<string, object?> { ["AttachmentItem"] = attachmentItem });

        using HttpResponseMessage sessionResp = await _httpClient.SendAsync(sessionReq, cancellationToken).ConfigureAwait(false);
        string sessionJson = await sessionResp.Content.ReadAsStringAsync(cancellationToken).ConfigureAwait(false);
        if (!sessionResp.IsSuccessStatusCode)
        {
            return OperationResult.Failure(FormatFriendlyApiError(OAuthMailProvider.Microsoft, sessionResp.StatusCode, sessionJson));
        }

        string? uploadUrl = null;
        using (JsonDocument doc = JsonDocument.Parse(sessionJson))
        {
            if (doc.RootElement.TryGetProperty("uploadUrl", out JsonElement urlEl))
            {
                uploadUrl = urlEl.GetString();
            }
        }

        if (string.IsNullOrWhiteSpace(uploadUrl))
        {
            return OperationResult.Failure($"Impossible d'ouvrir une session d'envoi pour la pièce jointe « {attachment.FileName} ».");
        }

        byte[] data = attachment.ContentBytes;
        int totalLength = data.Length;
        for (int offset = 0; offset < totalLength; offset += GraphUploadChunkSizeBytes)
        {
            int count = Math.Min(GraphUploadChunkSizeBytes, totalLength - offset);
            using HttpRequestMessage putReq = new(HttpMethod.Put, uploadUrl);
            ByteArrayContent chunkContent = new(data, offset, count);
            chunkContent.Headers.ContentType = new MediaTypeHeaderValue("application/octet-stream");
            chunkContent.Headers.ContentRange = new ContentRangeHeaderValue(offset, offset + count - 1, totalLength);
            putReq.Content = chunkContent;

            using HttpResponseMessage putResp = await _httpClient.SendAsync(putReq, cancellationToken).ConfigureAwait(false);
            if (!putResp.IsSuccessStatusCode)
            {
                string putErr = await putResp.Content.ReadAsStringAsync(cancellationToken).ConfigureAwait(false);
                return OperationResult.Failure(FormatFriendlyApiError(OAuthMailProvider.Microsoft, putResp.StatusCode, putErr));
            }
        }

        return OperationResult.Success("Pièce jointe téléversée.");
    }

    private async Task TryDeleteGraphDraftAsync(string draftId, string accessToken)
    {
        try
        {
            using HttpRequestMessage deleteReq = new(
                HttpMethod.Delete,
                $"https://graph.microsoft.com/v1.0/me/messages/{Uri.EscapeDataString(draftId)}");
            deleteReq.Headers.Authorization = new AuthenticationHeaderValue("Bearer", accessToken);
            using HttpResponseMessage _ = await _httpClient.SendAsync(deleteReq).ConfigureAwait(false);
        }
        catch
        {
            // Nettoyage silencieux du brouillon en cas d'erreur préalable.
        }
    }

    private async Task<OperationResult> SendViaGmailApiAsync(
        ExtractedEmailContent email,
        SenderRelayConfig senderConfig,
        string accessToken,
        IReadOnlyList<string> recipients,
        bool includeAttachments,
        string subjectOverride,
        EmailDeliveryAnnotation? annotation,
        CancellationToken cancellationToken)
    {
        try
        {
            string rawMime = Rfc2822MimeBuilder.BuildRawMimeMessage(
                email,
                senderConfig.OAuthConnectedEmail,
                senderConfig.OAuthConnectedName,
                recipients,
                includeAttachments,
                subjectOverride,
                annotation);
            byte[] rawBytes = Encoding.UTF8.GetBytes(rawMime);

            HttpRequestMessage request;
            if (rawBytes.Length <= GmailJsonUploadLimitBytes)
            {
                string base64Url = Rfc2822MimeBuilder.ToBase64Url(rawBytes);
                request = CreateBearerJsonRequest(
                    HttpMethod.Post,
                    "https://gmail.googleapis.com/gmail/v1/users/me/messages/send",
                    accessToken,
                    new Dictionary<string, string> { ["raw"] = base64Url });
            }
            else
            {
                // Utilise le point de terminaison d'upload media Gmail (jusqu'à 35 Mo).
                request = new HttpRequestMessage(
                    HttpMethod.Post,
                    "https://gmail.googleapis.com/upload/gmail/v1/users/me/messages/send?uploadType=media");
                request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", accessToken);
                ByteArrayContent mimeContent = new(rawBytes);
                mimeContent.Headers.ContentType = new MediaTypeHeaderValue("message/rfc822");
                request.Content = mimeContent;
            }

            using (request)
            using (HttpResponseMessage response = await _httpClient.SendAsync(request, cancellationToken).ConfigureAwait(false))
            {
                if (response.IsSuccessStatusCode)
                {
                    return OperationResult.Success($"Email envoyé via Gmail API ({senderConfig.OAuthConnectedEmail}).");
                }

                string errorBody = await response.Content.ReadAsStringAsync(cancellationToken).ConfigureAwait(false);
                return OperationResult.Failure(FormatFriendlyApiError(OAuthMailProvider.Google, response.StatusCode, errorBody));
            }
        }
        catch (Exception ex)
        {
            return OperationResult.Failure($"Erreur d'envoi Gmail API ({senderConfig.OAuthConnectedEmail}) : {ex.Message}");
        }
    }

    private async Task<(bool Ok, string AccessToken, string? Error)> EnsureFreshAccessTokenAsync(
        SenderRelayConfig senderConfig,
        bool forceRefresh,
        CancellationToken cancellationToken)
    {
        await _refreshLock.WaitAsync(cancellationToken).ConfigureAwait(false);
        try
        {
            string currentAccess = _secretProtector.Unprotect(senderConfig.OAuthAccessTokenProtected);
            bool stillValid = !forceRefresh
                && !string.IsNullOrWhiteSpace(currentAccess)
                && senderConfig.OAuthTokenExpiresAt.HasValue
                && senderConfig.OAuthTokenExpiresAt.Value > DateTimeOffset.UtcNow.AddMinutes(2);

            if (stillValid)
            {
                return (true, currentAccess, null);
            }

            string refreshToken = _secretProtector.Unprotect(senderConfig.OAuthRefreshTokenProtected);
            if (string.IsNullOrWhiteSpace(refreshToken))
            {
                if (!forceRefresh && !string.IsNullOrWhiteSpace(currentAccess))
                {
                    return (true, currentAccess, null);
                }

                return (false, string.Empty, "Session OAuth expirée (aucun jeton de renouvellement). Reconnectez votre compte dans le navigateur.");
            }

            string clientSecret = _secretProtector.Unprotect(senderConfig.OAuthClientSecretProtected);
            string tenant = string.IsNullOrWhiteSpace(senderConfig.OAuthTenantId) ? "common" : senderConfig.OAuthTenantId.Trim();

            TokenExchangeResponse refreshed = await RefreshAccessTokenAsync(
                senderConfig.OAuthProvider,
                senderConfig.OAuthClientId.Trim(),
                clientSecret,
                tenant,
                refreshToken,
                cancellationToken).ConfigureAwait(false);

            if (!refreshed.Ok || string.IsNullOrWhiteSpace(refreshed.AccessToken))
            {
                return (false, string.Empty, refreshed.Error ?? "Impossible de renouveler automatiquement la session OAuth. Reconnectez le compte.");
            }

            // Met à jour la configuration en mémoire et notifie le coordinateur pour persister les jetons renouvelés.
            senderConfig.OAuthAccessTokenProtected = _secretProtector.Protect(refreshed.AccessToken);
            if (!string.IsNullOrWhiteSpace(refreshed.RefreshToken))
            {
                senderConfig.OAuthRefreshTokenProtected = _secretProtector.Protect(refreshed.RefreshToken);
            }
            senderConfig.OAuthTokenExpiresAt = DateTimeOffset.UtcNow.AddSeconds(Math.Max(60, refreshed.ExpiresInSeconds - 60));

            TokensRefreshed?.Invoke(this, senderConfig.Clone());
            return (true, refreshed.AccessToken, null);
        }
        finally
        {
            _refreshLock.Release();
        }
    }

    private static Dictionary<string, object?> BuildGraphMessagePayload(
        ExtractedEmailContent email,
        IReadOnlyList<string> recipients,
        IReadOnlyList<ExtractedAttachment> inlineList,
        string? subjectOverride = null,
        EmailDeliveryAnnotation? annotation = null)
    {
        List<object> toRecipients = recipients
            .Where(static r => !string.IsNullOrWhiteSpace(r))
            .Select(static r => (object)new Dictionary<string, object>
            {
                ["emailAddress"] = new Dictionary<string, string> { ["address"] = r.Trim() }
            })
            .ToList();

        Dictionary<string, object?> message = new()
        {
            ["subject"] = string.IsNullOrWhiteSpace(subjectOverride)
                ? ExtractedEmailComposer.BuildForwardedSubject(email.Subject)
                : subjectOverride.Trim(),
            ["body"] = new Dictionary<string, string>
            {
                ["contentType"] = "HTML",
                ["content"] = ExtractedEmailComposer.BuildForwardedHtmlBody(email, annotation)
            },
            ["toRecipients"] = toRecipients
        };

        if (!string.IsNullOrWhiteSpace(email.SenderEmail) && EmailAddressValidator.IsValidEmail(email.SenderEmail))
        {
            Dictionary<string, string> replyAddr = new() { ["address"] = email.SenderEmail.Trim() };
            if (!string.IsNullOrWhiteSpace(email.SenderName))
            {
                replyAddr["name"] = email.SenderName.Trim();
            }

            message["replyTo"] = new[]
            {
                new Dictionary<string, object> { ["emailAddress"] = replyAddr }
            };
        }

        if (inlineList.Count > 0)
        {
            List<object> attachments = new(inlineList.Count);
            foreach (ExtractedAttachment att in inlineList)
            {
                string mimeType = string.IsNullOrWhiteSpace(att.ContentType)
                    ? ExtractedEmailComposer.GuessMimeType(att.FileName)
                    : att.ContentType;
                attachments.Add(BuildGraphFileAttachmentObject(att, mimeType));
            }

            message["attachments"] = attachments;
        }

        return message;
    }

    private static Dictionary<string, object?> BuildGraphFileAttachmentObject(ExtractedAttachment att, string mimeType)
    {
        Dictionary<string, object?> obj = new()
        {
            ["@odata.type"] = "#microsoft.graph.fileAttachment",
            ["name"] = att.FileName,
            ["contentType"] = mimeType,
            ["contentBytes"] = Convert.ToBase64String(att.ContentBytes),
            ["isInline"] = att.IsInline && !string.IsNullOrWhiteSpace(att.ContentId)
        };

        if (att.IsInline && !string.IsNullOrWhiteSpace(att.ContentId))
        {
            obj["contentId"] = att.ContentId.Trim().Trim('<', '>');
        }

        return obj;
    }

    private static HttpRequestMessage CreateBearerJsonRequest(HttpMethod method, string url, string accessToken, object payload)
    {
        HttpRequestMessage request = new(method, url);
        request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", accessToken);
        string json = JsonSerializer.Serialize(payload);
        request.Content = new StringContent(json, Encoding.UTF8, "application/json");
        return request;
    }

    private static HttpListener CreateLoopbackListener(out string redirectUri)
    {
        int port = AllocateFreeLoopbackPort();
        HttpListener listener = new();

        // Préfère http://localhost:{port}/ (standard RFC 8252 recommandé par Microsoft Entra ID et Google Desktop, sans droits admin).
        string localhostPrefix = $"http://localhost:{port}/";
        try
        {
            listener.Prefixes.Add(localhostPrefix);
            listener.Start();
            redirectUri = localhostPrefix;
            return listener;
        }
        catch (HttpListenerException)
        {
            // Repli de secours sur 127.0.0.1 si localhost est bloqué par une stratégie locale.
            listener.Close();
            HttpListener fallbackListener = new();
            string ipPrefix = $"http://127.0.0.1:{port}/";
            fallbackListener.Prefixes.Add(ipPrefix);
            fallbackListener.Start();
            redirectUri = ipPrefix;
            return fallbackListener;
        }
    }

    private static int AllocateFreeLoopbackPort()
    {
        using TcpListener tcp = new(IPAddress.Loopback, 0);
        tcp.Start();
        int port = ((IPEndPoint)tcp.LocalEndpoint).Port;
        tcp.Stop();
        return port;
    }

    private static string BuildAuthorizeUrl(
        OAuthMailProvider provider,
        string clientId,
        string tenantId,
        string redirectUri,
        string codeChallenge,
        string state,
        string? loginHintEmail)
    {
        List<KeyValuePair<string, string>> query = new();

        if (provider == OAuthMailProvider.Microsoft)
        {
            string baseUrl = $"https://login.microsoftonline.com/{Uri.EscapeDataString(tenantId)}/oauth2/v2.0/authorize";
            query.Add(new("client_id", clientId));
            query.Add(new("response_type", "code"));
            query.Add(new("redirect_uri", redirectUri));
            query.Add(new("response_mode", "query"));
            query.Add(new("scope", MicrosoftScopes));
            query.Add(new("code_challenge", codeChallenge));
            query.Add(new("code_challenge_method", "S256"));
            query.Add(new("state", state));
            query.Add(new("prompt", "select_account"));
            if (!string.IsNullOrWhiteSpace(loginHintEmail))
            {
                query.Add(new("login_hint", loginHintEmail.Trim()));
            }

            return $"{baseUrl}?{BuildQueryString(query)}";
        }
        else
        {
            const string baseUrl = "https://accounts.google.com/o/oauth2/v2/auth";
            query.Add(new("client_id", clientId));
            query.Add(new("redirect_uri", redirectUri));
            query.Add(new("response_type", "code"));
            query.Add(new("scope", GoogleScopes));
            query.Add(new("access_type", "offline"));
            query.Add(new("prompt", "consent select_account"));
            query.Add(new("code_challenge", codeChallenge));
            query.Add(new("code_challenge_method", "S256"));
            query.Add(new("state", state));
            if (!string.IsNullOrWhiteSpace(loginHintEmail))
            {
                query.Add(new("login_hint", loginHintEmail.Trim()));
            }

            return $"{baseUrl}?{BuildQueryString(query)}";
        }
    }

    private static async Task<(string? Code, string? Error)> WaitForLoopbackCallbackAsync(
        HttpListener listener,
        string expectedState,
        CancellationToken cancellationToken)
    {
        using CancellationTokenRegistration cancelReg = cancellationToken.Register(() =>
        {
            try
            {
                if (listener.IsListening)
                {
                    listener.Stop();
                }
            }
            catch
            {
                // Ignore si déjà fermé.
            }
        });

        while (!cancellationToken.IsCancellationRequested)
        {
            HttpListenerContext context;
            try
            {
                context = await listener.GetContextAsync().ConfigureAwait(false);
            }
            catch (HttpListenerException) when (cancellationToken.IsCancellationRequested)
            {
                throw new OperationCanceledException(cancellationToken);
            }
            catch (ObjectDisposedException) when (cancellationToken.IsCancellationRequested)
            {
                throw new OperationCanceledException(cancellationToken);
            }

            string path = context.Request.Url?.AbsolutePath ?? "/";
            Dictionary<string, string> query = ParseQueryString(context.Request.Url?.Query);

            // Ignore les requêtes secondaires du navigateur (ex. /favicon.ico) sans fermer l'attente.
            if (!query.ContainsKey("code") && !query.ContainsKey("error"))
            {
                context.Response.StatusCode = string.Equals(path, "/favicon.ico", StringComparison.OrdinalIgnoreCase) ? 204 : 200;
                context.Response.Close();
                continue;
            }

            if (query.TryGetValue("error", out string? errorCode))
            {
                query.TryGetValue("error_description", out string? errorDesc);
                string friendlyError = string.Equals(errorCode, "access_denied", StringComparison.OrdinalIgnoreCase)
                    ? "Autorisation refusée ou annulée dans le navigateur."
                    : $"Erreur OAuth renvoyée par le fournisseur ({errorCode}) : {errorDesc ?? "vérifiez le Client ID et l'URI de redirection http://localhost."}";

                await WriteBrowserHtmlResponseAsync(context.Response, success: false, friendlyError).ConfigureAwait(false);
                return (null, friendlyError);
            }

            query.TryGetValue("state", out string? returnedState);
            if (!string.Equals(returnedState, expectedState, StringComparison.Ordinal))
            {
                const string stateError = "Vérification de sécurité OAuth (state) invalide. Recommencez la connexion.";
                await WriteBrowserHtmlResponseAsync(context.Response, success: false, stateError).ConfigureAwait(false);
                return (null, stateError);
            }

            string code = query["code"];
            await WriteBrowserHtmlResponseAsync(
                context.Response,
                success: true,
                "Connexion validée ! Vous pouvez fermer cet onglet et revenir dans Relais Outlook.").ConfigureAwait(false);

            return (code, null);
        }

        throw new OperationCanceledException(cancellationToken);
    }

    private static async Task WriteBrowserHtmlResponseAsync(HttpListenerResponse response, bool success, string message)
    {
        string accent = success ? "#16A34A" : "#DC2626";
        string title = success ? "Compte connecté — Relais Outlook" : "Connexion interrompue — Relais Outlook";
        string heading = success ? "Connexion réussie" : "Connexion non finalisée";
        string safeMsg = WebUtility.HtmlEncode(message);

        string html =
            $"<!DOCTYPE html><html lang=\"fr\"><head><meta charset=\"utf-8\"><title>{title}</title>" +
            "<style>body{font-family:'Segoe UI',Arial,sans-serif;background:#F8FAFC;color:#0F172A;display:flex;align-items:center;justify-content:center;min-height:100vh;margin:0;}" +
            $".card{{background:#FFFFFF;border:1px solid #E2E8F0;border-top:4px solid {accent};border-radius:12px;padding:28px 32px;max-width:460px;box-shadow:0 8px 24px rgba(15,23,42,.08);text-align:center;}}" +
            $"h1{{margin:0 0 10px 0;font-size:20px;color:{accent};}}p{{margin:0;font-size:14px;line-height:1.5;color:#334155;}}</style></head>" +
            $"<body><div class=\"card\"><h1>{heading}</h1><p>{safeMsg}</p></div></body></html>";

        byte[] buffer = Encoding.UTF8.GetBytes(html);
        response.StatusCode = 200;
        response.ContentType = "text/html; charset=utf-8";
        response.ContentLength64 = buffer.Length;
        await response.OutputStream.WriteAsync(buffer).ConfigureAwait(false);
        response.OutputStream.Close();
    }

    private async Task<TokenExchangeResponse> ExchangeAuthorizationCodeAsync(
        OAuthMailProvider provider,
        string clientId,
        string clientSecret,
        string tenantId,
        string authCode,
        string redirectUri,
        string codeVerifier,
        CancellationToken cancellationToken)
    {
        string tokenUrl = provider == OAuthMailProvider.Microsoft
            ? $"https://login.microsoftonline.com/{Uri.EscapeDataString(tenantId)}/oauth2/v2.0/token"
            : "https://oauth2.googleapis.com/token";

        List<KeyValuePair<string, string>> form = new()
        {
            new("client_id", clientId),
            new("grant_type", "authorization_code"),
            new("code", authCode),
            new("redirect_uri", redirectUri),
            new("code_verifier", codeVerifier)
        };

        if (provider == OAuthMailProvider.Microsoft)
        {
            form.Add(new("scope", MicrosoftScopes));
        }

        if (!string.IsNullOrWhiteSpace(clientSecret))
        {
            form.Add(new("client_secret", clientSecret));
        }

        return await SendTokenRequestAsync(provider, tokenUrl, form, cancellationToken).ConfigureAwait(false);
    }

    private async Task<TokenExchangeResponse> RefreshAccessTokenAsync(
        OAuthMailProvider provider,
        string clientId,
        string clientSecret,
        string tenantId,
        string refreshToken,
        CancellationToken cancellationToken)
    {
        string tokenUrl = provider == OAuthMailProvider.Microsoft
            ? $"https://login.microsoftonline.com/{Uri.EscapeDataString(tenantId)}/oauth2/v2.0/token"
            : "https://oauth2.googleapis.com/token";

        List<KeyValuePair<string, string>> form = new()
        {
            new("client_id", clientId),
            new("grant_type", "refresh_token"),
            new("refresh_token", refreshToken)
        };

        if (provider == OAuthMailProvider.Microsoft)
        {
            form.Add(new("scope", MicrosoftScopes));
        }

        if (!string.IsNullOrWhiteSpace(clientSecret))
        {
            form.Add(new("client_secret", clientSecret));
        }

        return await SendTokenRequestAsync(provider, tokenUrl, form, cancellationToken).ConfigureAwait(false);
    }

    private async Task<TokenExchangeResponse> SendTokenRequestAsync(
        OAuthMailProvider provider,
        string tokenUrl,
        List<KeyValuePair<string, string>> form,
        CancellationToken cancellationToken)
    {
        using HttpRequestMessage req = new(HttpMethod.Post, tokenUrl)
        {
            Content = new FormUrlEncodedContent(form)
        };

        using HttpResponseMessage resp = await _httpClient.SendAsync(req, cancellationToken).ConfigureAwait(false);
        string body = await resp.Content.ReadAsStringAsync(cancellationToken).ConfigureAwait(false);

        if (!resp.IsSuccessStatusCode)
        {
            return new TokenExchangeResponse
            {
                Ok = false,
                Error = FormatFriendlyOAuthTokenError(provider, resp.StatusCode, body)
            };
        }

        try
        {
            using JsonDocument doc = JsonDocument.Parse(body);
            JsonElement root = doc.RootElement;
            return new TokenExchangeResponse
            {
                Ok = true,
                AccessToken = root.TryGetProperty("access_token", out JsonElement at) ? at.GetString() ?? string.Empty : string.Empty,
                RefreshToken = root.TryGetProperty("refresh_token", out JsonElement rt) ? rt.GetString() ?? string.Empty : string.Empty,
                IdToken = root.TryGetProperty("id_token", out JsonElement idt) ? idt.GetString() ?? string.Empty : string.Empty,
                ExpiresInSeconds = root.TryGetProperty("expires_in", out JsonElement exp) && exp.TryGetInt32(out int secs) ? secs : 3600
            };
        }
        catch (Exception ex)
        {
            return new TokenExchangeResponse
            {
                Ok = false,
                Error = $"Réponse OAuth illisible : {ex.Message}"
            };
        }
    }

    private async Task<(string Email, string DisplayName)> ResolveConnectedUserIdentityAsync(
        OAuthMailProvider provider,
        string accessToken,
        string? idToken,
        string? fallbackHintEmail,
        CancellationToken cancellationToken)
    {
        string email = string.Empty;
        string displayName = string.Empty;

        try
        {
            string profileUrl = provider == OAuthMailProvider.Microsoft
                ? "https://graph.microsoft.com/v1.0/me?$select=displayName,mail,userPrincipalName"
                : "https://openidconnect.googleapis.com/v1/userinfo";

            using HttpRequestMessage req = new(HttpMethod.Get, profileUrl);
            req.Headers.Authorization = new AuthenticationHeaderValue("Bearer", accessToken);

            using HttpResponseMessage resp = await _httpClient.SendAsync(req, cancellationToken).ConfigureAwait(false);
            if (resp.IsSuccessStatusCode)
            {
                string json = await resp.Content.ReadAsStringAsync(cancellationToken).ConfigureAwait(false);
                using JsonDocument doc = JsonDocument.Parse(json);
                JsonElement root = doc.RootElement;

                if (provider == OAuthMailProvider.Microsoft)
                {
                    string mail = root.TryGetProperty("mail", out JsonElement m) ? m.GetString() ?? string.Empty : string.Empty;
                    string upn = root.TryGetProperty("userPrincipalName", out JsonElement u) ? u.GetString() ?? string.Empty : string.Empty;
                    email = EmailAddressValidator.IsValidEmail(mail) ? mail : upn;
                    displayName = root.TryGetProperty("displayName", out JsonElement dn) ? dn.GetString() ?? string.Empty : string.Empty;
                }
                else
                {
                    email = root.TryGetProperty("email", out JsonElement e) ? e.GetString() ?? string.Empty : string.Empty;
                    displayName = root.TryGetProperty("name", out JsonElement n) ? n.GetString() ?? string.Empty : string.Empty;
                }
            }
        }
        catch
        {
            // Continue avec le décodage du jeton id_token en secours.
        }

        // Secours fiable via les claims du JWT id_token s'il est présent.
        if (string.IsNullOrWhiteSpace(email) && !string.IsNullOrWhiteSpace(idToken))
        {
            (string jwtEmail, string jwtName) = TryReadIdentityFromIdToken(idToken);
            if (!string.IsNullOrWhiteSpace(jwtEmail))
            {
                email = jwtEmail;
            }
            if (string.IsNullOrWhiteSpace(displayName) && !string.IsNullOrWhiteSpace(jwtName))
            {
                displayName = jwtName;
            }
        }

        if (string.IsNullOrWhiteSpace(email) && !string.IsNullOrWhiteSpace(fallbackHintEmail)
            && EmailAddressValidator.IsValidEmail(fallbackHintEmail))
        {
            email = fallbackHintEmail.Trim();
        }

        return (email.Trim(), displayName.Trim());
    }

    private static (string Email, string Name) TryReadIdentityFromIdToken(string idToken)
    {
        try
        {
            string[] parts = idToken.Split('.');
            if (parts.Length < 2)
            {
                return (string.Empty, string.Empty);
            }

            string payload = parts[1].Replace('-', '+').Replace('_', '/');
            int mod = payload.Length % 4;
            if (mod > 0)
            {
                payload += new string('=', 4 - mod);
            }

            byte[] bytes = Convert.FromBase64String(payload);
            using JsonDocument doc = JsonDocument.Parse(bytes);
            JsonElement root = doc.RootElement;

            string email = string.Empty;
            if (root.TryGetProperty("email", out JsonElement e) && !string.IsNullOrWhiteSpace(e.GetString()))
            {
                email = e.GetString()!;
            }
            else if (root.TryGetProperty("preferred_username", out JsonElement pu) && !string.IsNullOrWhiteSpace(pu.GetString()))
            {
                email = pu.GetString()!;
            }

            string name = root.TryGetProperty("name", out JsonElement n) ? n.GetString() ?? string.Empty : string.Empty;
            return (email, name);
        }
        catch
        {
            return (string.Empty, string.Empty);
        }
    }

    private static string FormatFriendlyOAuthTokenError(OAuthMailProvider provider, HttpStatusCode statusCode, string body)
    {
        string errorCode = string.Empty;
        string errorDesc = string.Empty;

        try
        {
            using JsonDocument doc = JsonDocument.Parse(body);
            if (doc.RootElement.TryGetProperty("error", out JsonElement e))
            {
                errorCode = e.GetString() ?? string.Empty;
            }
            if (doc.RootElement.TryGetProperty("error_description", out JsonElement d))
            {
                errorDesc = d.GetString() ?? string.Empty;
            }
        }
        catch
        {
            errorDesc = body;
        }

        if (string.Equals(errorCode, "invalid_grant", StringComparison.OrdinalIgnoreCase))
        {
            return "La session OAuth a expiré ou a été révoquée. Cliquez sur « Connecter le compte dans le navigateur » pour la renouveler.";
        }

        if (string.Equals(errorCode, "invalid_client", StringComparison.OrdinalIgnoreCase)
            || string.Equals(errorCode, "unauthorized_client", StringComparison.OrdinalIgnoreCase))
        {
            return provider == OAuthMailProvider.Microsoft
                ? $"Client ID Microsoft invalide ou non configuré comme « Application mobile et de bureau » avec l'URI http://localhost ({errorDesc})."
                : $"Client ID ou Client Secret Google OAuth invalide ({errorDesc}). Vérifiez vos identifiants « Application de bureau » sur Google Cloud Console.";
        }

        string shortDesc = string.IsNullOrWhiteSpace(errorDesc) ? body : errorDesc;
        if (shortDesc.Length > 260)
        {
            shortDesc = shortDesc[..260] + "…";
        }

        return $"Erreur d'authentification OAuth ({(int)statusCode}) : {shortDesc}";
    }

    private static string FormatFriendlyApiError(OAuthMailProvider provider, HttpStatusCode statusCode, string body)
    {
        string apiCode = string.Empty;
        string apiMessage = string.Empty;

        try
        {
            using JsonDocument doc = JsonDocument.Parse(body);
            if (doc.RootElement.TryGetProperty("error", out JsonElement err))
            {
                if (err.ValueKind == JsonValueKind.Object)
                {
                    if (err.TryGetProperty("code", out JsonElement c))
                    {
                        apiCode = c.ToString();
                    }
                    if (err.TryGetProperty("message", out JsonElement m))
                    {
                        apiMessage = m.GetString() ?? string.Empty;
                    }
                }
                else
                {
                    apiMessage = err.ToString();
                }
            }
        }
        catch
        {
            apiMessage = body;
        }

        if (apiCode.Contains("MessageSizeExceeded", StringComparison.OrdinalIgnoreCase)
            || apiMessage.Contains("size", StringComparison.OrdinalIgnoreCase) && apiMessage.Contains("exceed", StringComparison.OrdinalIgnoreCase))
        {
            return "L'email dépasse la taille maximale autorisée par le serveur d'envoi (pièces jointes trop volumineuses).";
        }

        if (statusCode == HttpStatusCode.Unauthorized)
        {
            return $"Session OAuth expirée ou non autorisée (401). Reconnectez votre compte dans le navigateur. ({apiMessage})";
        }

        if (statusCode == HttpStatusCode.Forbidden)
        {
            return provider == OAuthMailProvider.Microsoft
                ? $"Autorisation d'envoi refusée par Microsoft Graph (403). Vérifiez la permission déléguée Mail.Send sur votre application Entra ID. ({apiMessage})"
                : $"Autorisation d'envoi refusée par Gmail API (403). Vérifiez que l'API Gmail est activée sur votre projet Google Cloud. ({apiMessage})";
        }

        if ((int)statusCode == 429)
        {
            return "Limite temporaire d'envoi atteinte chez le fournisseur (429). Réessayez dans quelques instants.";
        }

        string summary = string.IsNullOrWhiteSpace(apiMessage) ? body : apiMessage;
        if (summary.Length > 260)
        {
            summary = summary[..260] + "…";
        }

        string providerName = provider == OAuthMailProvider.Microsoft ? "Microsoft Graph" : "Gmail API";
        return $"Échec d'envoi {providerName} ({(int)statusCode}) : {summary}";
    }

    private static string GenerateRandomBase64Url(int byteCount)
    {
        byte[] bytes = RandomNumberGenerator.GetBytes(byteCount);
        return Rfc2822MimeBuilder.ToBase64Url(bytes);
    }

    private static string BuildQueryString(List<KeyValuePair<string, string>> parameters)
    {
        StringBuilder sb = new();
        for (int i = 0; i < parameters.Count; i++)
        {
            if (i > 0)
            {
                sb.Append('&');
            }

            sb.Append(Uri.EscapeDataString(parameters[i].Key));
            sb.Append('=');
            sb.Append(Uri.EscapeDataString(parameters[i].Value));
        }

        return sb.ToString();
    }

    private static Dictionary<string, string> ParseQueryString(string? query)
    {
        Dictionary<string, string> result = new(StringComparer.OrdinalIgnoreCase);
        if (string.IsNullOrWhiteSpace(query))
        {
            return result;
        }

        string trimmed = query.StartsWith('?') ? query[1..] : query;
        foreach (string pair in trimmed.Split('&', StringSplitOptions.RemoveEmptyEntries))
        {
            int eqIndex = pair.IndexOf('=');
            if (eqIndex < 0)
            {
                result[DecodeFormComponent(pair)] = string.Empty;
            }
            else
            {
                string key = DecodeFormComponent(pair[..eqIndex]);
                string value = DecodeFormComponent(pair[(eqIndex + 1)..]);
                result[key] = value;
            }
        }

        return result;
    }

    private static string DecodeFormComponent(string value)
    {
        return Uri.UnescapeDataString(value.Replace('+', ' '));
    }

    public void Dispose()
    {
        if (_disposed)
        {
            return;
        }

        _httpClient.Dispose();
        _refreshLock.Dispose();
        _disposed = true;
    }

    private sealed class TokenExchangeResponse
    {
        public bool Ok { get; init; }
        public string AccessToken { get; init; } = string.Empty;
        public string RefreshToken { get; init; } = string.Empty;
        public string IdToken { get; init; } = string.Empty;
        public int ExpiresInSeconds { get; init; } = 3600;
        public string? Error { get; init; }
    }
}

