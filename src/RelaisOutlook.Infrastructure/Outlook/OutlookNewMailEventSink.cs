// Importation des interfaces COM standard de connexion d'événements (.NET standard, zéro NuGet).
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
// Importation de l'attribut de plateforme Windows.
using System.Runtime.Versioning;

// Déclaration de l'espace de noms dédié à l'accès Outlook COM natif.
namespace RelaisOutlook.Infrastructure.Outlook;

/// <summary>
/// Contrat COM IDispatch correspondant exactement à l'interface Outlook ApplicationEvents_11 ({0006304E-0000-0000-C000-000000000046}).
/// Permet de recevoir l'événement natif NewMailEx (DispId 0x0000FAB5) sans importer la PIA Microsoft.Office.Interop.Outlook.
/// </summary>
[SupportedOSPlatform("windows")]
[ComVisible(true)]
[Guid("0006304E-0000-0000-C000-000000000046")]
[InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
public interface IOutlookApplicationEvents11Sink
{
    /// <summary>
    /// Méthode invoquée par Outlook dès qu'un ou plusieurs nouveaux messages arrivent dans la boîte.
    /// </summary>
    /// <param name="entryIdCollection">Liste d'EntryID MAPI séparés par des virgules.</param>
    [DispId(0x0000FAB5)]
    void NewMailEx(string entryIdCollection);
}

/// <summary>
/// Récepteur COM (Event Sink) qui s'abonne à Outlook.Application via IConnectionPointContainer / IConnectionPoint.
/// </summary>
[SupportedOSPlatform("windows")]
[ComVisible(true)]
[ClassInterface(ClassInterfaceType.None)]
public sealed class OutlookNewMailEventSink : IOutlookApplicationEvents11Sink, IDisposable
{
    // GUID officiel de l'interface sortante ApplicationEvents_11 d'Outlook.
    private static readonly Guid ApplicationEvents11Guid = new("0006304E-0000-0000-C000-000000000046");

    // Rappel C# exécuté lorsque Outlook signale de nouveaux identifiants EntryID.
    private readonly Action<string> _onNewMailExCallback;

    // Point de connexion COM actif auquel cet objet est abonné.
    private IConnectionPoint? _connectionPoint;

    // Jeton numérique (cookie) retourné par Advise() pour se désabonner proprement via Unadvise().
    private int _adviseCookie;

    // Indique si l'abonnement COM est actuellement actif.
    public bool IsConnected => _connectionPoint is not null && _adviseCookie != 0;

    /// <summary>
    /// Crée le récepteur COM avec le délégué de traitement des nouveaux EntryID.
    /// </summary>
    public OutlookNewMailEventSink(Action<string> onNewMailExCallback)
    {
        // Vérifie que le délégué n'est pas nul.
        _onNewMailExCallback = onNewMailExCallback ?? throw new ArgumentNullException(nameof(onNewMailExCallback));
    }

    /// <summary>
    /// Connecte ce récepteur à l'objet COM Outlook.Application sur le thread STA.
    /// </summary>
    /// <param name="outlookApplication">Instance COM Outlook.Application.</param>
    /// <returns>True si l'abonnement IConnectionPoint.Advise a réussi, sinon false.</returns>
    public bool TryAttach(object outlookApplication)
    {
        // Détache d'abord un éventuel ancien abonnement pour éviter les doublons.
        Detach();

        // Vérifie que l'objet COM expose IConnectionPointContainer.
        if (outlookApplication is not IConnectionPointContainer container)
        {
            // Impossible d'abonner NewMailEx sur cet objet.
            return false;
        }

        try
        {
            // Copie le GUID dans une variable locale pour le passage par référence.
            Guid interfaceGuid = ApplicationEvents11Guid;
            // Recherche le point de connexion correspondant à ApplicationEvents_11.
            container.FindConnectionPoint(ref interfaceGuid, out IConnectionPoint? point);

            // Vérifie qu'Outlook a bien retourné un point de connexion valide.
            if (point is null)
            {
                // Point de connexion indisponible.
                return false;
            }

            // Enregistre ce récepteur auprès d'Outlook et mémorise le jeton de désabonnement.
            point.Advise(this, out int cookie);
            // Stocke les références actives.
            _connectionPoint = point;
            _adviseCookie = cookie;
            // Confirme la connexion réussie.
            return true;
        }
        catch
        {
            // Nettoie en cas d'échec COM partiel.
            Detach();
            return false;
        }
    }

    /// <summary>
    /// Point d'entrée appelé directement par Outlook via COM IDispatch lors d'une réception d'email.
    /// </summary>
    public void NewMailEx(string entryIdCollection)
    {
        // Ignore les collections vides.
        if (string.IsNullOrWhiteSpace(entryIdCollection))
        {
            // Rien à traiter.
            return;
        }

        try
        {
            // Transmet immédiatement la liste d'EntryID au gestionnaire C#.
            _onNewMailExCallback(entryIdCollection);
        }
        catch
        {
            // Ne jamais laisser remonter une exception C# dans le runtime COM d'Outlook.
        }
    }

    /// <summary>
    /// Coupe proprement l'abonnement COM (Unadvise) et libère le point de connexion.
    /// </summary>
    public void Detach()
    {
        // Vérifie si un abonnement actif existe.
        if (_connectionPoint is not null && _adviseCookie != 0)
        {
            try
            {
                // Désabonne ce récepteur auprès d'Outlook.
                _connectionPoint.Unadvise(_adviseCookie);
            }
            catch
            {
                // Ignore si Outlook a déjà été fermé par l'utilisateur.
            }
        }

        // Libère le point de connexion COM.
        ComInteropHelper.SafeReleaseComObject(_connectionPoint);
        // Réinitialise les champs internes.
        _connectionPoint = null;
        _adviseCookie = 0;
    }

    /// <summary>
    /// Libère l'abonnement COM lors de la destruction de l'objet.
    /// </summary>
    public void Dispose()
    {
        // Coupe proprement la connexion COM.
        Detach();
    }
}
