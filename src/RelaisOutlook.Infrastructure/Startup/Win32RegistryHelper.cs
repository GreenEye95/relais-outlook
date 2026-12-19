// Importation des attributs d'interopérabilité native Win32 (inclus dans .NET standard, zéro NuGet).
using System.Runtime.InteropServices;
// Importation des attributs d'analyse multi-plateforme.
using System.Runtime.Versioning;
// Importation de l'encodage Unicode UTF-16 requis par les API Windows *W.
using System.Text;

// Déclaration de l'espace de noms dédié au démarrage utilisateur Windows sans droits administrateur.
namespace RelaisOutlook.Infrastructure.Startup;

/// <summary>
/// Encapsule les appels P/Invoke advapi32.dll sur la ruche HKEY_CURRENT_USER uniquement (zéro droit admin, zéro NuGet).
/// Permet au projet RelaisOutlook.Infrastructure de rester en cible pure cross-platform net9.0.
/// </summary>
[SupportedOSPlatform("windows")]
internal static class Win32RegistryHelper
{
    // Poignée constante Windows désignant la ruche de l'utilisateur courant (HKEY_CURRENT_USER = 0x80000001).
    private static readonly nint HkeyCurrentUser = unchecked((nint)0x80000001);

    // Droit d'accès lecture sur la clé utilisateur.
    private const uint KeyQueryValue = 0x0001;

    // Droit d'accès écriture de valeur sur la clé utilisateur.
    private const uint KeySetValue = 0x0002;

    // Type de valeur registre chaîne de caractères Unicode (REG_SZ).
    private const uint RegSz = 1;

    // Code retour Win32 indiquant un succès total (ERROR_SUCCESS).
    private const int ErrorSuccess = 0;

    // Code retour Win32 indiquant que la valeur demandée n'existe pas (ERROR_FILE_NOT_FOUND).
    private const int ErrorFileNotFound = 2;

    // Chemin relatif de la clé de démarrage automatique de la session utilisateur courante.
    private const string CurrentUserRunSubKey = @"Software\Microsoft\Windows\CurrentVersion\Run";

    // Déclaration P/Invoke native pour ouvrir une clé de registre existante sans élévation.
    [DllImport("advapi32.dll", CharSet = CharSet.Unicode, SetLastError = false)]
    private static extern int RegOpenKeyExW(
        nint hKey,
        string lpSubKey,
        uint ulOptions,
        uint samDesired,
        out nint phkResult);

    // Déclaration P/Invoke native pour écrire une chaîne REG_SZ dans la clé ouverte.
    [DllImport("advapi32.dll", CharSet = CharSet.Unicode, SetLastError = false)]
    private static extern int RegSetValueExW(
        nint hKey,
        string lpValueName,
        uint reserved,
        uint dwType,
        byte[] lpData,
        uint cbData);

    // Déclaration P/Invoke native pour supprimer une valeur nommée dans la clé ouverte.
    [DllImport("advapi32.dll", CharSet = CharSet.Unicode, SetLastError = false)]
    private static extern int RegDeleteValueW(nint hKey, string lpValueName);

    // Déclaration P/Invoke native pour vérifier l'existence d'une valeur dans la clé ouverte.
    [DllImport("advapi32.dll", CharSet = CharSet.Unicode, SetLastError = false)]
    private static extern int RegQueryValueExW(
        nint hKey,
        string lpValueName,
        nint lpReserved,
        out uint lpType,
        nint lpData,
        ref uint lpcbData);

    // Déclaration P/Invoke native pour fermer proprement la poignée de registre.
    [DllImport("advapi32.dll", SetLastError = false)]
    private static extern int RegCloseKey(nint hKey);

    /// <summary>
    /// Inscrit une commande de lancement dans HKCU\Software\Microsoft\Windows\CurrentVersion\Run.
    /// </summary>
    public static bool TrySetCurrentUserRunValue(string valueName, string commandLine, out string? errorMessage)
    {
        // Initialise le message d'erreur à null par défaut.
        errorMessage = null;

        // Ouvre la clé HKCU\...\Run avec le seul droit d'écriture de valeur utilisateur.
        int openResult = RegOpenKeyExW(HkeyCurrentUser, CurrentUserRunSubKey, 0, KeySetValue, out nint keyHandle);

        // Vérifie que l'ouverture a réussi (sinon probablement bloquée par GPO d'entreprise).
        if (openResult != ErrorSuccess)
        {
            // Retourne le code Win32 explicatif.
            errorMessage = $"Accès refusé à HKCU\\...\\Run (code Win32 {openResult}).";
            return false;
        }

        try
        {
            // Convertit la ligne de commande en octets UTF-16 terminés par le caractère nul '\0'.
            byte[] dataBytes = Encoding.Unicode.GetBytes(commandLine + '\0');

            // Écrit la valeur REG_SZ dans le registre utilisateur.
            int setResult = RegSetValueExW(keyHandle, valueName, 0, RegSz, dataBytes, (uint)dataBytes.Length);

            // Vérifie le succès de l'écriture.
            if (setResult != ErrorSuccess)
            {
                // Renseigne le code d'erreur Win32.
                errorMessage = $"Impossible d'écrire dans HKCU\\...\\Run (code Win32 {setResult}).";
                return false;
            }

            // Confirme l'enregistrement réussi.
            return true;
        }
        finally
        {
            // Ferme toujours la poignée de registre pour éviter toute fuite de handle.
            _ = RegCloseKey(keyHandle);
        }
    }

    /// <summary>
    /// Supprime une valeur nommée de HKCU\Software\Microsoft\Windows\CurrentVersion\Run.
    /// </summary>
    public static bool TryDeleteCurrentUserRunValue(string valueName, out string? errorMessage)
    {
        // Initialise le message d'erreur à null.
        errorMessage = null;

        // Ouvre la clé HKCU\...\Run en écriture.
        int openResult = RegOpenKeyExW(HkeyCurrentUser, CurrentUserRunSubKey, 0, KeySetValue, out nint keyHandle);

        // Si la clé n'est pas ouvrable, retourne l'erreur.
        if (openResult != ErrorSuccess)
        {
            // Enregistre le code retour Win32.
            errorMessage = $"Impossible d'ouvrir HKCU\\...\\Run (code Win32 {openResult}).";
            return false;
        }

        try
        {
            // Supprime la valeur nommée.
            int deleteResult = RegDeleteValueW(keyHandle, valueName);

            // Considère à la fois ERROR_SUCCESS et ERROR_FILE_NOT_FOUND comme un nettoyage réussi.
            if (deleteResult is ErrorSuccess or ErrorFileNotFound)
            {
                // Retourne succès.
                return true;
            }

            // Signale tout autre code d'erreur Win32.
            errorMessage = $"Impossible de supprimer la valeur registre (code Win32 {deleteResult}).";
            return false;
        }
        finally
        {
            // Ferme toujours la poignée ouverte.
            _ = RegCloseKey(keyHandle);
        }
    }

    /// <summary>
    /// Vérifie si une valeur nommée existe actuellement dans HKCU\Software\Microsoft\Windows\CurrentVersion\Run.
    /// </summary>
    public static bool HasCurrentUserRunValue(string valueName)
    {
        // Ouvre la clé HKCU\...\Run en lecture seule.
        int openResult = RegOpenKeyExW(HkeyCurrentUser, CurrentUserRunSubKey, 0, KeyQueryValue, out nint keyHandle);

        // Retourne faux si la clé ne peut pas être lue.
        if (openResult != ErrorSuccess)
        {
            // Aucune valeur détectée.
            return false;
        }

        try
        {
            // Prépare une taille nulle pour ne tester que la présence de la valeur.
            uint dataSize = 0;

            // Interroge le registre sans allouer de tampon de données.
            int queryResult = RegQueryValueExW(keyHandle, valueName, nint.Zero, out _, nint.Zero, ref dataSize);

            // Retourne vrai si la valeur existe (ERROR_SUCCESS).
            return queryResult == ErrorSuccess;
        }
        finally
        {
            // Ferme proprement la poignée ouverte.
            _ = RegCloseKey(keyHandle);
        }
    }
}
