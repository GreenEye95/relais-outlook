// Importation des types d'interopérabilité Win32 et d'encodage UTF-8 (zéro package NuGet).
using System.Runtime.InteropServices;
using System.Text;
// Importation du contrat de protection de secrets.
using RelaisOutlook.Application.Interfaces;

// Déclaration de l'espace de noms dédié à la sécurité locale sans droits administrateur.
namespace RelaisOutlook.Infrastructure.Security;

/// <summary>
/// Chiffre et déchiffre les mots de passe SMTP localement via Windows DPAPI (crypt32.dll)
/// au niveau de l'utilisateur Windows courant, sans aucun package NuGet ni droit administrateur.
/// </summary>
public sealed class WindowsDpapiSecretProtector : ISecretProtector
{
    private const string DpapiPrefix = "dpapi:";
    private const uint CryptProtectUiForbidden = 0x01;

    // Entropie applicative fixe renforçant l'isolation du chiffrement pour Relais Outlook.
    private static readonly byte[] ApplicationEntropy = Encoding.UTF8.GetBytes("RelaisOutlook.SmtpSecret.v1");

    /// <summary>
    /// Chiffre une chaîne en clair via DPAPI Windows (utilisateur courant) et retourne une chaîne Base64 préfixée.
    /// </summary>
    public string Protect(string plainText)
    {
        if (string.IsNullOrEmpty(plainText))
        {
            return string.Empty;
        }

        byte[] plainBytes = Encoding.UTF8.GetBytes(plainText);

        if (!OperatingSystem.IsWindows())
        {
            return $"b64:{Convert.ToBase64String(plainBytes)}";
        }

        byte[] cipherBytes = ProtectWithWindowsDpapi(plainBytes);
        return DpapiPrefix + Convert.ToBase64String(cipherBytes);
    }

    /// <summary>
    /// Déchiffre une chaîne précédemment protégée par <see cref="Protect"/>.
    /// </summary>
    public string Unprotect(string protectedText)
    {
        if (string.IsNullOrWhiteSpace(protectedText))
        {
            return string.Empty;
        }

        if (protectedText.StartsWith(DpapiPrefix, StringComparison.Ordinal))
        {
            if (!OperatingSystem.IsWindows())
            {
                return string.Empty;
            }

            try
            {
                byte[] cipherBytes = Convert.FromBase64String(protectedText[DpapiPrefix.Length..]);
                byte[] plainBytes = UnprotectWithWindowsDpapi(cipherBytes);
                return Encoding.UTF8.GetString(plainBytes);
            }
            catch
            {
                return string.Empty;
            }
        }

        if (protectedText.StartsWith("b64:", StringComparison.Ordinal))
        {
            try
            {
                return Encoding.UTF8.GetString(Convert.FromBase64String(protectedText[4..]));
            }
            catch
            {
                return string.Empty;
            }
        }

        return protectedText;
    }

    private static byte[] ProtectWithWindowsDpapi(byte[] plainBytes)
    {
        DataBlob inBlob = CreateBlob(plainBytes);
        DataBlob entropyBlob = CreateBlob(ApplicationEntropy);
        DataBlob outBlob = default;

        try
        {
            bool ok = CryptProtectData(
                ref inBlob,
                "RelaisOutlook",
                ref entropyBlob,
                nint.Zero,
                nint.Zero,
                CryptProtectUiForbidden,
                out outBlob);

            if (!ok || outBlob.DataPointer == nint.Zero || outBlob.Size <= 0)
            {
                throw new InvalidOperationException($"Échec du chiffrement Windows DPAPI (code {Marshal.GetLastWin32Error()}).");
            }

            byte[] result = new byte[outBlob.Size];
            Marshal.Copy(outBlob.DataPointer, result, 0, outBlob.Size);
            return result;
        }
        finally
        {
            FreeHGlobalBlob(ref inBlob);
            FreeHGlobalBlob(ref entropyBlob);
            if (outBlob.DataPointer != nint.Zero)
            {
                _ = LocalFree(outBlob.DataPointer);
            }
        }
    }

    private static byte[] UnprotectWithWindowsDpapi(byte[] cipherBytes)
    {
        DataBlob inBlob = CreateBlob(cipherBytes);
        DataBlob entropyBlob = CreateBlob(ApplicationEntropy);
        DataBlob outBlob = default;

        try
        {
            bool ok = CryptUnprotectData(
                ref inBlob,
                nint.Zero,
                ref entropyBlob,
                nint.Zero,
                nint.Zero,
                CryptProtectUiForbidden,
                out outBlob);

            if (!ok || outBlob.DataPointer == nint.Zero || outBlob.Size < 0)
            {
                throw new InvalidOperationException($"Échec du déchiffrement Windows DPAPI (code {Marshal.GetLastWin32Error()}).");
            }

            byte[] result = new byte[outBlob.Size];
            if (outBlob.Size > 0)
            {
                Marshal.Copy(outBlob.DataPointer, result, 0, outBlob.Size);
            }
            return result;
        }
        finally
        {
            FreeHGlobalBlob(ref inBlob);
            FreeHGlobalBlob(ref entropyBlob);
            if (outBlob.DataPointer != nint.Zero)
            {
                _ = LocalFree(outBlob.DataPointer);
            }
        }
    }

    private static DataBlob CreateBlob(byte[] bytes)
    {
        nint ptr = Marshal.AllocHGlobal(bytes.Length);
        Marshal.Copy(bytes, 0, ptr, bytes.Length);
        return new DataBlob { Size = bytes.Length, DataPointer = ptr };
    }

    private static void FreeHGlobalBlob(ref DataBlob blob)
    {
        if (blob.DataPointer != nint.Zero)
        {
            Marshal.FreeHGlobal(blob.DataPointer);
            blob.DataPointer = nint.Zero;
            blob.Size = 0;
        }
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct DataBlob
    {
        public int Size;
        public nint DataPointer;
    }

    [DllImport("crypt32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool CryptProtectData(
        ref DataBlob pDataIn,
        string? szDataDescr,
        ref DataBlob pOptionalEntropy,
        nint pvReserved,
        nint pPromptStruct,
        uint dwFlags,
        out DataBlob pDataOut);

    [DllImport("crypt32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool CryptUnprotectData(
        ref DataBlob pDataIn,
        nint ppszDataDescr,
        ref DataBlob pOptionalEntropy,
        nint pvReserved,
        nint pPromptStruct,
        uint dwFlags,
        out DataBlob pDataOut);

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern nint LocalFree(nint hMem);
}

