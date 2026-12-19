// Importation des outils natifs de compression ZIP intégrés à .NET (zéro NuGet).
using System.IO.Compression;
// Importation de l'encodage UTF-8 et de StringBuilder.
using System.Text;
// Importation des interfaces et modèles de la couche Application.
using RelaisOutlook.Application.Interfaces;
using RelaisOutlook.Application.Models;
// Importation des constantes et entités du domaine.
using RelaisOutlook.Domain.Constants;
using RelaisOutlook.Domain.Entities;

// Déclaration de l'espace de noms dédié à l'export de scripts et d'archives ZIP.
namespace RelaisOutlook.Infrastructure.Export;

/// <summary>
/// Génère les scripts PowerShell autonomes, les scripts batch d'installation utilisateur sans droits admin,
/// et les archives .zip standards via System.IO.Compression (100 % natif .NET, zéro dépendance externe).
/// </summary>
public sealed class PowerShellAndZipExportService : IScriptExportService
{
    /// <summary>
    /// Échappe une chaîne pour l'insérer en toute sécurité dans un littéral PowerShell entre apostrophes simples.
    /// </summary>
    private static string EscapePowerShellSingleQuoted(string value)
    {
        // Double les apostrophes simples et retire les retours à la ligne pour prévenir toute injection.
        return value.Replace("'", "''", StringComparison.Ordinal)
            .Replace("\r", string.Empty, StringComparison.Ordinal)
            .Replace("\n", string.Empty, StringComparison.Ordinal);
    }

    /// <summary>
    /// Génère le script PowerShell autonome Windows 10/11 pré-rempli avec les destinataires, règles et fichiers .pst.
    /// </summary>
    public string GenerateStandalonePowerShellScript(
        IReadOnlyList<RecipientConfig> recipients,
        ForwardingRules rules,
        IReadOnlyList<PstArchiveFile> pstFiles)
    {
        // Extrait les adresses actives et les formate en littéraux PowerShell sécurisés.
        List<string> activeEmails = recipients
            .Where(static r => r.Enabled)
            .Select(static r => r.Email.Trim())
            .Where(static email => !string.IsNullOrWhiteSpace(email))
            .ToList();

        // Construit la liste PowerShell des destinataires (tableau vide si aucun destinataire actif n'est configuré).
        string targetList = activeEmails.Count > 0
            ? string.Join(", ", activeEmails.Select(static e => $"'{EscapePowerShellSingleQuoted(e)}'"))
            : string.Empty;

        // Formate les domaines exclus en minuscules.
        string excludedDomainsLiteral = rules.ExcludedDomains.Count > 0
            ? string.Join(", ", rules.ExcludedDomains.Select(static d => $"'{EscapePowerShellSingleQuoted(d.ToLowerInvariant())}'"))
            : string.Empty;

        // Formate la liste des fichiers .pst externes suivis.
        string pstPathsLiteral = pstFiles.Count > 0
            ? string.Join(", ", pstFiles.Select(static p => $"'{EscapePowerShellSingleQuoted(p.FilePath)}'"))
            : string.Empty;

        // Borne l'intervalle de veille selon les constantes du domaine.
        int interval = ForwardingRules.ClampPollingInterval(rules.PollingIntervalSec);

        // Convertit les booléens C# en littéraux PowerShell ($true / $false).
        string psMarkAsRead = rules.MarkAsRead ? "$true" : "$false";
        string psClass43 = rules.OnlyStandardMailClass43 ? "$true" : "$false";
        string psSkipDup = rules.SkipAlreadyForwarded ? "$true" : "$false";
        string psStartup = rules.LaunchAtStartup ? "$true" : "$false";

        // Retourne le script PowerShell complet prêt à exécuter sur Windows 10 et Windows 11 sans droits administrateur.
        return $@"<#
===============================================================================
  RELAIS OUTLOOK — SCRIPT AUTONOME WINDOWS 10 & WINDOWS 11 (SANS DROITS ADMIN)
  Fonctionnalités :
    1. Démarrage automatique utilisateur (dossier Startup ou HKCU Run, sans admin)
    2. Scan complet des boîtes Outlook MAPI sur la machine
    3. Montage et scan récursif des anciens fichiers d'archives .pst + redirection
    4. Écoute temps réel NewMailEx et transfert automatique
===============================================================================
#>

#Requires -Version 5.1
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

# -----------------------------------------------------------------------------
# 1. PARAMÉTRAGE DES DESTINATAIRES, ARCHIVES .PST ET OPTIONS WINDOWS
# -----------------------------------------------------------------------------
$AdressesDestinataires = @({targetList})
$MarquerCommeLu = {psMarkAsRead}
$UniquementClasse43 = {psClass43}
$IgnorerDejaTransferes = {psSkipDup}
$DemarrerAvecWindows = {psStartup}
$IntervalleVeilleSecondes = {interval}
$DomainesExclus = @({excludedDomainsLiteral})
$FichiersPstExternes = @({pstPathsLiteral})

Write-Host """"
Write-Host ""=== Relais Outlook (Windows 10 / Windows 11 — Sans droits admin) ==="" -ForegroundColor Cyan
Write-Host ""Destinataires actifs : $($AdressesDestinataires -join ', ')""

# -----------------------------------------------------------------------------
# 2. DÉMARRAGE AUTOMATIQUE UTILISATEUR (SANS DROITS ADMINISTRATEUR)
# -----------------------------------------------------------------------------
$DossierStartup = [Environment]::GetFolderPath('Startup')
$LanceurStartup = Join-Path $DossierStartup ""RelaisOutlook-Script-Startup.cmd""
if ($DemarrerAvecWindows -and $PSCommandPath) {{
    $contenuCmd = ""@echo off`r`nstart `""`"" powershell.exe -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -STA -File `""$PSCommandPath`""""
    Set-Content -LiteralPath $LanceurStartup -Value $contenuCmd -Encoding ASCII
    Write-Host ""[Windows] Démarrage automatique utilisateur activé (dossier Startup, sans droits admin)."" -ForegroundColor Green
}} elseif (-not $DemarrerAvecWindows -and (Test-Path -LiteralPath $LanceurStartup)) {{
    Remove-Item -LiteralPath $LanceurStartup -Force -ErrorAction SilentlyContinue
}}

# -----------------------------------------------------------------------------
# 3. CONNEXION À OUTLOOK LOCAL (COM / MAPI)
# -----------------------------------------------------------------------------
try {{
    $outlook = New-Object -ComObject Outlook.Application
    $mapi = $outlook.GetNamespace(""MAPI"")
}} catch {{
    Write-Error ""Impossible d'initialiser Outlook COM. Vérifiez qu'Outlook classique (bureau) est installé.""
    exit 1
}}

Get-EventSubscriber -SourceIdentifier ""OnNewMail"" -ErrorAction SilentlyContinue | Unregister-Event

# -----------------------------------------------------------------------------
# 4. MONTAGE DES ANCIENS FICHIERS D'ARCHIVES .PST
# -----------------------------------------------------------------------------
$cheminsDejaMontes = @()
foreach ($s in $mapi.Stores) {{
    if ($s.FilePath) {{ $cheminsDejaMontes += $s.FilePath.ToLower() }}
}}

foreach ($pstPath in $FichiersPstExternes) {{
    if ($pstPath -and (Test-Path -LiteralPath $pstPath)) {{
        if ($cheminsDejaMontes -notcontains $pstPath.ToLower()) {{
            try {{
                Write-Host ""Montage de l'archive PST : $pstPath"" -ForegroundColor Yellow
                $mapi.AddStore($pstPath)
            }} catch {{
                Write-Warning ""Impossible de monter '$pstPath' : $($_.Exception.Message)""
            }}
        }}
    }}
}}

function Get-AllSubFolders($parentFolder) {{
    $liste = @()
    foreach ($sub in $parentFolder.Folders) {{
        $liste += $sub
        if ($sub.Folders.Count -gt 0) {{
            $liste += Get-AllSubFolders $sub
        }}
    }}
    return $liste
}}

# -----------------------------------------------------------------------------
# 5. SCAN DES BOÎTES, ARCHIVES EN LIGNE ET FICHIERS .PST
# -----------------------------------------------------------------------------
$dossiersArchives = @()
foreach ($store in $mapi.Stores) {{
    $root = $null
    try {{ $root = $store.GetRootFolder() }} catch {{}}
    $estPst = ([string]$store.FilePath -like ""*.pst"")
    $estArchiveStore = $estPst -or ([string]$store.DisplayName -match ""(?i)archive"")
    if ($null -ne $root) {{
        foreach ($folder in (Get-AllSubFolders $root)) {{
            if ($estArchiveStore -or ($folder.Name -match ""(?i)archive|ancien|historique"")) {{
                $dossiersArchives += $folder
            }}
        }}
    }}
}}

$emailsArchives = @()
foreach ($dossier in $dossiersArchives) {{
    foreach ($item in $dossier.Items) {{
        try {{
            if (-not $UniquementClasse43 -or $item.Class -eq 43) {{
                $dejaTransfere = $IgnorerDejaTransferes -and ([string]$item.Categories -match ""{OutlookConstants.ForwardedCategoryTag}"")
                if (-not $dejaTransfere) {{ $emailsArchives += $item }}
            }}
        }} catch {{}}
    }}
}}

if ($emailsArchives.Count -gt 0) {{
    $reponse = Read-Host ""Voulez-vous rediriger ces $($emailsArchives.Count) emails d'archives/PST ? (O/N)""
    if ($reponse -match ""^(O|o|Y|y)$"") {{
        foreach ($mail in $emailsArchives) {{
            try {{
                $expediteur = [string]$mail.SenderEmailAddress
                $exclu = $false
                foreach ($dom in $DomainesExclus) {{
                    if ($dom -and $expediteur.ToLower().EndsWith(""@"" + $dom)) {{ $exclu = $true }}
                }}
                if ($exclu) {{ continue }}

                $transfert = $mail.Forward()
                foreach ($cible in $AdressesDestinataires) {{ $transfert.Recipients.Add($cible) | Out-Null }}
                $transfert.Send()
                if ($MarquerCommeLu) {{ $mail.UnRead = $false }}
                if ($IgnorerDejaTransferes) {{
                    $mail.Categories = if ($mail.Categories) {{ ""$($mail.Categories), {OutlookConstants.ForwardedCategoryTag}"" }} else {{ ""{OutlookConstants.ForwardedCategoryTag}"" }}
                    $mail.Save()
                }}
            }} catch {{}}
        }}
    }}
}}

# -----------------------------------------------------------------------------
# 6. ÉCOUTE TEMPS RÉEL DES RÉCEPTIONS (NewMailEx)
# -----------------------------------------------------------------------------
$action = {{
    $adressesDestinataires = @({targetList})
    $marquerCommeLu = {psMarkAsRead}
    $uniquementClasse43 = {psClass43}
    $domainesExclus = @({excludedDomainsLiteral})
    $ids = $EventArgs[0] -split "",""
    $ns = $EventSubscriber.SourceObject.GetNamespace(""MAPI"")

    foreach ($id in $ids) {{
        try {{
            $mail = $ns.GetItemFromID($id.Trim())
            if (-not $uniquementClasse43 -or $mail.Class -eq 43) {{
                $expediteur = [string]$mail.SenderEmailAddress
                $exclu = $false
                foreach ($dom in $domainesExclus) {{
                    if ($dom -and $expediteur.ToLower().EndsWith(""@"" + $dom)) {{ $exclu = $true }}
                }}
                if ($exclu) {{ continue }}

                $transfert = $mail.Forward()
                foreach ($cible in $adressesDestinataires) {{ $transfert.Recipients.Add($cible) | Out-Null }}
                $transfert.Send()
                if ($marquerCommeLu) {{ $mail.UnRead = $false }}
            }}
        }} catch {{}}
    }}
}}

Register-ObjectEvent -InputObject $outlook -EventName ""NewMailEx"" -SourceIdentifier ""OnNewMail"" -Action $action | Out-Null
Write-Host ""Écoute active sur Outlook. Appuyez sur Ctrl+C pour arrêter proprement."" -ForegroundColor Green

try {{
    while ($true) {{ Start-Sleep -Seconds $IntervalleVeilleSecondes }}
}} finally {{
    Unregister-Event -SourceIdentifier ""OnNewMail"" -ErrorAction SilentlyContinue
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($outlook) | Out-Null
    [System.GC]::Collect()
}}
";
    }

    /// <summary>
    /// Génère le script PowerShell du pont HTTP local sur 127.0.0.1 sans droits administrateur.
    /// </summary>
    public string GenerateLocalAgentPowerShellScript(int port)
    {
        // Sécurise le numéro de port dans la plage des ports non privilégiés.
        int safePort = port is >= 1024 and <= 65535 ? port : OutlookConstants.DefaultLocalAgentPort;

        // Retourne le script PowerShell complet du pont HTTP local.
        return $@"<#
===============================================================================
  RELAIS OUTLOOK — AGENT PONT LOCAL WINDOWS 10 & WINDOWS 11 (SANS DROITS ADMIN)
  API locale sur http://127.0.0.1:{safePort}/
===============================================================================
#>
param([int]$Port = {safePort})

#Requires -Version 5.1
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

$prefix = ""http://127.0.0.1:$Port/""
$listener = New-Object System.Net.HttpListener
$listener.Prefixes.Add($prefix)

try {{
    $outlook = New-Object -ComObject Outlook.Application
    $mapi = $outlook.GetNamespace(""MAPI"")
}} catch {{
    Write-Error ""Outlook Desktop (COM) introuvable sur cette machine Windows.""
    exit 1
}}

function Send-JsonResponse($context, $data, [int]$statusCode = 200) {{
    $json = $data | ConvertTo-Json -Depth 6 -Compress
    $bytes = [System.Text.Encoding]::UTF8.GetBytes($json)
    $context.Response.StatusCode = $statusCode
    $context.Response.ContentType = ""application/json; charset=utf-8""
    $context.Response.ContentLength64 = $bytes.Length
    $context.Response.OutputStream.Write($bytes, 0, $bytes.Length)
    $context.Response.Close()
}}

$listener.Start()
Write-Host ""Agent local Relais Outlook actif sur $prefix"" -ForegroundColor Green

try {{
    while ($listener.IsListening) {{
        $context = $listener.GetContext()
        if ($context.Request.Url.AbsolutePath -eq ""/api/status"") {{
            Send-JsonResponse $context @{{
                platformLabel = [System.Environment]::OSVersion.VersionString
                outlookVersion = ""Outlook Desktop $($outlook.Version)""
                mapiProfile = [string]$mapi.CurrentProfileName
                powershellVersion = $PSVersionTable.PSVersion.ToString()
                comAvailable = $true
                mode = ""local_agent""
                agentUrl = $prefix.TrimEnd(""/"")
            }}
        }} else {{
            Send-JsonResponse $context @{{ error = ""Utilisez l'application native .NET RelaisOutlook.exe pour toutes les opérations MAPI."" }} 404
        }}
    }}
}} finally {{
    $listener.Stop()
    $listener.Close()
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($outlook) | Out-Null
    [System.GC]::Collect()
}}
";
    }

    /// <summary>
    /// Génère le lanceur batch (.bat) démarrant l'application ou le pont local sans droits administrateur.
    /// </summary>
    public string GenerateWindowsBatchLauncher(int port)
    {
        // Sécurise le port.
        int safePort = port is >= 1024 and <= 65535 ? port : OutlookConstants.DefaultLocalAgentPort;

        // Retourne le fichier batch UTF-8 propre.
        return $$"""
@echo off
chcp 65001 >nul
title Relais Outlook - Lanceur Portable Windows 10/11 (Sans droits admin)
echo ===============================================================
echo   Relais Outlook (.NET Natif - Zero dependance - Sans admin)
echo ===============================================================
if exist "%~dp0RelaisOutlook.exe" (
    start "" "%~dp0RelaisOutlook.exe"
    exit /b 0
)
echo Lancement du pont PowerShell de secours sur le port {{safePort}}...
powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -File "%~dp0Relais-Outlook-Agent.ps1" -Port {{safePort}}
pause
""";
    }

    /// <summary>
    /// Génère le script batch (.bat) activant le démarrage automatique dans le dossier Startup utilisateur (zéro admin).
    /// </summary>
    public string GenerateNonAdminStartupInstallBat(bool minimized, string executableRelativePath)
    {
        // Ajoute l'argument --hidden si le démarrage discret dans le System Tray est activé.
        string arg = minimized ? $" {OutlookConstants.HiddenLaunchArgument}" : string.Empty;

        // Retourne un script batch 100 % espace utilisateur sans regedit obligatoire ni élévation UAC.
        return $$"""
@echo off
chcp 65001 >nul
echo Activation du demarrage automatique utilisateur de Relais Outlook (SANS droits admin)...
set "STARTUP_DIR=%APPDATA%\Microsoft\Windows\Start Menu\Programs\Startup"
set "LAUNCHER=%STARTUP_DIR%\RelaisOutlook-Startup.cmd"
(
    echo @echo off
    echo start "" "%~dp0{{executableRelativePath}}"{{arg}}
) > "%LAUNCHER%"
echo Termine. Lanceur cree dans : %LAUNCHER%
echo Aucun droit administrateur n'a ete demande.
pause
""";
    }

    /// <summary>
    /// Génère le script batch (.bat) supprimant proprement le démarrage utilisateur (Startup + HKCU Run).
    /// </summary>
    public string GenerateNonAdminStartupUninstallBat()
    {
        // Nettoie le dossier Startup utilisateur et, si accessible, l'entrée HKCU\Run.
        return $@"@echo off
chcp 65001 >nul
echo Suppression du demarrage automatique utilisateur de Relais Outlook...
set ""LAUNCHER=%APPDATA%\Microsoft\Windows\Start Menu\Programs\Startup\RelaisOutlook-Startup.cmd""
if exist ""%LAUNCHER%"" del /f /q ""%LAUNCHER%""
reg delete ""HKCU\Software\Microsoft\Windows\CurrentVersion\Run"" /v ""{OutlookConstants.StartupEntryName}"" /f >nul 2>&1
echo Termine. Relais Outlook ne se lancera plus automatiquement au demarrage.
pause
";
    }

    /// <summary>
    /// Construit le bundle complet des scripts Windows 10/11 prêts à être exportés dans un fichier .zip.
    /// </summary>
    public IReadOnlyList<ExportBundleEntry> BuildWindowsAgentBundle(
        IReadOnlyList<RecipientConfig> recipients,
        ForwardingRules rules,
        IReadOnlyList<PstArchiveFile> pstFiles,
        int port)
    {
        // Assemble tous les fichiers utiles du pack Windows 10/11 sans droits administrateur.
        return new List<ExportBundleEntry>
        {
            new() { RelativePath = "Relais-Outlook-Autonome.ps1", Content = GenerateStandalonePowerShellScript(recipients, rules, pstFiles) },
            new() { RelativePath = "Relais-Outlook-Agent.ps1", Content = GenerateLocalAgentPowerShellScript(port) },
            new() { RelativePath = "Lancer-Relais-Outlook.bat", Content = GenerateWindowsBatchLauncher(port) },
            new() { RelativePath = "Activer-Demarrage-Windows.bat", Content = GenerateNonAdminStartupInstallBat(rules.StartMinimizedToTray, "RelaisOutlook.exe") },
            new() { RelativePath = "Desactiver-Demarrage-Windows.bat", Content = GenerateNonAdminStartupUninstallBat() },
            new()
            {
                RelativePath = "LISEZMOI.txt",
                Content = @"RELAIS OUTLOOK (.NET 9 NATIF) — GUIDE WINDOWS 10 & WINDOWS 11 (SANS DROITS ADMIN)
=================================================================================

1. Application native : lancez directement RelaisOutlook.exe (aucun droit admin, aucune bibliothèque externe).
2. Démarrage automatique utilisateur : double-cliquez sur Activer-Demarrage-Windows.bat
   (crée un lanceur dans %APPDATA%\Microsoft\Windows\Start Menu\Programs\Startup, 0 droit admin requis).
3. Anciens fichiers .pst : ajoutez vos fichiers .pst dans l'onglet Archives & PST ;
   Relais Outlook les monte via MAPI AddStore(), scanne récursivement les sous-dossiers
   et propose leur redirection vers vos adresses configurées.
"
            }
        };
    }

    /// <summary>
    /// Construit le pack de déploiement portable .NET sans droits administrateur.
    /// </summary>
    public IReadOnlyList<ExportBundleEntry> BuildPortableDeploymentBundle(
        IReadOnlyList<RecipientConfig> recipients,
        ForwardingRules rules,
        IReadOnlyList<PstArchiveFile> pstFiles)
    {
        // Réutilise les scripts sans admin et ajoute un script d'installation utilisateur dans %LOCALAPPDATA%\RelaisOutlook.
        return new List<ExportBundleEntry>
        {
            new() { RelativePath = "Activer-Demarrage-Windows.bat", Content = GenerateNonAdminStartupInstallBat(rules.StartMinimizedToTray, "RelaisOutlook.exe") },
            new() { RelativePath = "Desactiver-Demarrage-Windows.bat", Content = GenerateNonAdminStartupUninstallBat() },
            new() { RelativePath = "Relais-Outlook-Autonome.ps1", Content = GenerateStandalonePowerShellScript(recipients, rules, pstFiles) },
            new()
            {
                RelativePath = "INSTALLATION-SANS-ADMIN.txt",
                Content = @"DEPLOIEMENT PORTABLE RELAIS OUTLOOK (.NET 9 - ZERO NUGET - ZERO DROIT ADMIN)
=============================================================================

- Copiez le dossier contenant RelaisOutlook.exe dans %LOCALAPPDATA%\RelaisOutlook (ou tout dossier utilisateur).
- Double-cliquez sur RelaisOutlook.exe : aucun UAC, aucune installation système, aucune dépendance externe.
- Pour le lancement automatique à l'ouverture de session Windows 10/11, utilisez le bouton intégré
  dans l'onglet Redirections & Règles (ou exécutez Activer-Demarrage-Windows.bat).
"
            }
        };
    }

    /// <summary>
    /// Compresse une liste de fichiers texte UTF-8 en archive .zip standard grâce à System.IO.Compression (.NET natif).
    /// </summary>
    public byte[] CreateZipArchiveBytes(IReadOnlyList<ExportBundleEntry> entries)
    {
        // Clause de garde vérifiant que la collection n'est pas nulle.
        ArgumentNullException.ThrowIfNull(entries);

        // Utilise un flux mémoire pour générer l'archive complète sans fichier temporaire disque.
        using MemoryStream memoryStream = new();

        // Crée l'archive ZIP en mode création tout en laissant le flux ouvert pour lecture finale.
        using (ZipArchive archive = new(memoryStream, ZipArchiveMode.Create, leaveOpen: true, entryNameEncoding: Encoding.UTF8))
        {
            // Ajoute chaque fichier fourni comme entrée compressée de l'archive.
            foreach (ExportBundleEntry entry in entries)
            {
                // Crée l'entrée ZIP avec compression optimale standard.
                ZipArchiveEntry zipEntry = archive.CreateEntry(entry.RelativePath, CompressionLevel.Optimal);
                // Ouvre le flux d'écriture de l'entrée.
                using Stream entryStream = zipEntry.Open();
                // Écrit le contenu encodé en UTF-8 sans BOM inutile.
                byte[] utf8Bytes = Encoding.UTF8.GetBytes(entry.Content);
                entryStream.Write(utf8Bytes, 0, utf8Bytes.Length);
            }
        }

        // Retourne le tableau d'octets complet du fichier .zip prêt à être enregistré sur disque.
        return memoryStream.ToArray();
    }
}
