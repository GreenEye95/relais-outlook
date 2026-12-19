@echo off
rem ===============================================================================
rem RELAIS OUTLOOK (.NET 9) — COMPILATION HORS-LIGNE ET PUBLICATION PORTABLE
rem Aucun package NuGet requis, aucun droit administrateur requis.
rem ===============================================================================
chcp 65001 >nul
setlocal

echo.
echo === [1/3] Compilation Release de la solution complete (0 NuGet) ===
dotnet build "%~dp0..\RelaisOutlook.sln" -c Release -p:TargetPlatformDisplayName="Windows 10.0"
if errorlevel 1 (
    echo [ERREUR] La compilation a echoue.
    pause
    exit /b 1
)

echo.
echo === [2/3] Execution de la suite de tests unitaires autonome ===
dotnet run --project "%~dp0..\tests\RelaisOutlook.Tests\RelaisOutlook.Tests.csproj" -c Release --no-build
if errorlevel 1 (
    echo [ERREUR] Un ou plusieurs tests unitaires ont echoue.
    pause
    exit /b 1
)

echo.
echo === [3/3] Publication portable Windows 10/11 (win-x64) ===
set "OUT_SELF=%~dp0..\publish\win-x64-self-contained"
set "OUT_FX=%~dp0..\publish\win-x64-portable"

echo Tentative de publication autonome (self-contained, mono-fichier)...
dotnet publish "%~dp0..\src\RelaisOutlook.Desktop\RelaisOutlook.Desktop.csproj" -c Release -r win-x64 --self-contained true -p:PublishSingleFile=true -p:TargetPlatformDisplayName="Windows 10.0" -o "%OUT_SELF%"
if errorlevel 1 (
    echo.
    echo [INFO] Le pack runtime self-contained n'est pas en cache hors-ligne.
    echo        Publication en mode portable leger (utilise le Runtime .NET 9 Windows Desktop installe)...
    dotnet publish "%~dp0..\src\RelaisOutlook.Desktop\RelaisOutlook.Desktop.csproj" -c Release -r win-x64 --self-contained false -p:TargetPlatformDisplayName="Windows 10.0" -o "%OUT_FX%"
    if errorlevel 1 (
        echo [ERREUR] Echec de la publication portable.
        pause
        exit /b 1
    )
    copy /y "%~dp0Installer-Sans-Admin.bat" "%OUT_FX%\Installer-Sans-Admin.bat" >nul
    copy /y "%~dp0Desinstaller-Sans-Admin.bat" "%OUT_FX%\Desinstaller-Sans-Admin.bat" >nul
    echo.
    echo [SUCCES] Package portable pret dans : %OUT_FX%
) else (
    copy /y "%~dp0Installer-Sans-Admin.bat" "%OUT_SELF%\Installer-Sans-Admin.bat" >nul
    copy /y "%~dp0Desinstaller-Sans-Admin.bat" "%OUT_SELF%\Desinstaller-Sans-Admin.bat" >nul
    echo.
    echo [SUCCES] Executable autonome mono-fichier pret dans : %OUT_SELF%
)

pause
endlocal
