@echo off
rem ===============================================================================
rem RELAIS OUTLOOK (.NET 9) — COMPILATION, TESTS ET PUBLICATION AUTONOME
rem Produit un package AUTONOME : l'utilisateur final n'a RIEN a installer
rem (ni Runtime .NET, ni droits administrateur).
rem Seul ce poste de build a besoin d'Internet UNE FOIS pour recuperer les runtime
rem packs officiels Microsoft (aucune bibliotheque tierce n'est ajoutee au code).
rem ===============================================================================
chcp 65001 >nul
setlocal

set "ROOT=%~dp0.."
set "DESKTOP_PROJ=%ROOT%\src\RelaisOutlook.Desktop\RelaisOutlook.Desktop.csproj"
set "OUT_SELF=%ROOT%\publish\win-x64-self-contained"
set "NUGET_ORG=https://api.nuget.org/v3/index.json"

echo.
echo === [1/4] Compilation Release de la solution complete ===
dotnet build "%ROOT%\RelaisOutlook.sln" -c Release -p:TargetPlatformDisplayName="Windows 10.0"
if errorlevel 1 goto :error_build

echo.
echo === [2/4] Execution de la suite de tests unitaires autonome ===
dotnet run --project "%ROOT%\tests\RelaisOutlook.Tests\RelaisOutlook.Tests.csproj" -c Release --no-build
if errorlevel 1 goto :error_tests

echo.
echo === [3/4] Recuperation des runtime packs .NET 9 officiels (win-x64) ===
rem Utilise le cache NuGet local s'il contient deja les packs, sinon nuget.org (Internet requis une seule fois).
dotnet restore "%DESKTOP_PROJ%" -r win-x64 -p:SelfContained=true -p:TargetPlatformDisplayName="Windows 10.0" --source "%NUGET_ORG%"
if errorlevel 1 goto :error_restore

echo.
echo === [4/4] Publication AUTONOME mono-fichier (runtime .NET embarque) ===
dotnet publish "%DESKTOP_PROJ%" -p:PublishProfile=Autonome-win-x64 -p:TargetPlatformDisplayName="Windows 10.0" --no-restore
if errorlevel 1 goto :error_publish

del /q "%OUT_SELF%\*.pdb" >nul 2>&1
copy /y "%~dp0Installer-Sans-Admin.bat" "%OUT_SELF%\Installer-Sans-Admin.bat" >nul
copy /y "%~dp0Desinstaller-Sans-Admin.bat" "%OUT_SELF%\Desinstaller-Sans-Admin.bat" >nul

echo.
echo [SUCCES] Package autonome pret dans : %OUT_SELF%
echo          Copiez ce dossier sur n'importe quel PC Windows 10/11 x64 :
echo          aucune installation de .NET ni droit administrateur n'est necessaire.
pause
endlocal
exit /b 0

:error_build
echo [ERREUR] La compilation a echoue.
goto :fail
:error_tests
echo [ERREUR] Un ou plusieurs tests unitaires ont echoue.
goto :fail
:error_restore
echo [ERREUR] Impossible de recuperer les runtime packs .NET 9.
echo          Connectez ce poste de build a Internet une fois puis relancez le script.
goto :fail
:error_publish
echo [ERREUR] Echec de la publication autonome.
goto :fail
:fail
pause
endlocal
exit /b 1
