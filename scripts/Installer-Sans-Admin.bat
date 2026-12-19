@echo off
rem ===============================================================================
rem RELAIS OUTLOOK — INSTALLATION UTILISATEUR WINDOWS 10 & WINDOWS 11
rem GARANTIE : ZERO DROIT ADMINISTRATEUR REQUIS, ZERO ELEVATION UAC
rem Installe uniquement dans %LOCALAPPDATA%\RelaisOutlook
rem ===============================================================================
chcp 65001 >nul
setlocal

set "INSTALL_DIR=%LOCALAPPDATA%\RelaisOutlook"
set "SOURCE_DIR=%~dp0"

rem Si lance depuis le dossier scripts\ du code source, pointe vers la sortie compilee la plus recente.
if not exist "%SOURCE_DIR%RelaisOutlook.exe" (
    if exist "%~dp0..\publish\win-x64-self-contained\RelaisOutlook.exe" (
        set "SOURCE_DIR=%~dp0..\publish\win-x64-self-contained\"
    ) else if exist "%~dp0..\publish\win-x64-portable\RelaisOutlook.exe" (
        set "SOURCE_DIR=%~dp0..\publish\win-x64-portable\"
    ) else if exist "%~dp0..\src\RelaisOutlook.Desktop\bin\Release\net9.0-windows\RelaisOutlook.exe" (
        set "SOURCE_DIR=%~dp0..\src\RelaisOutlook.Desktop\bin\Release\net9.0-windows\"
    ) else if exist "%~dp0..\src\RelaisOutlook.Desktop\bin\Debug\net9.0-windows\RelaisOutlook.exe" (
        set "SOURCE_DIR=%~dp0..\src\RelaisOutlook.Desktop\bin\Debug\net9.0-windows\"
    )
)

if not exist "%SOURCE_DIR%RelaisOutlook.exe" (
    echo [ERREUR] RelaisOutlook.exe est introuvable.
    echo Executez d'abord scripts\Build-Portable.bat ou copiez ce script a cote de RelaisOutlook.exe.
    pause
    exit /b 1
)

echo ===========================================================================
echo   Installation de Relais Outlook (Session utilisateur, sans droits admin)
echo ===========================================================================
echo Source      : %SOURCE_DIR%
echo Destination : %INSTALL_DIR%
echo.

if not exist "%INSTALL_DIR%" mkdir "%INSTALL_DIR%"

rem Copie les fichiers de l'application sans ecraser un eventuel config.json existant.
xcopy "%SOURCE_DIR%*" "%INSTALL_DIR%\" /E /Y /I >nul
if exist "%~dp0Desinstaller-Sans-Admin.bat" (
    copy /y "%~dp0Desinstaller-Sans-Admin.bat" "%INSTALL_DIR%\Desinstaller-Sans-Admin.bat" >nul
)

rem Cree un raccourci Bureau (.cmd discret) dans le profil utilisateur uniquement.
set "DESKTOP_CMD=%USERPROFILE%\Desktop\Relais Outlook.cmd"
(
    echo @echo off
    echo start "" "%INSTALL_DIR%\RelaisOutlook.exe"
) > "%DESKTOP_CMD%"

rem Propose d'activer le demarrage automatique utilisateur (dossier Startup, sans droits admin).
echo.
set /p "ENABLE_STARTUP=Activer le demarrage automatique discret a l'ouverture de session Windows ? (O/N) : "
if /I "%ENABLE_STARTUP%"=="O" (
    set "STARTUP_CMD=%APPDATA%\Microsoft\Windows\Start Menu\Programs\Startup\RelaisOutlook-Startup.cmd"
    (
        echo @echo off
        echo start "" "%INSTALL_DIR%\RelaisOutlook.exe" --hidden
    ) > "%STARTUP_CMD%"
    echo [OK] Demarrage automatique utilisateur active : %STARTUP_CMD%
)

echo.
echo [SUCCES] Relais Outlook est installe dans %INSTALL_DIR%.
echo          Aucun droit administrateur n'a ete utilise.
set /p "LAUNCH_NOW=Lancer Relais Outlook maintenant ? (O/N) : "
if /I "%LAUNCH_NOW%"=="O" (
    start "" "%INSTALL_DIR%\RelaisOutlook.exe"
)

endlocal
