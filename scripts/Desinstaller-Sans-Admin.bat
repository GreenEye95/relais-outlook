@echo off
rem ===============================================================================
rem RELAIS OUTLOOK — DESINSTALLATION UTILISATEUR SANS DROITS ADMINISTRATEUR
rem ===============================================================================
chcp 65001 >nul
setlocal

set "INSTALL_DIR=%LOCALAPPDATA%\RelaisOutlook"
set "STARTUP_CMD=%APPDATA%\Microsoft\Windows\Start Menu\Programs\Startup\RelaisOutlook-Startup.cmd"
set "DESKTOP_CMD=%USERPROFILE%\Desktop\Relais Outlook.cmd"

echo ===========================================================================
echo   Desinstallation de Relais Outlook (Session utilisateur, sans admin)
echo ===========================================================================
echo.

rem Arrete une eventuelle instance en cours appartenant a l'utilisateur courant.
taskkill /IM RelaisOutlook.exe /F >nul 2>&1

rem Supprime le lanceur Startup utilisateur et l'entree HKCU\Run si presente.
if exist "%STARTUP_CMD%" del /f /q "%STARTUP_CMD%"
reg delete "HKCU\Software\Microsoft\Windows\CurrentVersion\Run" /v "RelaisOutlook" /f >nul 2>&1

rem Supprime le raccourci Bureau.
if exist "%DESKTOP_CMD%" del /f /q "%DESKTOP_CMD%"

set /p "KEEP_CONFIG=Conserver votre fichier de configuration config.json ? (O/N) : "
if /I "%KEEP_CONFIG%"=="O" (
    if exist "%INSTALL_DIR%\config.json" copy /y "%INSTALL_DIR%\config.json" "%TEMP%\RelaisOutlook-config-backup.json" >nul
)

if exist "%INSTALL_DIR%" rmdir /s /q "%INSTALL_DIR%"

if /I "%KEEP_CONFIG%"=="O" (
    if exist "%TEMP%\RelaisOutlook-config-backup.json" (
        mkdir "%INSTALL_DIR%"
        move /y "%TEMP%\RelaisOutlook-config-backup.json" "%INSTALL_DIR%\config.json" >nul
        echo [OK] Votre fichier config.json a ete conserve dans %INSTALL_DIR%.
    )
)

echo.
echo [SUCCES] Relais Outlook a ete desinstalle proprement sans droits administrateur.
pause
endlocal
