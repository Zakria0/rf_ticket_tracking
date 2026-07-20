@echo off
REM RF Ticket Tracker — LANCER.bat
REM Double-cliquez ici pour lancer l'analyse (mode ligne de commande).

cd /d "%~dp0"

echo ============================================
echo   RF Ticket Tracker — Analyse hebdomadaire
echo   Orange Maroc ^| Reseau Radio SD
echo ============================================
echo.

if not exist "rf_ticket_tracker.exe" (
    echo [ERREUR] rf_ticket_tracker.exe introuvable dans ce dossier.
    echo Assurez-vous d'avoir extrait TOUS les fichiers du .zip.
    echo.
    pause
    exit /b 1
)

echo Lancement de l'analyse...
echo.

rf_ticket_tracker.exe --input-dir input --output-dir output

if %ERRORLEVEL% NEQ 0 (
    echo.
    echo [ERREUR] L'analyse a echoue.  Voir ci-dessus pour les details.
    echo Consultez egalement : backups\logs\
    echo.
    pause
    exit /b %ERRORLEVEL%
)

echo.
echo ============================================
echo   Termine !  Rapports dans : output\
echo ============================================
pause
