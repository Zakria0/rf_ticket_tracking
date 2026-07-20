@echo off
REM RFTicketTracker - LANCER.bat
REM Double-click this file to run the weekly ticket tracking report.

cd /d "%~dp0"

echo ========================================
echo   RFTicketTracker - Weekly Report
echo ========================================
echo.

if not exist "rf_ticket_tracker.exe" (
    echo ERROR: rf_ticket_tracker.exe not found in this directory.
    echo Make sure you extracted all files from the zip.
    pause
    exit /b 1
)

echo Running ticket analysis...
echo.

rf_ticket_tracker.exe --input-dir input
if %ERRORLEVEL% NEQ 0 (
    echo.
    echo ERROR: The tool encountered a problem. See above for details.
    pause
    exit /b %ERRORLEVEL%
)

echo.
echo Report generated in: output\Update_Status_output.xlsx
echo.
echo ========================================
echo   Done!
echo ========================================
pause
