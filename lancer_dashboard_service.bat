@echo off
REM ============================================================================
REM  lancer_dashboard_service.bat -- dashboard Reporting LeaseCo, pour la TACHE PLANIFIEE
REM ----------------------------------------------------------------------------
REM  A utiliser dans le Planificateur de taches (declencheur "Au demarrage").
REM  Pour un lancement a la main, garder lancer_dashboard.bat (double-clic).
REM
REM  Difference avec lancer_dashboard.bat :
REM    - pas de "pause" a la fin (personne n'est la pour appuyer sur une touche) ;
REM    - si le dashboard s'arrete (plantage), il est RELANCE tout seul 30 s plus tard ;
REM    - tout ce qu'il affiche est ecrit dans data\logs\dashboard_service.log
REM      (visible dans Administration > Journaux d'audit > Journaux techniques).
REM
REM  Pour changer le port, modifier PORT ci-dessous (le meme que lancer_dashboard.bat).
REM  Pour l'arreter : Planificateur de taches > clic droit sur la tache > Terminer.
REM ============================================================================
setlocal
set RACINE=%~dp0
set PORT=8502
set JOURNAL=%RACINE%data\logs\dashboard_service.log

if not exist "%RACINE%data\logs" mkdir "%RACINE%data\logs"

if not exist "%RACINE%venv\Scripts\python.exe" (
    echo %date% %time% ERREUR : %RACINE%venv\Scripts\python.exe introuvable >> "%JOURNAL%"
    exit /b 1
)

cd /d "%RACINE%frontend"

:demarrer
echo %date% %time% Demarrage du dashboard sur le port %PORT% >> "%JOURNAL%"
"%RACINE%venv\Scripts\python.exe" -m streamlit run app_mois.py --server.port %PORT% --server.headless true >> "%JOURNAL%" 2>&1
echo %date% %time% Dashboard arrete (code %ERRORLEVEL%) - relance dans 30 secondes >> "%JOURNAL%"
timeout /t 30 /nobreak > nul
goto demarrer
