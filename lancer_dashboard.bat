@echo off
REM ============================================================================
REM  lancer_dashboard.bat -- demarre le dashboard Reporting LeaseCo
REM ----------------------------------------------------------------------------
REM  Fonctionne depuis N'IMPORTE QUEL compte Windows ayant les droits de lecture
REM  sur ce dossier : on n'active PAS l'environnement (pas de "activate"), on
REM  appelle directement le Python installe dans venv\Scripts.
REM
REM  A placer a la RACINE du projet, a cote des dossiers backend et frontend.
REM  Pour changer le port, modifier le chiffre 8502 ci-dessous.
REM ============================================================================
setlocal
set RACINE=%~dp0

if not exist "%RACINE%venv\Scripts\python.exe" (
    echo.
    echo ERREUR : l'environnement Python est introuvable.
    echo Attendu : %RACINE%venv\Scripts\python.exe
    echo.
    echo Creez-le une fois, depuis ce dossier :
    echo     python -m venv venv
    echo     venv\Scripts\python.exe -m pip install -r requirements.txt
    echo.
    pause
    exit /b 1
)

cd /d "%RACINE%frontend"
"%RACINE%venv\Scripts\python.exe" -m streamlit run app_mois.py --server.port 8502
pause
