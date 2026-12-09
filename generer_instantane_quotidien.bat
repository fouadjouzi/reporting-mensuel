@echo off
REM ============================================================================
REM  generer_instantane_quotidien.bat -- a appeler par le Planificateur Windows
REM ----------------------------------------------------------------------------
REM  Dans le Planificateur de taches :
REM     Programme / script   : <racine>\generer_instantane_quotidien.bat
REM     Commencer dans       : <racine>
REM  La tache tourne sous SON compte de service : ce compte doit pouvoir LIRE
REM  tout le dossier et ECRIRE dans data\ et frontend\donnees_metier\.
REM
REM  Une date peut etre passee en argument :  ...\generer_instantane_quotidien.bat 2026-10-31
REM ============================================================================
setlocal
set RACINE=%~dp0
cd /d "%RACINE%"

if not exist "%RACINE%venv\Scripts\python.exe" (
    echo ERREUR : environnement Python introuvable : %RACINE%venv\Scripts\python.exe
    exit /b 1
)

"%RACINE%venv\Scripts\python.exe" backend\run\generer_instantane_quotidien.py %*
exit /b %ERRORLEVEL%
