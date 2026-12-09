@echo off
REM Double-clic : fin de mois LeaseCo (menu SIMULATION / REEL).
REM Tache planifiee : fin_de_mois_auto.cmd --reel --auto
cd /d "%~dp0"
set PYTHONIOENCODING=utf-8
venv\Scripts\python.exe fin_de_mois_auto.py %*
exit /b %ERRORLEVEL%
