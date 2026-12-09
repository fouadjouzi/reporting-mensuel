@echo off
REM Tableau de bord en démonstration : données fictives, sans connexion.
cd /d "%~dp0"
set PY=python
if exist "%~dp0venv\Scripts\python.exe" set PY="%~dp0venv\Scripts\python.exe"
if not exist "data\instantanes_quotidiens" %PY% generer_donnees_demo.py
set LEASECO_AUTH=0
cd frontend
%PY% -m streamlit run app_mois.py
pause
