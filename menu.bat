@echo off
chcp 65001 >nul
cd /d "%~dp0"
set VENV=%USERPROFILE%\automatizaciones_venv\subsidios_regional_b
if not exist "%VENV%\Scripts\python.exe" (
  echo Primero corre instalar.bat
  pause
  exit /b
)
"%VENV%\Scripts\python.exe" menu.py
