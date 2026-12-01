@echo off
chcp 65001 >nul
cd /d "%~dp0"
title Contabilidad ICG - Calculo de IVA

set "PY=python"
where py >nul 2>nul && set "PY=py -3"

if not exist ".venv\Scripts\python.exe" (
  echo.
  echo  Preparando el programa por primera vez. Tarda unos minutos, no cierres esta ventana...
  echo.
  %PY% -m venv .venv || goto :sin_python
  ".venv\Scripts\python.exe" -m pip install --upgrade pip --quiet
  ".venv\Scripts\python.exe" -m pip install -r requirements.txt --quiet || goto :error
)

if not exist ".env" copy ".env.ejemplo" ".env" >nul

rem abre el navegador cuando el programa ya esta listo
start "" /min cmd /c "timeout /t 4 >nul & start http://127.0.0.1:5050"
".venv\Scripts\python.exe" app.py
if errorlevel 1 goto :error
goto :eof

:sin_python
echo.
echo  No se encontro Python en este equipo. Avisa a sistemas para instalarlo (python.org, version 3.11 o mas nueva).
pause
goto :eof

:error
echo.
echo  Hubo un problema al iniciar el programa. Toma foto de esta ventana y avisa a sistemas.
pause
