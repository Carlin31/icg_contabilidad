@echo off
rem Arma el instalador del programa para el contador.
rem   1) PyInstaller: build\dist\Contabilidad ICG\  (el programa con su .exe)
rem   2) Inno Setup:  build\Instalar Contabilidad ICG X.Y.Z.exe  (el instalador que se le manda)
rem Requisitos en ESTA pc: el .venv del proyecto (lo crea iniciar.bat) e Inno Setup 6 o 7 (jrsoftware.org).
chcp 65001 >nul
cd /d "%~dp0.."

if not exist ".venv\Scripts\python.exe" (
  echo No existe .venv. Ejecuta primero iniciar.bat una vez.
  goto :error
)

echo.
echo  [1/3] Instalando herramientas de empaquetado...
".venv\Scripts\python.exe" -m pip install --quiet -r requirements.txt -r instalador\requirements-escritorio.txt || goto :error

echo  [2/3] Armando el programa con PyInstaller (tarda un par de minutos)...
".venv\Scripts\python.exe" -m PyInstaller --noconfirm --clean --log-level WARN ^
    --distpath build\dist --workpath build\trabajo instalador\ContabilidadICG.spec || goto :error

echo  [3/3] Armando el instalador con Inno Setup...
rem busca ISCC.exe de cualquier version (Inno Setup 6, 7, ...), para todos o solo para este usuario
set "ISCC="
for /d %%D in ("%LOCALAPPDATA%\Programs\Inno Setup*" "%ProgramFiles(x86)%\Inno Setup*" "%ProgramFiles%\Inno Setup*") do (
  if exist "%%~D\ISCC.exe" set "ISCC=%%~D\ISCC.exe"
)
if not defined ISCC for /f "delims=" %%I in ('where ISCC.exe 2^>nul') do set "ISCC=%%I"
if not defined ISCC (
  echo.
  echo  No se encontro Inno Setup. Si ya lo descargaste, falta INSTALARLO: abre el archivo
  echo  innosetup-....exe de tu carpeta Descargas, sigue los pasos y vuelve a correr esto.
  echo  Se descarga de https://jrsoftware.org/isdl.php
  echo  El programa sin instalador ya quedo en build\dist\Contabilidad ICG\
  goto :error
)
"%ISCC%" /Q instalador\ContabilidadICG.iss || goto :error

echo.
echo  Listo. Instalador en la carpeta build\:
dir /b build\Instalar*.exe
pause
goto :eof

:error
echo.
echo  No se pudo terminar. Revisa el mensaje de arriba.
pause
exit /b 1
