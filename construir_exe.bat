@echo off
REM Genera RastreadorGastos.exe (doble clic en este archivo, en Windows).
REM La compilacion se hace en una carpeta temporal fuera de OneDrive para evitar
REM errores de "Acceso denegado" por la sincronizacion; solo el .exe vuelve aqui.
cd /d "%~dp0"

set "TRABAJO=%LOCALAPPDATA%\RastreadorGastos_build"
if exist "%TRABAJO%" rmdir /s /q "%TRABAJO%"
mkdir "%TRABAJO%"

py -m pip install --upgrade pyinstaller openpyxl
if errorlevel 1 goto error

py -m PyInstaller --onefile --windowed --name RastreadorGastos ^
  --icon "%~dp0icono.ico" ^
  --add-data "%~dp0icono.ico;." ^
  --workpath "%TRABAJO%\build" ^
  --distpath "%TRABAJO%\dist" ^
  --specpath "%TRABAJO%" ^
  --noconfirm ^
  "%~dp0app.py"
if errorlevel 1 goto error

if not exist "%~dp0dist" mkdir "%~dp0dist"
copy /y "%TRABAJO%\dist\RastreadorGastos.exe" "%~dp0dist\RastreadorGastos.exe"
if errorlevel 1 goto error

echo.
echo Listo. Tu programa esta en:  %~dp0dist\RastreadorGastos.exe
echo Puedes copiarlo a donde quieras; la base de datos (gastos.db) se crea junto al .exe.
pause
exit /b 0

:error
echo.
echo Algo fallo. Revisa los mensajes de arriba.
pause
exit /b 1
