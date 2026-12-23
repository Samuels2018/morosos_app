@echo off
REM Compila la aplicacion para Windows (ejecutar en Windows con Python instalado)
REM Tambien lo usa el workflow de GitHub Actions.

python -m pip install --upgrade pip
if errorlevel 1 exit /b 1

python -m pip install -r requirements.txt pyinstaller
if errorlevel 1 exit /b 1

pyinstaller --noconfirm --clean --onefile --windowed --name "GeneradorReportesMorosos" --icon "assets\app_icon.ico" --add-data "assets\app_icon.ico;assets" --add-data "assets\app_icon.png;assets" main.py
if errorlevel 1 exit /b 1

echo.
echo Listo. El ejecutable queda en dist\GeneradorReportesMorosos.exe

REM Evita bloquear en CI (GitHub Actions) donde no hay consola interactiva.
if "%CI%"=="" pause
