@echo off
title Abriendo FinControl...

:: Buscar Chrome en ubicaciones comunes
set CHROME=""
if exist "C:\Program Files\Google\Chrome\Application\chrome.exe" (
    set CHROME="C:\Program Files\Google\Chrome\Application\chrome.exe"
) else if exist "C:\Program Files (x86)\Google\Chrome\Application\chrome.exe" (
    set CHROME="C:\Program Files (x86)\Google\Chrome\Application\chrome.exe"
) else if exist "%LOCALAPPDATA%\Google\Chrome\Application\chrome.exe" (
    set CHROME="%LOCALAPPDATA%\Google\Chrome\Application\chrome.exe"
)

if %CHROME%=="" (
    echo Chrome no encontrado. Abriendo con navegador predeterminado...
    start "" "FinControl v5.html"
    exit
)

:: Abrir Chrome con permisos de archivos locales
echo Abriendo FinControl en Chrome...
start "" %CHROME% --allow-file-access-from-files --disable-web-security --user-data-dir="%TEMP%\FinControlChrome" "FinControl v5.html"

echo Listo! Si no abre, doble clic directamente en FinControl v5.html
timeout /t 2 >nul
