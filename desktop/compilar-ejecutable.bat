@echo off
cd /d "%~dp0"
echo Instalando dependencias y generando ejecutable portable...
call npm install
call npm run build
echo.
echo Listo. Revise la carpeta release dentro de desktop.
pause
