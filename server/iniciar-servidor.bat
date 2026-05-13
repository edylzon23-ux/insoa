@echo off
cd /d "%~dp0"
if not exist node_modules (
  echo Instalando dependencias...
  call npm install
)
call npx prisma db push
call npm run db:seed
echo.
echo Iniciando servidor en el puerto 4000...
echo Abra el firewall de Windows para el puerto 4000 si otros equipos se conectan.
node src/index.js
pause
