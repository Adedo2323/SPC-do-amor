@echo off
cd /d "%~dp0"
echo.
echo Instalando dependencias, se necessario...
if not exist node_modules (
  npm install
)
echo.
echo Abrindo SPC do Amor...
npm run dev
pause
