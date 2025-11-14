@echo off
title Servidor Comedor Corporativo
color 0E
echo =========================================
echo    Iniciando servidor del comedor corporativo...
echo =========================================
cd /d "C:\Users\AMoreno\Documents\ready\comedor_proyecto_ready"
npm install
node server.js
pause
