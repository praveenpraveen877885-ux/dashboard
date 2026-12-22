@echo off
title Employee Task Tracker App
echo Starting Employee Task Tracker at http://localhost:8765/ ...
start "" http://localhost:8765/
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0server.ps1" -Port 8765
