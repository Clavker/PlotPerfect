@echo off
title AutoCAD Task Manager
echo Запуск AutoCAD Task Manager от имени администратора...
powershell -Command "Start-Process 'poetry' -ArgumentList 'run python src/autocad_tasks/main.py' -Verb RunAs -WorkingDirectory '%~dp0'"
