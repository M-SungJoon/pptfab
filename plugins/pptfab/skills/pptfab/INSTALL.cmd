@echo off
rem PPT-Fab: install the kit to %LOCALAPPDATA%\pptfab and connect AI apps.
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0project\tools\fd_install.ps1" %*
