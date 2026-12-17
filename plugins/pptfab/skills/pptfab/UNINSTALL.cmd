@echo off
rem PPT-Fab: remove the kit and its AI-app connections.
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0project\tools\fd_install.ps1" -Uninstall %*
