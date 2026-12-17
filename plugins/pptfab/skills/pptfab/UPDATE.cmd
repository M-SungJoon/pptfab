@echo off
rem PPT-Fab: update the installed kit from the latest GitHub release.
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0project\tools\fd_install.ps1" %*
