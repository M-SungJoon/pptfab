@echo off
rem PPT-Fab setup: Python packages, fonts, optional gpt-image skill, then the setup check.
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0project\tools\fd_setup.ps1" %*
