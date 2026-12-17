@echo off
rem PPT-Fab installs the latest GitHub release.
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0plugins\pptfab\skills\pptfab\project\tools\fd_install.ps1" %*
