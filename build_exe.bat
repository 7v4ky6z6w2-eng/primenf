@echo off
REM ============================================================
REM  Construction de Prime Import + installeur (double-clic).
REM  Tout le travail est fait par build_exe.ps1.
REM ============================================================
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0build_exe.ps1" %*
pause
