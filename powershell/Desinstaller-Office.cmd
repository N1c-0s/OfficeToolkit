@echo off
rem Desinstallation complete d'Office - Office Toolkit
rem Usage : Desinstaller-Office.cmd            (desinstallation, demande de taper OUI)
rem         Desinstaller-Office.cmd -Simulation (aucune modification)
rem         Desinstaller-Office.cmd -Force -Reboot (silencieux, pour deploiement)
net session >nul 2>&1
if %errorlevel% neq 0 (
  echo Relance en administrateur...
  if "%~1"=="" (
    powershell.exe -NoProfile -Command "Start-Process -FilePath '%~f0' -Verb RunAs"
  ) else (
    powershell.exe -NoProfile -Command "Start-Process -FilePath '%~f0' -ArgumentList '%*' -Verb RunAs"
  )
  exit /b
)
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0Remove-OfficeComplete.ps1" %*
echo.
echo Code de sortie : %errorlevel%  (0 = termine, 3010 = redemarrage necessaire, 1 = erreurs)
pause
