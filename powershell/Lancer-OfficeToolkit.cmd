@echo off
rem Office Toolkit - lanceur
rem Lance l'outil SANS elevation : pour les actions [session], lancez-le depuis la session de l'utilisateur.
rem Pour les actions [admin], utilisez le bouton "Relancer en administrateur" dans l'outil.
powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -File "%~dp0OfficeToolkit.ps1"
