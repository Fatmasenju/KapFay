@echo off
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -Command "$d=[Environment]::GetFolderPath('Desktop'); $s=(New-Object -ComObject WScript.Shell).CreateShortcut((Join-Path $d 'KapFay.lnk')); $s.TargetPath='%~dp0LANCER_RELANCES.bat'; $s.WorkingDirectory='%~dp0'; $s.IconLocation='%~dp0assets\kapfay.ico,0'; $s.Description='KapFay - relances clients KAP'; $s.Save()"
echo.
echo Le raccourci KapFay est sur ton bureau. Tu peux fermer cette fenetre.
pause
