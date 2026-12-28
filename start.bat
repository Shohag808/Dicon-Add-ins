@echo off
cd /d "%~dp0"
call npx --yes office-addin-dev-certs install
start "Add-in server" cmd /k npx --yes http-server . -p 3000 -c-1 -S -C "%USERPROFILE%\.office-addin-dev-certs\localhost.crt" -K "%USERPROFILE%\.office-addin-dev-certs\localhost.key"
timeout /t 15
call npx --yes office-addin-debugging start manifest.xml desktop
pause
