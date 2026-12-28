@echo off
cd /d "%~dp0"
npx --yes http-server . -a localhost -p 3000 -c-1 -S -C "%USERPROFILE%\.office-addin-dev-certs\localhost.crt" -K "%USERPROFILE%\.office-addin-dev-certs\localhost.key"
pause
