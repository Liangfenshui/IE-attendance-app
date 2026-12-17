@echo off
setlocal
where node >nul 2>&1 || goto fail
where npm >nul 2>&1 || goto fail
set "IEHOME=%LOCALAPPDATA%\IE-Staff-Connect"
if not exist "%IEHOME%" mkdir "%IEHOME%"
cd /d "%IEHOME%" || goto fail
echo Opens Google sign-in for Apps Script project and deployment permissions.
echo The authorization stays on this PC. No deployment is made.
echo Use your school account only if approved by your school.
pause
echo {"scriptId":"setup","rootDir":"."}>.clasp.json
echo {"timeZone":"Asia/Kuala_Lumpur","runtimeVersion":"V8","oauthScopes":["https://www.googleapis.com/auth/script.projects","https://www.googleapis.com/auth/script.deployments","https://www.googleapis.com/auth/script.webapp.deploy","https://www.googleapis.com/auth/userinfo.email","https://www.googleapis.com/auth/userinfo.profile"]}>appsscript.json
call npm install --prefix "%IEHOME%\tools" --ignore-scripts --no-audit --no-fund @google/clasp@3.4.1 || goto fail
call "%IEHOME%\tools\node_modules\.bin\clasp.cmd" --auth "%IEHOME%\.clasprc.json" login --use-project-scopes || goto fail
if not exist "%IEHOME%\.clasprc.json" goto fail
echo Google authorization complete. Do not send the credentials file to anyone.
echo Read Next steps.txt for GitHub setup.
pause
exit /b 0
:fail
echo Setup incomplete. Check Node.js 20 or newer, npm, and school authorization.
pause
exit /b 1
