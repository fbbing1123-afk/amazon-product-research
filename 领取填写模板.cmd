@echo off
"%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe" -NoProfile -ExecutionPolicy Bypass -File "%~dp0ecommerce-workflow-skill\scripts\prepare_research_template.ps1" %*
set "TEMPLATE_EXIT=%ERRORLEVEL%"
pause
exit /b %TEMPLATE_EXIT%
