@echo off
setlocal EnableExtensions

pushd "%~dp0.."
python "src\lead_finder.py"
set "EXIT_CODE=%ERRORLEVEL%"
popd

set /p "_EXIT_PROMPT=Press Enter to exit..."
endlocal
exit /b %EXIT_CODE%
