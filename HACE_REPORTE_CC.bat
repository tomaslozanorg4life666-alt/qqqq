@echo off
cd C:\ccopia

REM Usar PowerShell para obtener el día correctamente
for /f %%i in ('powershell -command "Get-Date -Format dd"') do set dia=%%i

echo Usando día: %dia%

(
echo 7
echo s
echo %dia%
echo s

echo.
echo 5

) | C:\ccopia\.venv\Scripts\python.exe main3.py

pause