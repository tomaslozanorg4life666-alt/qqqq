@echo off
cd C:\ccopia

REM Obtener el día del mes actual (1-31)
for /f "tokens=1-3 delims=/" %%a in ('date /t') do (
    set dia=%%a
)

echo Usando día: %dia%

(


echo 9
echo s
echo.
echo 5
) | C:\ccopia\.venv\Scripts\python.exe main3.py

pause