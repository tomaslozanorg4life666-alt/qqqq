@echo off
cd C:\ccopia

powershell -Command "$p = Start-Process 'C:\ccopia\.venv\Scripts\python.exe' 'main2.py' -PassThru; Start-Sleep -Seconds 2; $p | ForEach-Object { Add-Type -AssemblyName System.Windows.Forms; [System.Windows.Forms.SendKeys]::SendWait('6{ENTER}'); Start-Sleep -Seconds 1; [System.Windows.Forms.SendKeys]::SendWait('s{ENTER}'); }"
pause