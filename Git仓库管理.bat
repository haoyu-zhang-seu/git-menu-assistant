@echo off
setlocal
for %%F in ("%~dp0*.ps1") do (
    start "" powershell.exe -NoProfile -STA -WindowStyle Hidden -ExecutionPolicy Bypass -File "%%F"
    goto :done
)
:done
endlocal
exit
