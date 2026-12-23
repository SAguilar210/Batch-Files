@echo off
setlocal
:menu
cls
echo --------------------------------------------------------------------------
echo PC Cleanup Utility
echo --------------------------------------------------------------------------
echo.
echo [1] Delete Internet Cookies
echo [2] Delete Temporary Internet Files
echo [3] Disk Cleanup
echo [4] Exit
echo.
set "op="
set /p "op=Run: "
if "%op%"=="1" goto cookies
if "%op%"=="2" goto inet
if "%op%"=="3" goto disk
if "%op%"=="4" goto exit
goto error

:cookies
cls
echo Deleting Cookies...
call :Clear_Files "%USERPROFILE%\Cookies"
call :Clear_Files "%LOCALAPPDATA%\Microsoft\Windows\INetCookies"
echo Done.
echo.
echo Press the damn key to return to menu...
pause >nul
goto menu

:inet
cls
echo Deleting Temporary Internet Files...
call :Clear_Files "%LOCALAPPDATA%\Microsoft\Windows\Temporary Internet Files"
call :Clear_Files "%LOCALAPPDATA%\Microsoft\Windows\INetCache"
echo Done.
echo.
echo Press any key to return to the menu...
pause >nul
goto menu

:disk
cls
echo This deletes the files in these folders, if they exist:
echo   %SystemRoot%\Temp
echo   %SystemRoot%\tmp
echo   %LOCALAPPDATA%\Temp
echo   C:\temp
echo   C:\tmp
echo.
set "ok="
set /p "ok=Type Y to continue: "
if /i not "%ok%"=="Y" goto menu
call :Clear_Files "%SystemRoot%\Temp"
call :Clear_Files "%SystemRoot%\tmp"
call :Clear_Files "%LOCALAPPDATA%\Temp"
call :Clear_Files "C:\temp"
call :Clear_Files "C:\tmp"
if exist "%SystemRoot%\ff*.tmp" del /f /q "%SystemRoot%\ff*.tmp"
echo Done.
echo.
pause
goto menu

:error
cls
echo Command not recognized
ping localhost -n 4 >nul
goto menu

:Clear_Files
rem Deletes files directly inside one folder, always by full path.
if not exist "%~1\" goto :EOF
del /f /q "%~1\*.*"
goto :EOF

:exit
echo Thanks for using PC Cleanup Utility provided by Stephen "Steve-o" Aguilar©2019™StevilEnterprise
