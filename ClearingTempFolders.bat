@echo off
setlocal
rem Every delete uses a full path, so it never depends on the current folder.
call :Clear_Folder "%SystemRoot%\Temp"
for /d %%k in (%SystemDrive%\Users\*) do call :Clear_Folder "%%~k\AppData\Local\Temp"
endlocal
goto :EOF

:Clear_Folder
if /i not "%~nx1"=="Temp" goto :EOF
if not exist "%~1\" goto :EOF
echo Clearing "%~1"
pushd "%~1"
for /d %%i in (*) do rd /s /q "%~1\%%~i"
popd
del /f /q "%~1\*"
goto :EOF
