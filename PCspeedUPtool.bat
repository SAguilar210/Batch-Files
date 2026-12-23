@echo off
rem Always close all applications prior to running this command.
cls
title PC Quick Clean
if not defined LOCALAPPDATA goto notfound
set "target=%LOCALAPPDATA%\Temp"
if not exist "%target%\" goto notfound
echo WARNING: This will delete the files in "%target%" if you continue
pause
del /q "%target%\*.*"
if exist "%target%\Low\" del /q "%target%\Low\*.*"
rem coded by steveo
echo Complete
pause
goto :EOF

:notfound
echo Temp folder not found. Nothing was deleted.
pause
